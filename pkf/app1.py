#!/usr/bin/env python3
"""
Streamlit app: extract audit-intelligence fields from annual-report PDFs using GLM-5.2.

Upload ONE PDF at a time. For each, the app:
  1. extracts text (PyMuPDF),
  2. narrows to the pages that actually mention auditors / DIN / remuneration /
     appointment (so you don't pay to send 400 pages),
  3. sends only those pages to GLM-5.2 with a strict JSON schema,
  4. appends the result to a running table you can download as Excel.

Fields captured:
  - Directors: Name, DIN
  - Auditor firm: Name, Firm Registration Number (FRN)
  - Signing CA partner: Name, Membership Number
  - Audit firm remuneration
  - Audit firm appointment date  (the rotation input)

Run:
  pip install streamlit pymupdf requests pandas openpyxl
  streamlit run audit_intel_extractor.py

Note on scanned PDFs: this reads the text layer. If a report is a scanned image
(no selectable text), extraction returns little/nothing -- those need OCR first
(or a vision model). The app warns you when a PDF has no extractable text.
"""

import io
import json
import re
from datetime import datetime

import fitz  # PyMuPDF
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Audit Intelligence Extractor", layout="wide")
st.title("Audit Intelligence — PDF Extractor (GLM-5.2)")
st.caption("Directors & DIN · Auditor firm & FRN · Signing partner & membership no · Audit remuneration · Appointment date")

# ---------------------------------------------------------------- sidebar / config
with st.sidebar:
    st.header("GLM API")
    api_key = st.text_input("Z.ai API key", type="password")
    base_url = st.text_input("Base URL", "https://api.z.ai/api/paas/v4",
                             help="General API endpoint. If you use a Coding Plan key, "
                                  "it's https://api.z.ai/api/coding/paas/v4 instead.")
    model = st.text_input("Model", "glm-5.2")
    thinking = st.toggle("Enable thinking", value=False,
                         help="Off is faster/cheaper and fine for structured extraction.")
    st.divider()
    st.header("Extraction")
    max_chars = st.slider("Max characters sent to model", 10000, 200000, 60000, 5000,
                          help="Cap on the narrowed text. Higher = more coverage, more cost.")
    fallback_pages = st.number_input("Fallback: first N pages if nothing matches", 1, 40, 12)

if "results" not in st.session_state:
    st.session_state.results = []   # list of {"file":..., "parsed": {...}}

# ---------------------------------------------------------------- page narrowing
KEYWORDS = [
    # auditor report / partner block
    "firm registration", "firm's registration", "registration number", "frn",
    "membership no", "membership number", "chartered accountant", "independent auditor",
    "for and on behalf", "udin", "statutory auditor",
    # remuneration
    "payment to auditor", "auditor's remuneration", "auditors' remuneration",
    "remuneration to auditor", "payments to the auditor", "audit fee",
    # appointment / rotation
    "appointed", "re-appointed", "reappointed", "rotation", "tenure",
    "annual general meeting", " agm", "ratif", "as statutory auditor",
    # directors
    "din", "director identification",
]


def extract_text_pages(pdf_bytes: bytes) -> list[str]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    pages = [doc[i].get_text() for i in range(doc.page_count)]
    doc.close()
    return pages


def narrow(pages: list[str], cap: int, fallback_n: int) -> tuple[str, list[int]]:
    picked = []
    for idx, txt in enumerate(pages):
        low = txt.lower()
        if any(k in low for k in KEYWORDS):
            picked.append(idx)
    if not picked:                              # nothing matched -> cover + front pages
        picked = list(range(min(fallback_n, len(pages))))
    # assemble, capped
    chunks, total, used = [], 0, []
    for idx in picked:
        block = f"\n\n===== PAGE {idx + 1} =====\n{pages[idx]}"
        if total + len(block) > cap:
            break
        chunks.append(block)
        used.append(idx + 1)
        total += len(block)
    return "".join(chunks), used


# ---------------------------------------------------------------- GLM call
SYSTEM_PROMPT = (
    "You are a precise information-extraction engine for Indian company annual reports "
    "(Companies Act 2013). Extract ONLY what is present in the supplied pages. "
    "Return a single valid JSON object and nothing else — no markdown, no commentary. "
    "Use null for any field you cannot find. Do not guess.\n"
    "Rules: DIN is an 8-digit number. Firm Registration Number (FRN) looks like '101248W' "
    "(6 digits + optional letter). Membership number is the partner's ICAI number. "
    "There may be joint auditors — list each firm separately. Capture the date (or AGM/year) "
    "on which the CURRENT statutory audit firm was appointed/re-appointed. Remuneration is the "
    "statutory audit fee — include the amount with its units (e.g. 'Rs. 45,00,000' or 'Rs. 45 lakh')."
)

SCHEMA_HINT = """Return JSON exactly in this shape:
{
  "company_name": string|null,
  "financial_year": string|null,
  "directors": [ { "name": string, "din": string|null } ],
  "auditors": [ {
      "firm_name": string,
      "firm_registration_number": string|null,
      "signing_partner": string|null,
      "membership_number": string|null,
      "appointment_date": string|null,
      "remuneration": string|null
  } ],
  "source_pages": [int]
}"""


def call_glm(text: str, pages_used: list[int]) -> dict:
    url = base_url.rstrip("/") + "/chat/completions"
    user_msg = (
        f"{SCHEMA_HINT}\n\nPages included (for the source_pages field): {pages_used}\n\n"
        f"----- ANNUAL REPORT PAGES -----\n{text}"
    )
    body = {
        "model": model,
        "temperature": 0.1,
        "max_tokens": 4000,
        "thinking": {"type": "enabled" if thinking else "disabled"},
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_msg},
        ],
    }
    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}
    r = requests.post(url, headers=headers, json=body, timeout=180)
    r.raise_for_status()
    content = r.json()["choices"][0]["message"]["content"]
    # strip code fences / grab the JSON object
    content = re.sub(r"^```(?:json)?|```$", "", content.strip(), flags=re.MULTILINE).strip()
    m = re.search(r"\{.*\}", content, re.DOTALL)
    return json.loads(m.group(0) if m else content)


# ---------------------------------------------------------------- Excel builder
def build_excel(results: list[dict]) -> bytes:
    aud_rows, dir_rows = [], []
    for item in results:
        f, p = item["file"], item["parsed"]
        company, fy = p.get("company_name"), p.get("financial_year")
        auditors = p.get("auditors") or [{}]
        for a in auditors:
            aud_rows.append({
                "file": f, "company": company, "financial_year": fy,
                "auditor_firm": a.get("firm_name"),
                "firm_registration_number": a.get("firm_registration_number"),
                "signing_partner": a.get("signing_partner"),
                "membership_number": a.get("membership_number"),
                "appointment_date": a.get("appointment_date"),
                "remuneration": a.get("remuneration"),
                "source_pages": ", ".join(map(str, p.get("source_pages") or [])),
            })
        for d in (p.get("directors") or []):
            dir_rows.append({"file": f, "company": company,
                             "director_name": d.get("name"), "din": d.get("din")})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xl:
        pd.DataFrame(aud_rows).to_excel(xl, sheet_name="Auditors", index=False)
        pd.DataFrame(dir_rows).to_excel(xl, sheet_name="Directors", index=False)
    return buf.getvalue()


# ---------------------------------------------------------------- UI
pdf = st.file_uploader("Upload one annual-report PDF", type=["pdf"])

col_a, col_b = st.columns([1, 1])
go = col_a.button("Extract", type="primary", disabled=not (pdf and api_key))
if col_b.button("Clear all results"):
    st.session_state.results = []
    st.rerun()

if go:
    if not api_key:
        st.error("Enter your Z.ai API key in the sidebar.")
    else:
        try:
            with st.spinner("Reading PDF..."):
                pages = extract_text_pages(pdf.getvalue())
            if sum(len(p.strip()) for p in pages) < 200:
                st.warning("This PDF has almost no extractable text — it's likely a scanned "
                           "image. It needs OCR before GLM can read it.")
            snippet, used = narrow(pages, max_chars, int(fallback_pages))
            st.info(f"{len(pages)} pages → sending {len(used)} candidate pages "
                    f"({len(snippet):,} chars) to {model}.")
            with st.spinner("Extracting with GLM-5.2..."):
                parsed = call_glm(snippet, used)
            st.session_state.results.append({"file": pdf.name, "parsed": parsed})
            st.success(f"Extracted: {pdf.name}")
            with st.expander("Raw JSON for this PDF", expanded=True):
                st.json(parsed)
        except requests.HTTPError as e:
            st.error(f"GLM API error {e.response.status_code}: {e.response.text[:500]}")
        except json.JSONDecodeError:
            st.error("Model did not return clean JSON. Try lowering 'Max characters' or "
                     "enabling thinking, then re-run.")
        except Exception as e:
            st.error(f"Failed: {e}")

# ---------------------------------------------------------------- accumulated results + export
if st.session_state.results:
    st.divider()
    st.subheader(f"Processed PDFs: {len(st.session_state.results)}")

    aud_preview = []
    for item in st.session_state.results:
        p = item["parsed"]
        for a in (p.get("auditors") or [{}]):
            aud_preview.append({
                "file": item["file"], "company": p.get("company_name"),
                "auditor_firm": a.get("firm_name"), "FRN": a.get("firm_registration_number"),
                "partner": a.get("signing_partner"), "mem_no": a.get("membership_number"),
                "appointment": a.get("appointment_date"), "remuneration": a.get("remuneration"),
            })
    st.dataframe(pd.DataFrame(aud_preview), use_container_width=True)

    fname = f"audit_intelligence_{datetime.now():%Y%m%d_%H%M}.xlsx"
    st.download_button("Download Excel (Auditors + Directors)",
                       data=build_excel(st.session_state.results),
                       file_name=fname,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
