#!/usr/bin/env python3
"""
Streamlit app: bulk-download NSE annual report PDFs, saved and keyed by ISIN.

Run:
    pip install streamlit nse pandas
    streamlit run annual_report_downloader_app.py

Universe CSV (upload it in the app):
    https://nsearchives.nseindia.com/content/equities/EQUITY_L.csv
    -> has SYMBOL and "ISIN NUMBER" columns. Downloads happen by SYMBOL,
       files are saved as {ISIN}_{year}.pdf so they join cleanly with BSE later.

Notes
-----
* NSE self-throttles to 3 req/sec; an extra buffer is added below. Do not
  parallelise -- it gets you blocked.
* The run happens inside this browser session. For the full ~2,384-company
  overnight run, prefer the CLI script (it survives disconnects). This app is
  ideal for test batches + monitoring. Both share the same manifest, so a run
  started in one can be resumed by the other.
"""

import csv
import time
import traceback
from pathlib import Path

import pandas as pd
import streamlit as st
from nse import NSE

st.set_page_config(page_title="Annual Report Downloader", layout="wide")
st.title("NSE Annual Report Downloader")
st.caption("Downloads listed-company annual reports (FS) and saves them keyed by ISIN.")

# ---------------------------------------------------------------- sidebar config
with st.sidebar:
    st.header("Settings")
    out_dir = Path(st.text_input("Output folder", "annual_reports"))
    latest_only = st.toggle("Latest year only", value=True,
                            help="On = one (most recent) report per company — what rotation analysis needs. "
                                 "Off = every available year (much bigger).")
    server_mode = st.toggle("Server mode (HTTP/2)", value=False,
                            help="Turn on if running on a cloud server; survives NSE datacenter-IP blocking better.")
    extra_sleep = st.slider("Extra delay per request (s)", 0.0, 2.0, 0.7, 0.1,
                            help="Politeness buffer on top of NSE's 3/sec cap. Lower = faster but higher ban risk.")
    max_retries = st.number_input("Retries per company", 1, 6, 3)
    limit = st.number_input("Limit companies (0 = all)", 0, 10000, 25,
                            help="START SMALL. Test on 25 before committing to the full 3–5 hour run.")

# ---------------------------------------------------------------- inputs
c1, c2 = st.columns(2)
with c1:
    universe_file = st.file_uploader("Universe CSV (EQUITY_L.csv)", type=["csv"])
with c2:
    exclude_file = st.file_uploader("PKF client exclude list (optional)", type=["csv"],
                                    help="One symbol per line, or a CSV with a SYMBOL column. These get skipped.")


def _find_col(cols, target):
    return next((c for c in cols if c.strip().upper() == target), None)


def load_universe(f) -> pd.DataFrame:
    df = pd.read_csv(f, dtype=str).fillna("")
    df.columns = [c.strip() for c in df.columns]
    sym = _find_col(df.columns, "SYMBOL")
    isin = _find_col(df.columns, "ISIN NUMBER") or _find_col(df.columns, "ISIN")
    if not sym or not isin:
        st.error(f"CSV needs SYMBOL and ISIN columns. Found: {list(df.columns)}")
        st.stop()
    out = df[[sym, isin]].rename(columns={sym: "symbol", isin: "isin"})
    out["symbol"] = out["symbol"].str.strip().str.upper()
    out["isin"] = out["isin"].str.strip().str.upper()
    return out[out["symbol"] != ""].drop_duplicates("symbol").reset_index(drop=True)


def load_exclude(f) -> set:
    if f is None:
        return set()
    raw = f.getvalue().decode("utf-8-sig")
    out = set()
    if "," in raw or "SYMBOL" in raw.upper():
        reader = csv.DictReader(raw.splitlines())
        key = _find_col(reader.fieldnames or [], "SYMBOL")
        if key:
            for row in reader:
                v = (row.get(key) or "").strip().upper()
                if v:
                    out.add(v)
            return out
    for line in raw.splitlines():
        v = line.strip().upper()
        if v and v != "SYMBOL":
            out.add(v)
    return out


def load_done(manifest: Path) -> set:
    if not manifest.exists():
        return set()
    done = set()
    with manifest.open(newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            if row.get("status") in ("downloaded", "empty"):
                done.add(row["symbol"])
    return done


def append_manifest(manifest: Path, rows: list):
    new = not manifest.exists()
    with manifest.open("a", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["isin", "symbol", "fromYr", "toYr",
                                          "status", "fileName", "local_path", "error"])
        if new:
            w.writeheader()
        w.writerows(rows)


def pick_reports(data: list, latest: bool) -> list:
    if not data:
        return []
    if not latest:
        return data

    def yr(e):
        try:
            return int(e.get("toYr") or e.get("fromYr") or 0)
        except ValueError:
            return 0
    return [max(data, key=yr)]


# ---------------------------------------------------------------- preview + run
if universe_file is not None:
    uni = load_universe(universe_file)
    exclude = load_exclude(exclude_file)
    out_dir.mkdir(parents=True, exist_ok=True)
    manifest = out_dir / "_manifest.csv"
    done = load_done(manifest)

    todo = uni[~uni["symbol"].isin(exclude) & ~uni["symbol"].isin(done)]
    if limit > 0:
        todo = todo.head(int(limit))

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Universe", len(uni))
    m2.metric("Excluded", len(exclude))
    m3.metric("Already done", len(done))
    m4.metric("Will fetch now", len(todo))

    if st.button("Start download", type="primary", disabled=todo.empty):
        prog = st.progress(0.0)
        status = st.empty()
        counts = st.empty()
        ok = empty = failed = pdfs = 0
        total = len(todo)

        with NSE(download_folder=str(out_dir), server=server_mode) as nse:
            for i, (_, r) in enumerate(todo.iterrows(), 1):
                sym, isin = r["symbol"], (r["isin"] or r["symbol"])
                for attempt in range(1, int(max_retries) + 1):
                    try:
                        resp = nse.annual_reports(symbol=sym)
                        reports = pick_reports(resp.get("data", []), latest_only)

                        if not reports:
                            append_manifest(manifest, [{"isin": isin, "symbol": sym, "fromYr": "",
                                                        "toYr": "", "status": "empty", "fileName": "",
                                                        "local_path": "", "error": ""}])
                            empty += 1
                            break

                        rows = []
                        for rep in reports:
                            url = rep.get("fileName", "")
                            toyr = rep.get("toYr", "") or rep.get("fromYr", "")
                            try:
                                fp = nse.download_document(url, folder=out_dir)  # auto-extracts .zip
                                target = out_dir / f"{isin}_{toyr}{Path(fp).suffix or '.pdf'}"
                                Path(fp).replace(target)  # rename -> ISIN-keyed
                                rows.append({"isin": isin, "symbol": sym, "fromYr": rep.get("fromYr", ""),
                                             "toYr": toyr, "status": "downloaded", "fileName": url,
                                             "local_path": str(target), "error": ""})
                                pdfs += 1
                            except Exception as e:
                                rows.append({"isin": isin, "symbol": sym, "fromYr": rep.get("fromYr", ""),
                                             "toYr": toyr, "status": "download_error", "fileName": url,
                                             "local_path": "", "error": str(e)})
                            time.sleep(extra_sleep)
                        append_manifest(manifest, rows)
                        ok += 1
                        break
                    except Exception as e:
                        if attempt < int(max_retries):
                            time.sleep(5 * attempt)
                        else:
                            append_manifest(manifest, [{"isin": isin, "symbol": sym, "fromYr": "",
                                                        "toYr": "", "status": "failed", "fileName": "",
                                                        "local_path": "", "error": f"{e}\n{traceback.format_exc()}"}])
                            failed += 1

                prog.progress(i / total)
                status.write(f"**{i}/{total}** — {sym} ({isin})")
                counts.write(f"ok: {ok} · empty: {empty} · failed: {failed} · **PDFs: {pdfs}**")
                time.sleep(extra_sleep)

        st.success(f"Done. companies ok: {ok} · empty: {empty} · failed: {failed} · PDFs: {pdfs}")

    # ---- results / manifest
    if manifest.exists():
        st.divider()
        st.subheader("Manifest")
        mdf = pd.read_csv(manifest, dtype=str).fillna("")
        st.dataframe(mdf, use_container_width=True, height=340)
        st.download_button("Download manifest CSV", mdf.to_csv(index=False).encode(),
                           "annual_reports_manifest.csv", "text/csv")
else:
    st.info("Upload EQUITY_L.csv to begin. Tip: set 'Limit companies' to 25 for a first test run.")
