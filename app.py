import streamlit as st
import requests
import pandas as pd
import io
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

# openpyxl imported explicitly so Streamlit Cloud picks it up
try:
    import openpyxl
except ImportError:
    st.error("Missing package: openpyxl. Please check requirements.txt")
    st.stop()

st.set_page_config(page_title="MacMap MFN Extractor", page_icon="📊", layout="wide")

st.markdown("""
<style>
[data-testid="stAppViewContainer"] { background: #f8f9fa; }
.main .block-container { padding-top: 2rem; max-width: 960px; }
div[data-testid="metric-container"] {
    background: #ffffff; border: 1px solid #e5e7eb;
    border-radius: 10px; padding: 12px;
}
</style>
""", unsafe_allow_html=True)

# ── API (server-side — no CORS) ───────────────────────────────────────────────
API_URL = "https://www.macmap.org/api/results/customduties"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Accept":     "application/json",
    "Referer":    "https://www.macmap.org/",
}

def fetch_mfn(hs_code, reporter, partner, retries=3):
    params = {"reporter": reporter, "partner": partner, "product": hs_code}
    for attempt in range(retries):
        try:
            r = requests.get(API_URL, params=params, headers=HEADERS, timeout=15)
            if r.status_code != 200:
                if attempt < retries - 1:
                    time.sleep(1)
                    continue
                return (hs_code, "", "", "", f"HTTP_{r.status_code}")
            data   = r.json()
            duties = data.get("CustomDuty", [])
            if isinstance(duties, list):
                mfn = next((d for d in duties if "MFN" in str(d.get("TariffRegime", ""))), None)
                if mfn:
                    return (hs_code,
                            mfn.get("TariffReported", ""),
                            mfn.get("TariffAve", ""),
                            str(data.get("Year", "")),
                            "ok")
            return (hs_code, "", "", str(data.get("Year", "")), "no_data")
        except Exception:
            if attempt < retries - 1:
                time.sleep(2 ** attempt)
            else:
                return (hs_code, "", "", "", "error")
    return (hs_code, "", "", "", "timeout")

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.title("⚙️ Settings")
    reporter = st.text_input("Reporter — Importer code", value="498", help="498 = Moldova")
    partner  = st.text_input("Partner  — Exporter code", value="792", help="792 = Türkiye")
    workers  = st.slider("Parallel requests", 1, 15, 5)
    delay    = st.slider("Delay between batches (s)", 0.0, 2.0, 0.2, 0.1)
    st.divider()
    st.markdown("**Common country codes**")
    st.markdown("""
| Code | Country |
|------|---------|
| 498  | Moldova |
| 792  | Türkiye |
| 276  | Germany |
| 840  | USA     |
| 156  | China   |
| 356  | India   |
| 642  | Romania |
| 804  | Ukraine |
""")

# ── Header ────────────────────────────────────────────────────────────────────
st.title("📊 MacMap MFN Duty Extractor")
st.caption("Bulk-extract MFN applied tariffs from Market Access Map · API called server-side")
st.divider()

# ── Step 1: Upload ────────────────────────────────────────────────────────────
st.subheader("Step 1 — Upload your Excel file")
uploaded = st.file_uploader(
    "Upload Excel or CSV (must have a **'Dutiable HS'** column)",
    type=["xlsx", "xls", "csv"]
)

hs_codes   = []
orig_df    = None
hs_col     = None
tariff_col = None

if uploaded:
    try:
        if uploaded.name.endswith(".csv"):
            orig_df = pd.read_csv(uploaded, dtype=str)
        else:
            orig_df = pd.read_excel(uploaded, dtype=str, engine="openpyxl")

        cols       = [str(c).strip() for c in orig_df.columns]
        hs_col     = "Dutiable HS" if "Dutiable HS" in cols else orig_df.columns[0]
        tariff_col = "Turcia"      if "Turcia"      in cols else None

        raw    = orig_df[hs_col].dropna().astype(str).str.strip()
        hs_codes = list(dict.fromkeys(c for c in raw if c.isdigit()))

        st.success(f"✅ Loaded **{len(hs_codes):,}** unique HS codes from `{uploaded.name}`")
        c1, c2 = st.columns(2)
        c1.info(f"Reading column: **{hs_col}**")
        c2.info(f"Writing to column: **{tariff_col or 'MFN_Tariff (new column)'}**")

    except Exception as e:
        st.error(f"Could not read file: {e}")

with st.expander("Or paste HS codes manually"):
    manual = st.text_area("One HS code per line", height=100,
                          placeholder="010121000\n010129100\n020441000")
    if manual.strip() and not hs_codes:
        hs_codes = list(dict.fromkeys(
            l.strip() for l in manual.strip().splitlines() if l.strip().isdigit()
        ))
        if hs_codes:
            st.info(f"📋 {len(hs_codes):,} codes loaded from text input")

# ── Step 2: Extract ───────────────────────────────────────────────────────────
st.divider()
st.subheader("Step 2 — Extract MFN duties")

if not hs_codes:
    st.info("⬆️ Upload a file or paste HS codes above to get started.")
else:
    st.write(f"Ready to fetch **{len(hs_codes):,}** codes · "
             f"Reporter `{reporter}` · Partner `{partner}` · "
             f"{workers} parallel workers")

    if st.button("▶  Start Extraction", type="primary", use_container_width=True):
        results   = {}
        ok_count  = 0
        nd_count  = 0
        err_count = 0

        prog  = st.progress(0, text="Starting…")
        cols4 = st.columns(4)
        cols4[0].metric("Total",   len(hs_codes))
        m_found  = cols4[1].empty()
        m_nodata = cols4[2].empty()
        m_errors = cols4[3].empty()
        m_found.metric("Found",   0)
        m_nodata.metric("No data", 0)
        m_errors.metric("Errors",  0)

        eta_txt  = st.empty()
        log_area = st.empty()
        log_lines = []

        def log(msg, icon=""):
            ts = datetime.now().strftime("%H:%M:%S")
            log_lines.append(f"`[{ts}]` {icon} {msg}")
            if len(log_lines) > 30:
                log_lines.pop(0)
            log_area.markdown("\n\n".join(log_lines[-20:]))

        start = time.time()
        log(f"Starting {len(hs_codes):,} codes · rep={reporter} par={partner} workers={workers}", "🔵")

        for i in range(0, len(hs_codes), workers):
            batch = hs_codes[i : i + workers]

            with ThreadPoolExecutor(max_workers=workers) as ex:
                futs = {ex.submit(fetch_mfn, hs, reporter, partner): hs for hs in batch}
                for fut in as_completed(futs):
                    hs, tariff, ave, year, status = fut.result()
                    results[hs] = (hs, tariff, ave, year, status)
                    if status == "ok":
                        ok_count += 1
                        log(f"{hs} → **{tariff}**", "🟢")
                    elif "no_data" in status:
                        nd_count += 1
                        log(f"{hs} → no MFN data", "🟡")
                    else:
                        err_count += 1
                        log(f"{hs} → {status}", "🔴")

            done    = min(i + workers, len(hs_codes))
            pct     = done / len(hs_codes)
            elapsed = time.time() - start
            rate    = done / elapsed if elapsed > 0 else 1
            eta     = int((len(hs_codes) - done) / rate)

            prog.progress(pct, text=f"{done:,} / {len(hs_codes):,} ({pct*100:.1f}%)  ·  ETA {eta}s")
            m_found.metric("Found",    ok_count)
            m_nodata.metric("No data", nd_count)
            m_errors.metric("Errors",  err_count)
            eta_txt.caption(f"⏱ {elapsed:.0f}s elapsed · {rate:.1f} codes/sec · ETA {eta}s")

            if i + workers < len(hs_codes):
                time.sleep(delay)

        elapsed = time.time() - start
        prog.progress(1.0, text="✅ Complete!")
        st.success(f"✅ Finished in **{elapsed:.0f}s** · "
                   f"Found: {ok_count} · No data: {nd_count} · Errors: {err_count}")

        # ── Step 3: Download ──────────────────────────────────────────────────
        st.divider()
        st.subheader("Step 3 — Download results")

        if orig_df is not None:
            out_df  = orig_df.copy()
            out_col = tariff_col or "MFN_Tariff"
            if out_col not in out_df.columns:
                out_df[out_col] = ""
            for idx, row in out_df.iterrows():
                hs = str(row.get(hs_col, "")).strip()
                if hs in results:
                    _, tariff, _, _, status = results[hs]
                    out_df.at[idx, out_col] = (
                        tariff      if status == "ok"
                        else "No data" if "no_data" in status
                        else ""
                    )
        else:
            rows   = [(h, t, a, y, s) for h, (h, t, a, y, s) in results.items()]
            out_df = pd.DataFrame(rows, columns=["HS Code", "MFN Tariff", "AVE", "Year", "Status"])

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            out_df.to_excel(writer, index=False, sheet_name="Sheet1")
        buf.seek(0)

        fname = f"MFN_Results_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        st.download_button(
            label               = "⬇️  Download Excel with MFN Results",
            data                = buf,
            file_name           = fname,
            mime                = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type                = "primary",
            use_container_width = True,
        )

        st.markdown("**Preview — last 20 results**")
        preview = [(h, t, a, y, s) for h, (h, t, a, y, s) in list(results.items())[-20:]]
        st.dataframe(
            pd.DataFrame(preview, columns=["HS Code", "Applied Tariff", "AVE", "Year", "Status"]),
            use_container_width=True
        )
