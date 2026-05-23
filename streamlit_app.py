# =============================================================================
#  Portfolio Analyser — Google Finance PDF → Tables → Analytics
#  Run:  pip install -r requirements.txt
#        streamlit run streamlit_app.py
# =============================================================================

import json
import os
import re
import zipfile
from datetime import datetime
from io import BytesIO

import pandas as pd
import pdfplumber
import plotly.express as px
import streamlit as st

# ── Adobe PDF Services SDK 4.2.0 (optional) ──────────────────────────────────
try:
    from adobe.pdfservices.operation.auth.service_principal_credentials import (
        ServicePrincipalCredentials,
    )
    from adobe.pdfservices.operation.pdf_services import PDFServices
    from adobe.pdfservices.operation.pdf_services_media_type import PDFServicesMediaType
    from adobe.pdfservices.operation.pdfjobs.jobs.extract_pdf_job import ExtractPDFJob
    from adobe.pdfservices.operation.pdfjobs.params.extract_pdf.extract_element_type import (
        ExtractElementType,
    )
    from adobe.pdfservices.operation.pdfjobs.params.extract_pdf.extract_pdf_params import (
        ExtractPDFParams,
    )
    from adobe.pdfservices.operation.pdfjobs.result.extract_pdf_result import ExtractPDFResult

    ADOBE_SDK = True
except ImportError:
    ADOBE_SDK = False

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Portfolio Analyser",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="collapsed",
)
st.markdown("""
<style>
[data-testid="stMetricValue"] { font-size: 1.2rem; font-weight: 700; }
.block-container { padding-top: 1rem; padding-bottom: 2rem; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# SESSION STATE INIT
# ─────────────────────────────────────────────────────────────────────────────
_DEFAULTS: dict = {
    "holdings":  pd.DataFrame(),
    "activity":  pd.DataFrame(),
    "lots":      pd.DataFrame(),
    "meta":      {"name": "My Portfolio", "total_val": 0.0,
                  "total_gain": 0.0, "day_gain": 0.0},
    "parse_log": [],
}
for _k, _v in _DEFAULTS.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def _c(s) -> float | None:
    """'₹1,23,456.78' / '+₹…' / '-89,052' → float or None."""
    if s is None:
        return None
    try:
        return float(str(s).replace("₹", "").replace(",", "")
                     .replace("+", "").strip())
    except Exception:
        return None


def _d(s: str) -> str:
    """Parse varied date strings → 'YYYY-MM-DD'."""
    s = str(s).strip()
    for fmt in ("%m/%d/%y", "%m/%d/%Y", "%b %d, %Y",
                "%B %d, %Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except Exception:
            pass
    return s


def _to_excel(**sheets) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
    return buf.getvalue()


def _empty_holdings() -> pd.DataFrame:
    return pd.DataFrame(columns=[
        "symbol", "name", "sector", "qty", "avg_buy", "cmp",
        "current_value", "unrealised_pl", "unrealised_pl_pct",
        "day_pct", "n_lots",
    ])


def _empty_activity() -> pd.DataFrame:
    return pd.DataFrame(columns=[
        "date", "symbol", "type", "qty", "price", "amount",
        "gain_pct", "gain_amount", "days_held", "note",
    ])


# ─────────────────────────────────────────────────────────────────────────────
# PDF TEXT EXTRACTION
# ─────────────────────────────────────────────────────────────────────────────
def extract_text(pdf_file) -> str:
    pages = []
    try:
        pdf_file.seek(0)
        with pdfplumber.open(pdf_file) as pdf:
            for page in pdf.pages:
                t = page.extract_text(x_tolerance=3, y_tolerance=3)
                if t:
                    pages.append(t)
    except Exception as e:
        st.error(f"PDF read error: {e}")
    return "\n".join(pages)


def adobe_extract_text(pdf_file, client_id: str, client_secret: str) -> str:
    """
    Use Adobe PDF Extract API (SDK 4.2.0) for high-fidelity structured extraction.
    Returns page-ordered plain text. Falls back to pdfplumber on any error.
    """
    if not ADOBE_SDK:
        st.warning("Adobe SDK not installed — run: `pip install pdfservices-sdk==4.2.0`")
        return extract_text(pdf_file)
    try:
        pdf_file.seek(0)
        input_stream = pdf_file.read()

        credentials = ServicePrincipalCredentials(
            client_id=client_id,
            client_secret=client_secret,
        )
        pdf_services = PDFServices(credentials=credentials)

        # Upload asset
        input_asset = pdf_services.upload(
            input_stream=input_stream,
            mime_type=PDFServicesMediaType.PDF,
        )

        # Build extract job — text elements only
        params = ExtractPDFParams(
            elements_to_extract=[ExtractElementType.TEXT]
        )
        job      = ExtractPDFJob(input_asset=input_asset, extract_pdf_params=params)
        location = pdf_services.submit(job)

        # Poll until complete, retrieve ZIP
        pdf_services_response = pdf_services.get_job_result(location, ExtractPDFResult)
        result_asset = pdf_services_response.get_result().get_resource()
        stream_asset = pdf_services.get_content(result_asset)
        zip_bytes = BytesIO(stream_asset.get_input_stream())

        # Parse structuredData.json — sort by page → y → x for reading order
        with zipfile.ZipFile(zip_bytes) as zf:
            with zf.open("structuredData.json") as jf:
                data = json.load(jf)

        positioned = []
        for el in data.get("elements", []):
            if "Text" not in el:
                continue
            page   = el.get("Page", 0)
            bounds = el.get("Bounds", [0, 0, 0, 0])   # [x1, y1, x2, y2]
            # PDF y-axis is bottom-up → negate y2 for top-to-bottom sort
            positioned.append((page, -bounds[3], bounds[0], el["Text"]))

        positioned.sort(key=lambda r: (r[0], r[1], r[2]))
        extracted = "\n".join(r[3] for r in positioned)
        st.toast(f"Adobe: extracted {len(positioned)} text elements", icon="✅")
        return extracted

    except Exception as exc:
        st.warning(f"Adobe extraction error: {exc} — falling back to pdfplumber.")
        pdf_file.seek(0)
        return extract_text(pdf_file)


def detect_pdf_type(text: str) -> str:
    n = len(re.findall(r"(purchase|sale)\s+₹", text, re.I))
    return "activity" if n >= 3 else "holdings"


# ─────────────────────────────────────────────────────────────────────────────
# ACTIVITY PARSER
# ─────────────────────────────────────────────────────────────────────────────
def parse_activity(text: str):
    log, rows = [], []
    lines = [l.strip() for l in text.splitlines() if l.strip()]

    RX_TX   = re.compile(r"^([A-Z]{1,15})\s+(purchase|sale)\s+₹([\d,]+\.?\d*)$")
    RX_DET  = re.compile(
        r"(\d{1,2}/\d{1,2}/\d{2,4})\s*[·•]\s*(\d[\d,]*)\s+shares?\s+at\s+₹([\d,]+\.?\d*)"
    )
    RX_GAIN = re.compile(
        r"(?:Gain|Returns)\s+([\d.]+)%,?\s*([+\-]?[\d,]+\.?\d*)\s+Invested\s+(\d+)\s+days?"
    )

    i = 0
    while i < len(lines):
        m = RX_TX.match(lines[i])
        if m:
            sym, tt, amt = m.groups()
            row = {
                "date": None, "symbol": sym,
                "type": "BUY" if tt == "purchase" else "SELL",
                "qty": None, "price": None, "amount": _c(amt),
                "gain_pct": None, "gain_amount": None,
                "days_held": None, "note": "",
            }
            for j in range(i + 1, min(i + 8, len(lines))):
                if RX_TX.match(lines[j]):
                    break
                if not row["date"]:
                    dm = RX_DET.search(lines[j])
                    if dm:
                        d, q, p = dm.groups()
                        row["date"]  = _d(d)
                        row["qty"]   = int(q.replace(",", ""))
                        row["price"] = _c(p)
                gm = RX_GAIN.search(lines[j]) if row["type"] == "SELL" else None
                if gm:
                    gp, ga, ds = gm.groups()
                    row["gain_pct"]    = float(gp) * (-1 if "-" in ga else 1)
                    row["gain_amount"] = _c(ga)
                    row["days_held"]   = int(ds)
            rows.append(row)
            log.append(
                f"{'BUY' if row['type']=='BUY' else 'SELL':4s}  "
                f"{sym:<12} {row['date'] or '?':10s}  "
                f"×{row['qty'] or '?'}  @₹{row['price'] or '?'}"
            )
        i += 1

    log.insert(0, f"Activity parser → {len(rows)} trades")
    if not rows:
        log.append("⚠️  No trades found — check PDF format")

    df = pd.DataFrame(rows)
    if not df.empty:
        df["date"] = pd.to_datetime(df["date"], errors="coerce")
        df = df.sort_values("date", ascending=False).reset_index(drop=True)
    return df, log


# ─────────────────────────────────────────────────────────────────────────────
# HOLDINGS PARSER
# ─────────────────────────────────────────────────────────────────────────────
_SKIP_WORDS = {
    "Finance", "Search for", "Classic Beta", "Record another",
    "Sort by", "SYMBOL NAME", "PURCHASE DATE", "PURCHASE PRICE",
    "Visualize", "Add comparison", "Clear all", "HOME", "Watchlist",
    "DAY GAIN", "TOTAL GAIN", "100% stocks", "Investments", "Activity",
    "News and events", "Portfolio highlights", "Discover more",
    "Recently searched", "You may be interested in",
    "Help", "Send feedback", "Privacy", "Terms", "Disclaimer",
}

_PRIVATE_USE_CHARS = re.compile(r"[\ue000-\uf8ff]")

# Current Google Finance exports flatten a holding and each lot into one line.
_RX_HOLD = re.compile(
    r"^([A-Z][A-Z0-9._&-]{1,14})\s+(.+?)\s+₹([\d,]+\.?\d*)\s+([\d,]+|Add)\s+"
    r"([+\-]?₹[\d,]+\.?\d*)\s+([\d.]+)%\s+₹([\d,]+\.?\d*)\s*$"
)
_RX_HOLD_LEGACY = re.compile(r"^([A-Z]{2,12})\s+(.+?)\s+(\d{1,6})\s+₹([\d,]+\.?\d*)\s*$")
_RX_LOT = re.compile(
    r"^([A-Za-z]{3,9}\.?\s+\d{1,2},?\s*\d{4})\s+₹([\d,]+\.?\d*)\s+([\d,]+)\s+"
    r"([+\-]?₹[\d,]+\.?\d*)\s+([\d.]+)%\s+₹([\d,]+\.?\d*)\s*$"
)
_RX_LD = re.compile(r"^([A-Za-z]{3,9}\.?\s+\d{1,2},?\s*\d{4})\s+([\d,]+)\s*$")
_RX_LP = re.compile(
    r"^₹([\d,]+\.?\d*)\s+([+\-]?₹[\d,]+\.?\d*)\s+([\d.]+)%\s+₹([\d,]+\.?\d*)"
)
_RX_CMP = re.compile(
    r"^₹([\d,]+\.?\d*)\s+([+\-]₹[\d,]+\.?\d*)\s+([\d.]+)%\s*$"
)


def _clean_pdf_line(line: str) -> str:
    line = _PRIVATE_USE_CHARS.sub(" ", str(line or ""))
    return re.sub(r"\s+", " ", line).strip()


def parse_holdings(text: str):
    log, h_list, l_list = [], [], []
    meta: dict = {}

    m = re.search(
        r"DAY GAIN\s+TOTAL GAIN[\s\S]{0,120}?([+\-]?₹[\d,]+\.\d{2})\s+([+\-]?₹[\d,]+\.\d{2})",
        text,
    )
    if m:
        meta["day_gain"] = _c(m.group(1))
        meta["total_gain"] = _c(m.group(2))
    else:
        m = re.search(r"DAY GAIN\s*\n([+\-]?₹[\d,]+\.\d{2})", text)
        if m:
            meta["day_gain"] = _c(m.group(1))
        m = re.search(r"TOTAL GAIN\s*\n([+\-]?₹[\d,]+\.\d{2})", text)
        if m:
            meta["total_gain"] = _c(m.group(1))

    cur, pending = None, []

    for raw in text.splitlines():
        line = _clean_pdf_line(raw)
        if not line:
            continue
        if any(w in line for w in _SKIP_WORDS):
            continue

        hm = _RX_HOLD.match(line)
        if hm:
            sym, name, cmp_, qty, day_chg, day_pct, val = hm.groups()
            if cur:
                _finalise(cur, pending, h_list, l_list, log)
            qty_num = 0 if qty == "Add" else int(qty.replace(",", ""))
            cur = None
            pending = []
            if qty_num and _c(val):
                cur = {
                    "symbol": sym,
                    "name": name.strip(),
                    "qty": qty_num,
                    "current_value": _c(val),
                    "cmp": _c(cmp_),
                    "day_pct": float(day_pct) * (-1 if "-" in day_chg else 1),
                }
            continue

        hm = _RX_HOLD_LEGACY.match(line)
        if hm:
            sym, name, qty, val = hm.groups()
            if 2 <= len(sym) <= 12:
                if cur:
                    _finalise(cur, pending, h_list, l_list, log)
                cur = {
                    "symbol": sym, "name": name.strip(),
                    "qty": int(qty), "current_value": _c(val),
                    "cmp": None, "day_pct": None,
                }
                pending = []
            continue

        if cur is None:
            continue

        lotm = _RX_LOT.match(line)
        if lotm:
            d, bp, q, gv, gpct, lv = lotm.groups()
            pending.append({
                "date": _d(d), "qty": int(q.replace(",", "")),
                "buy_price": _c(bp),
                "gain_val": _c(gv),
                "gain_pct": float(gpct) * (-1 if "-" in gv else 1),
                "lot_val": _c(lv),
            })
            continue

        ldm = _RX_LD.match(line)
        if ldm:
            d, q = ldm.groups()
            pending.append({
                "date": _d(d), "qty": int(q.replace(",", "")),
                "buy_price": None, "gain_val": None,
                "gain_pct": None, "lot_val": None,
            })
            continue

        lpm = _RX_LP.match(line)
        if lpm:
            bp, gv, gpct, lv = lpm.groups()
            for lot in pending:
                if lot["buy_price"] is None:
                    lot["buy_price"] = _c(bp)
                    lot["gain_val"]  = _c(gv.replace("₹", ""))
                    lot["gain_pct"]  = float(gpct) * (-1 if "-" in gv else 1)
                    lot["lot_val"]   = _c(lv)
                    break
            continue

        cpm = _RX_CMP.match(line)
        if cpm:
            cmp_, day_chg, day_pct = cpm.groups()
            cur["cmp"]     = _c(cmp_)
            cur["day_pct"] = float(day_pct) * (-1 if "-" in day_chg else 1)
            continue

    if cur:
        _finalise(cur, pending, h_list, l_list, log)

    hdf = pd.DataFrame(h_list) if h_list else pd.DataFrame()
    ldf = pd.DataFrame(l_list) if l_list else pd.DataFrame()
    if not hdf.empty:
        meta.setdefault("total_val", float(hdf["current_value"].sum(skipna=True)))
    log.insert(0, f"Holdings parser → {len(h_list)} stocks, {len(l_list)} lots")
    return hdf, ldf, meta, log


def _finalise(cur, pending, h_list, l_list, log):
    valid = [p for p in pending if p["buy_price"] is not None]
    if valid:
        total_cost = sum(p["buy_price"] * p["qty"] for p in valid)
        total_qty  = sum(p["qty"] for p in valid)
        avg_buy    = total_cost / total_qty if total_qty else None
        total_pl   = sum((p["gain_val"] or 0) for p in valid)
    else:
        avg_buy = total_pl = None

    cv       = cur["current_value"]
    invested = (cv - (total_pl or 0)) if cv else None
    pl_pct   = (total_pl / invested * 100) if invested and total_pl is not None else None

    h_list.append({
        "symbol":            cur["symbol"],
        "name":              cur["name"],
        "sector":            "",
        "qty":               cur["qty"],
        "avg_buy":           round(avg_buy, 2) if avg_buy is not None else None,
        "cmp":               cur["cmp"],
        "current_value":     cv,
        "unrealised_pl":     round(total_pl, 2)  if total_pl is not None else None,
        "unrealised_pl_pct": round(pl_pct, 2)    if pl_pct  is not None else None,
        "day_pct":           cur["day_pct"],
        "n_lots":            len(valid),
    })
    for p in valid:
        l_list.append({
            "symbol":    cur["symbol"],
            "name":      cur["name"],
            "buy_date":  p["date"],
            "qty":       p["qty"],
            "buy_price": p["buy_price"],
            "gain_val":  p["gain_val"],
            "gain_pct":  p["gain_pct"],
            "lot_value": p["lot_val"],
        })
    log.append(
        f"  {cur['symbol']:<12} ×{cur['qty']:>5}  "
        f"₹{(cv or 0):>12,.0f}  ({len(valid)} lots)"
    )


# ─────────────────────────────────────────────────────────────────────────────
# PARSE DRIVER
# ─────────────────────────────────────────────────────────────────────────────
def do_parse(h_file, a_file):
    log: list[str] = []

    # Resolve Adobe credentials: session state > env vars
    adobe_cfg = st.session_state.get("adobe") or {}
    cid = adobe_cfg.get("id")  or os.environ.get("PDF_SERVICES_CLIENT_ID",  "")
    csc = adobe_cfg.get("secret") or os.environ.get("PDF_SERVICES_CLIENT_SECRET", "")
    use_adobe = ADOBE_SDK and bool(cid) and bool(csc)
    log.append(f"Extraction engine: {'Adobe PDF Services' if use_adobe else 'pdfplumber'}")

    def _get_text(f, engine: str | None = None) -> str:
        engine = engine or ("adobe" if use_adobe else "pdfplumber")
        if engine == "adobe" and use_adobe:
            return adobe_extract_text(f, cid, csc)
        return extract_text(f)

    def _load_holdings(txt: str) -> bool:
        hdf, ldf, meta, plog = parse_holdings(txt)
        log.extend(f"  {l}" for l in plog)
        if hdf.empty:
            return False
        st.session_state.holdings = hdf
        st.session_state.lots     = ldf
        st.session_state.meta.update(meta)
        return True

    def _load_activity(txt: str) -> bool:
        adf, plog = parse_activity(txt)
        log.extend(f"  {l}" for l in plog)
        if adf.empty:
            return False
        st.session_state.activity = adf
        return True

    with st.spinner("Parsing PDFs…"):
        if h_file:
            txt = _get_text(h_file)
            dtype = detect_pdf_type(txt)
            log.append(f"── {h_file.name}  →  detected as: {dtype}")
            if not _load_holdings(txt):
                if use_adobe:
                    log.append("  ↳ Holdings empty with Adobe text — retrying with pdfplumber")
                    txt = _get_text(h_file, engine="pdfplumber")
                    log.append(
                        f"  ↳ {h_file.name}  →  pdfplumber retry detected as: {detect_pdf_type(txt)}"
                    )
                    if not _load_holdings(txt):
                        log.append("  ↳ Holdings still empty after pdfplumber retry")
                else:
                    log.append("  ↳ Holdings still empty after parse")
        if a_file:
            txt   = _get_text(a_file)
            dtype = detect_pdf_type(txt)
            log.append(f"── {a_file.name}  →  detected as: {dtype}")
            if dtype == "activity":
                if not _load_activity(txt):
                    if use_adobe:
                        log.append("  ↳ Activity empty with Adobe text — retrying with pdfplumber")
                        txt = _get_text(a_file, engine="pdfplumber")
                        log.append(
                            f"  ↳ {a_file.name}  →  pdfplumber retry detected as: {detect_pdf_type(txt)}"
                        )
                    if not _load_activity(txt):
                        _load_holdings(txt)
            else:
                if not _load_holdings(txt):
                    if use_adobe:
                        log.append("  ↳ Holdings empty with Adobe text — retrying with pdfplumber")
                        txt = _get_text(a_file, engine="pdfplumber")
                        log.append(
                            f"  ↳ {a_file.name}  →  pdfplumber retry detected as: {detect_pdf_type(txt)}"
                        )
                    if not _load_holdings(txt):
                        _load_activity(txt)

    st.session_state.parse_log = log


# ─────────────────────────────────────────────────────────────────────────────
# TAB 1 — UPLOAD & PARSE
# ─────────────────────────────────────────────────────────────────────────────
def tab_upload():
    st.markdown("## 📤 Upload Google Finance PDFs")
    st.info(
        "**How to export:** Open your Google Finance portfolio → press **Ctrl+P / ⌘P** "
        "→ *Save as PDF*.  "
        "Do it once on the **Investments** view (holdings) and once on the **Activity** tab (trades).",
        icon="ℹ️",
    )

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("### 📋 Holdings / Investments PDF")
        st.caption("Shows current portfolio with lot-level purchase details")
        h_file = st.file_uploader(
            "holdings_pdf", type="pdf", key="up_h_file", label_visibility="collapsed"
        )
    with c2:
        st.markdown("### 📁 Activity / Transactions PDF")
        st.caption("Shows full buy/sell history")
        a_file = st.file_uploader(
            "activity_pdf", type="pdf", key="up_a_file", label_visibility="collapsed"
        )

    if h_file or a_file:
        if st.button("🚀  Parse PDFs", type="primary",
                     use_container_width=True, key="up_btn_parse"):
            do_parse(h_file, a_file)
            st.rerun()

    # Status
    s1, s2 = st.columns(2)
    if st.session_state.holdings.empty:
        s1.warning("Holdings: not loaded", icon="⚠️")
    else:
        s1.success(f"Holdings: **{len(st.session_state.holdings)} stocks** ✅")
    if st.session_state.activity.empty:
        s2.warning("Activity: not loaded", icon="⚠️")
    else:
        s2.success(f"Activity: **{len(st.session_state.activity)} trades** ✅")

    # CSV / Excel import
    with st.expander("📥  Import from CSV or Excel instead"):
        ic1, ic2 = st.columns(2)
        with ic1:
            hcsv = st.file_uploader(
                "Holdings CSV/Excel", type=["csv", "xlsx"], key="up_h_csv"
            )
            if hcsv:
                df = (pd.read_csv(hcsv) if hcsv.name.endswith(".csv")
                      else pd.read_excel(hcsv))
                st.session_state.holdings = df
                st.success(f"Loaded {len(df)} holdings")
        with ic2:
            acsv = st.file_uploader(
                "Activity CSV/Excel", type=["csv", "xlsx"], key="up_a_csv"
            )
            if acsv:
                df = (pd.read_csv(acsv) if acsv.name.endswith(".csv")
                      else pd.read_excel(acsv))
                st.session_state.activity = df
                st.success(f"Loaded {len(df)} trades")

    # Parse log
    if st.session_state.parse_log:
        with st.expander(
            "🔍  Parse log",
            expanded=st.session_state.holdings.empty or st.session_state.activity.empty,
        ):
            st.code("\n".join(st.session_state.parse_log), language=None)

    # Metadata override
    with st.expander("⚙️  Portfolio metadata (manual override)"):
        mc = st.columns(4)
        nm = mc[0].text_input(
            "Name", value=st.session_state.meta.get("name", "My Portfolio"),
            key="up_meta_name"
        )
        tv = mc[1].number_input(
            "Total Value ₹",
            value=float(st.session_state.meta.get("total_val", 0) or 0),
            format="%.2f", key="up_meta_tv"
        )
        tg = mc[2].number_input(
            "Total Gain ₹",
            value=float(st.session_state.meta.get("total_gain", 0) or 0),
            format="%.2f", key="up_meta_tg"
        )
        dg = mc[3].number_input(
            "Day Gain ₹",
            value=float(st.session_state.meta.get("day_gain", 0) or 0),
            format="%.2f", key="up_meta_dg"
        )
        if st.button("💾  Save metadata", key="up_btn_meta_save"):
            st.session_state.meta.update(
                {"name": nm, "total_val": tv, "total_gain": tg, "day_gain": dg}
            )
            st.toast("Metadata saved!", icon="✅")

    # ── Adobe PDF Services API ────────────────────────────────────────────
    with st.expander("🔑  Adobe PDF Services API — enhanced extraction"):
        # SDK status badge
        if ADOBE_SDK:
            st.success("✅  `pdfservices-sdk` is installed and ready.", icon="✅")
        else:
            st.error(
                "❌  SDK not found.  Run: `pip install pdfservices-sdk==4.2.0`",
                icon="❌",
            )

        st.markdown("""
**Why use Adobe?**  
`pdfplumber` works for most Google Finance exports.  
Adobe's Extract API returns a structured JSON with precise bounding-box positions,
making it significantly more reliable on multi-column or densely formatted PDFs.

**Setup** (one-time):
1. Get free credentials → [developer.adobe.com](https://developer.adobe.com/document-services/docs/overview/)
2. Either set environment variables **or** paste below — env vars take priority.
```
PDF_SERVICES_CLIENT_ID=your_id
PDF_SERVICES_CLIENT_SECRET=your_secret
```
        """)

        # Show env var status
        env_id  = os.environ.get("PDF_SERVICES_CLIENT_ID",  "")
        env_sec = os.environ.get("PDF_SERVICES_CLIENT_SECRET", "")
        if env_id and env_sec:
            st.info(
                f"🌍  Environment variables detected — Client ID: `{env_id[:8]}…`  "
                "(credentials will be used automatically on next parse)",
                icon="ℹ️",
            )
        else:
            st.caption("No env vars found — paste credentials below:")

        saved = st.session_state.get("adobe", {})
        aid = st.text_input(
            "Client ID",
            value=saved.get("id", ""),
            type="password",
            key="up_adobe_id",
            placeholder="e.g. abc123def456…",
        )
        asc = st.text_input(
            "Client Secret",
            value=saved.get("secret", ""),
            type="password",
            key="up_adobe_sec",
            placeholder="••••••••",
        )
        if st.button("💾  Save Adobe credentials", key="up_btn_adobe_save"):
            if aid and asc:
                st.session_state["adobe"] = {"id": aid, "secret": asc}
                st.success("Credentials saved — Adobe will be used on next parse.", icon="🔑")
            else:
                st.warning("Enter both Client ID and Client Secret.")

        if st.session_state.get("adobe"):
            st.caption(
                f"Active session credentials: `{st.session_state['adobe']['id'][:8]}…`"
            )


# ─────────────────────────────────────────────────────────────────────────────
# TAB 2 — ANALYTICS
# ─────────────────────────────────────────────────────────────────────────────
def tab_analytics():
    h    = st.session_state.holdings
    a    = st.session_state.activity
    meta = st.session_state.meta

    if h.empty and a.empty:
        st.info("Upload PDFs in the **Upload & Parse** tab first.", icon="👆")
        return

    st.markdown("## 📊 Portfolio Analytics")

    # KPIs
    tv  = float(h["current_value"].sum()) if "current_value" in h.columns and not h.empty \
          else float(meta.get("total_val") or 0)
    tpl = float(h["unrealised_pl"].sum()) if "unrealised_pl" in h.columns and not h.empty \
          else float(meta.get("total_gain") or 0)
    inv = tv - tpl if tv else 0
    pct = (tpl / inv * 100) if inv else 0
    dg  = float(meta.get("day_gain") or 0)
    nw  = int((h["unrealised_pl"] > 0).sum()) if "unrealised_pl" in h.columns else 0
    nl  = int((h["unrealised_pl"] < 0).sum()) if "unrealised_pl" in h.columns else 0

    rpl = 0.0
    if not a.empty and "gain_amount" in a.columns:
        mask = a["type"] == "SELL"
        if "price" in a.columns:
            mask &= a["price"].fillna(99) > 5
        rpl = float(a.loc[mask, "gain_amount"].sum(skipna=True))

    k = st.columns(6)
    k[0].metric("Portfolio NAV",  f"₹{tv:,.0f}")
    k[1].metric("Invested",       f"₹{inv:,.0f}")
    k[2].metric("Unrealised P&L", f"₹{tpl:,.0f}", f"{pct:+.2f}%")
    k[3].metric("Realised P&L",   f"₹{rpl:,.0f}")
    k[4].metric("Day Gain",       f"₹{dg:,.0f}")
    k[5].metric("Winners / Losers", f"{nw}  /  {nl}")

    st.divider()

    # Filters
    with st.expander("🔧  Filters", expanded=False):
        fc = st.columns(3)
        has_sec = bool(
            not h.empty and "sector" in h.columns
            and h["sector"].fillna("").ne("").any()
        )
        secs    = ["All"] + (sorted(h["sector"].dropna().unique()) if has_sec else [])
        sel_sec = fc[0].selectbox("Sector",     secs,
                                   key="an_sec")
        pl_fil  = fc[1].selectbox("P&L Filter",
                                   ["All", "Winners", "Losers"],
                                   key="an_pl")
        sym_q   = fc[2].text_input("Symbol search", key="an_sym")

    hf = h.copy() if not h.empty else pd.DataFrame()
    if not hf.empty:
        if sel_sec != "All" and "sector" in hf.columns:
            hf = hf[hf["sector"] == sel_sec]
        if pl_fil == "Winners" and "unrealised_pl" in hf.columns:
            hf = hf[hf["unrealised_pl"] > 0]
        elif pl_fil == "Losers" and "unrealised_pl" in hf.columns:
            hf = hf[hf["unrealised_pl"] < 0]
        if sym_q and "symbol" in hf.columns:
            hf = hf[hf["symbol"].str.upper().str.contains(sym_q.upper(), na=False)]

    # Holdings charts
    if not hf.empty and "current_value" in hf.columns:
        r1a, r1b = st.columns(2)
        r2a, r2b = st.columns(2)

        # Concentration
        cv_df = hf.sort_values("current_value", ascending=False).head(20)
        fig = px.bar(cv_df, x="symbol", y="current_value",
                     color="sector" if has_sec else None,
                     title="Holding Concentration — Top 20 by Value",
                     labels={"current_value": "₹ Value", "symbol": ""})
        fig.update_layout(height=320, showlegend=has_sec)
        r1a.plotly_chart(fig, use_container_width=True)

        # P&L ₹
        if "unrealised_pl" in hf.columns:
            pl_df = hf.dropna(subset=["unrealised_pl"]).sort_values("unrealised_pl")
            fig = px.bar(pl_df, y="symbol", x="unrealised_pl", orientation="h",
                         title="Unrealised P&L (₹)",
                         color="unrealised_pl",
                         color_continuous_scale=["#DC2626", "#FEF9C3", "#16A34A"],
                         labels={"unrealised_pl": "₹ P&L", "symbol": ""})
            fig.update_layout(height=320, coloraxis_showscale=False)
            r1b.plotly_chart(fig, use_container_width=True)

        # Allocation pie
        if has_sec:
            grp = hf.groupby("sector")["current_value"].sum().reset_index()
            fig = px.pie(grp, names="sector", values="current_value",
                         title="Sector Allocation", hole=0.42)
        else:
            top = hf.nlargest(12, "current_value")
            fig = px.pie(top, names="symbol", values="current_value",
                         title="Allocation by Stock (Top 12)", hole=0.42)
        fig.update_layout(height=320)
        r2a.plotly_chart(fig, use_container_width=True)

        # Return %
        if "unrealised_pl_pct" in hf.columns:
            pct_df = hf.dropna(subset=["unrealised_pl_pct"]).sort_values("unrealised_pl_pct")
            fig = px.bar(pct_df, y="symbol", x="unrealised_pl_pct", orientation="h",
                         title="Return % by Stock",
                         color="unrealised_pl_pct",
                         color_continuous_scale=["#DC2626", "#FEF9C3", "#16A34A"],
                         labels={"unrealised_pl_pct": "Return %", "symbol": ""})
            fig.update_layout(height=320, coloraxis_showscale=False)
            r2b.plotly_chart(fig, use_container_width=True)

    # Activity charts
    if not a.empty:
        st.divider()
        st.markdown("### 📁 Trade Activity")
        ac1, ac2 = st.columns(2)

        if "date" in a.columns and "amount" in a.columns:
            at = a.copy()
            at["date"]  = pd.to_datetime(at["date"], errors="coerce")
            at["month"] = at["date"].dt.to_period("M").astype(str)
            monthly = at.groupby(["month", "type"])["amount"].sum().reset_index()
            fig = px.bar(monthly, x="month", y="amount", color="type",
                         barmode="group", title="Monthly Trade Volume (₹)",
                         color_discrete_map={"BUY": "#2563EB", "SELL": "#16A34A"},
                         labels={"amount": "₹", "month": ""})
            fig.update_layout(height=300)
            ac1.plotly_chart(fig, use_container_width=True)

        if "gain_amount" in a.columns:
            price_ok = (a["price"].fillna(99) > 5) if "price" in a.columns \
                       else pd.Series(True, index=a.index)
            sells = a[(a["type"] == "SELL") & price_ok].dropna(subset=["gain_amount"])
            if not sells.empty:
                by_sym = (sells.groupby("symbol")["gain_amount"].sum()
                          .reset_index().sort_values("gain_amount"))
                fig = px.bar(by_sym, y="symbol", x="gain_amount", orientation="h",
                             title="Realised P&L by Symbol (₹)",
                             color="gain_amount",
                             color_continuous_scale=["#DC2626", "#FEF9C3", "#16A34A"],
                             labels={"gain_amount": "₹ P&L", "symbol": ""})
                fig.update_layout(height=300, coloraxis_showscale=False)
                ac2.plotly_chart(fig, use_container_width=True)

        # Anomaly banner
        if "price" in a.columns and "qty" in a.columns:
            anom = a[
                (a["type"] == "SELL") &
                (a["price"].fillna(99) < 5) &
                (a["qty"].fillna(0) > 10)
            ]
            if not anom.empty:
                syms = ", ".join(anom["symbol"].unique())
                st.warning(
                    f"⚠️ **{len(anom)} suspected data anomalies** — SELL records "
                    f"with price < ₹5 ({syms}). Likely Google Finance data errors. "
                    "Check the Activity tab for details.",
                )


# ─────────────────────────────────────────────────────────────────────────────
# TAB 3 — HOLDINGS TABLE
# ─────────────────────────────────────────────────────────────────────────────
def tab_holdings():
    st.markdown("## 📋 Holdings — Raw Data")
    h = st.session_state.holdings

    if h.empty:
        st.info("No holdings loaded yet. Upload a PDF or import a CSV in the Upload tab.", icon="ℹ️")
        if st.button("➕  Start with a blank holdings table", key="hd_btn_blank"):
            st.session_state.holdings = _empty_holdings()
            st.rerun()
        return

    # Controls
    cc = st.columns([3, 2, 2, 2])
    all_cols = h.columns.tolist()
    vis = cc[1].multiselect("Columns", all_cols, default=all_cols, key="hd_vis")
    srt = cc[2].selectbox("Sort by", ["—"] + all_cols,  key="hd_srt")
    asc = cc[3].checkbox("Ascending", value=False,       key="hd_asc")
    cc[0].caption(
        f"**{len(h)} holdings** · Edit inline · Add / delete rows with the ＋ / 🗑 buttons"
    )

    disp = h[vis].copy() if vis else h.copy()
    if srt != "—" and srt in disp.columns:
        disp = disp.sort_values(srt, ascending=asc)

    col_cfg = {
        "symbol":            st.column_config.TextColumn("Symbol",    width="small"),
        "name":              st.column_config.TextColumn("Name",      width="medium"),
        "sector":            st.column_config.TextColumn("Sector"),
        "qty":               st.column_config.NumberColumn("Qty",      format="%d"),
        "avg_buy":           st.column_config.NumberColumn("Avg Buy ₹", format="%.2f"),
        "cmp":               st.column_config.NumberColumn("CMP ₹",    format="%.2f"),
        "current_value":     st.column_config.NumberColumn("Value ₹",  format="%.0f"),
        "unrealised_pl":     st.column_config.NumberColumn("P&L ₹",    format="%.2f"),
        "unrealised_pl_pct": st.column_config.NumberColumn("P&L %",    format="%.2f"),
        "day_pct":           st.column_config.NumberColumn("Day %",    format="%.2f"),
        "n_lots":            st.column_config.NumberColumn("Lots",     format="%d"),
    }

    edited = st.data_editor(
        disp,
        num_rows="dynamic",
        use_container_width=True,
        column_config={k: v for k, v in col_cfg.items() if k in (vis or all_cols)},
        key="hd_editor",
    )

    # Action buttons
    bc = st.columns([2, 2, 2, 4])
    if bc[0].button("💾  Save edits", type="primary", key="hd_btn_save"):
        st.session_state.holdings = edited
        st.toast("Holdings saved!", icon="✅")

    csv_buf = BytesIO()
    edited.to_csv(csv_buf, index=False)
    bc[1].download_button(
        "📥  Download CSV",
        csv_buf.getvalue(),
        "holdings.csv",
        "text/csv",
        key="hd_btn_csv",
    )

    xl = _to_excel(Holdings=edited, Lots=st.session_state.lots)
    bc[2].download_button(
        "📥  Download Excel",
        xl,
        "holdings.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="hd_btn_xl",
    )

    # Footer totals
    st.divider()
    sf = st.columns(5)
    sf[0].metric("Stocks", len(edited))
    if "current_value" in edited.columns:
        sf[1].metric("Total Value",  f"₹{edited['current_value'].sum():,.0f}")
    if "unrealised_pl" in edited.columns:
        tot = edited["unrealised_pl"].sum()
        sf[2].metric("Total P&L",   f"₹{tot:,.0f}")
        sf[3].metric("Winners",     int((edited["unrealised_pl"] > 0).sum()))
        sf[4].metric("Losers",      int((edited["unrealised_pl"] < 0).sum()))

    # Lot detail
    if not st.session_state.lots.empty:
        with st.expander(
            f"🔍  Lot-level detail — {len(st.session_state.lots)} lots"
        ):
            sym_opts = ["All"] + sorted(
                st.session_state.lots["symbol"].unique().tolist()
            )
            sym_f = st.selectbox("Filter by symbol", sym_opts, key="hd_lot_sym")
            ld = (st.session_state.lots if sym_f == "All"
                  else st.session_state.lots[
                      st.session_state.lots["symbol"] == sym_f
                  ])
            el = st.data_editor(ld, num_rows="dynamic",
                                use_container_width=True, key="hd_lot_editor")
            if st.button("💾  Save lot edits", key="hd_btn_lot_save"):
                st.session_state.lots = el
                st.toast("Lots saved!", icon="✅")


# ─────────────────────────────────────────────────────────────────────────────
# TAB 4 — ACTIVITY TABLE
# ─────────────────────────────────────────────────────────────────────────────
def tab_activity():
    st.markdown("## 📁 Activity — Raw Data")
    a = st.session_state.activity

    if a.empty:
        st.info("No activity loaded yet. Upload a PDF or import a CSV in the Upload tab.", icon="ℹ️")
        if st.button("➕  Start with a blank activity table", key="ac_btn_blank"):
            st.session_state.activity = _empty_activity()
            st.rerun()
        return

    a = a.copy()
    if "date" in a.columns:
        a["date"] = pd.to_datetime(a["date"], errors="coerce")

    # Filters
    fc = st.columns([2, 2, 2, 2])
    type_f  = fc[0].multiselect("Type", ["BUY", "SELL"],
                                 default=["BUY", "SELL"], key="ac_type")
    sym_opts = ["All"] + sorted(a["symbol"].dropna().unique().tolist())
    sym_f   = fc[1].selectbox("Symbol", sym_opts, key="ac_sym")
    show_an = fc[3].checkbox("Show anomalies", value=True, key="ac_show_anom")

    if "date" in a.columns and a["date"].notna().any():
        mn, mx = a["date"].min().date(), a["date"].max().date()
        dr = fc[2].date_input("Date range", value=(mn, mx),
                              min_value=mn, max_value=mx, key="ac_daterange")
    else:
        dr = None

    af = a.copy()
    if type_f:
        af = af[af["type"].isin(type_f)]
    if sym_f != "All":
        af = af[af["symbol"] == sym_f]
    if dr and len(dr) == 2 and "date" in af.columns:
        af = af[
            (af["date"].dt.date >= dr[0]) &
            (af["date"].dt.date <= dr[1])
        ]
    if not show_an and "price" in af.columns:
        af = af[~((af["type"] == "SELL") & (af["price"].fillna(99) < 5))]

    # Summary metrics
    sm = st.columns(5)
    sm[0].metric("Trades", len(af))
    sm[1].metric("Buys",   int((af["type"] == "BUY").sum()))
    sm[2].metric("Sells",  int((af["type"] == "SELL").sum()))
    if "gain_amount" in af.columns:
        price_ok = (af["price"].fillna(99) > 5) if "price" in af.columns \
                   else pd.Series(True, index=af.index)
        cs   = af[(af["type"] == "SELL") & price_ok]
        rpl  = float(cs["gain_amount"].sum(skipna=True))
        wins = int((cs["gain_amount"] > 0).sum()) if not cs.empty else 0
        sm[3].metric("Realised P&L", f"₹{rpl:,.0f}")
        sm[4].metric("Win rate",
                     f"{wins}/{len(cs)} = {wins/max(len(cs),1)*100:.0f}%")

    st.caption(
        f"Showing **{len(af)}** of **{len(a)}** trades · Edit inline · Add / delete rows"
    )

    col_cfg = {
        "date":        st.column_config.DateColumn("Date"),
        "symbol":      st.column_config.TextColumn("Symbol",   width="small"),
        "type":        st.column_config.SelectboxColumn(
                           "Type", options=["BUY", "SELL"], width="small"),
        "qty":         st.column_config.NumberColumn("Qty",     format="%d"),
        "price":       st.column_config.NumberColumn("Price ₹", format="%.2f"),
        "amount":      st.column_config.NumberColumn("Amount ₹", format="%.0f"),
        "gain_pct":    st.column_config.NumberColumn("Gain %",  format="%.2f"),
        "gain_amount": st.column_config.NumberColumn("Gain ₹",  format="%.2f"),
        "days_held":   st.column_config.NumberColumn("Days",    format="%d"),
        "note":        st.column_config.TextColumn("Notes",    width="large"),
    }

    edited = st.data_editor(
        af,
        num_rows="dynamic",
        use_container_width=True,
        column_config={k: v for k, v in col_cfg.items() if k in af.columns},
        key="ac_editor",
    )

    # Action buttons
    bc = st.columns([2, 2, 6])
    if bc[0].button("💾  Save edits", type="primary", key="ac_btn_save"):
        st.session_state.activity = edited
        st.toast("Activity saved!", icon="✅")

    csv_buf = BytesIO()
    edited.to_csv(csv_buf, index=False)
    bc[1].download_button(
        "📥  Download CSV",
        csv_buf.getvalue(),
        "activity.csv",
        "text/csv",
        key="ac_btn_csv",
    )

    # Anomalies callout
    if "price" in a.columns and "qty" in a.columns:
        anom = a[
            (a["type"] == "SELL") &
            (a["price"].fillna(99) < 5) &
            (a["qty"].fillna(0) > 10)
        ]
        if not anom.empty:
            with st.expander(
                f"⚠️  {len(anom)} suspected data anomalies — click to inspect",
                expanded=True,
            ):
                st.warning(
                    "SELL records with price < ₹5 — almost certainly Google Finance "
                    "data entry errors (face value ₹1 recorded instead of market price). "
                    "Verify with your broker before treating these as real losses.",
                    icon="⚠️",
                )
                st.dataframe(anom, use_container_width=True)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
def main():
    name = st.session_state.meta.get("name", "My Portfolio")
    st.markdown("# 📈 Portfolio Analyser")
    st.caption(
        f"Upload Google Finance PDFs → auto-parse → inspect & edit inline → analytics  "
        f"| **{name}**"
    )

    t1, t2, t3, t4 = st.tabs([
        "📤  Upload & Parse",
        "📊  Analytics",
        "📋  Holdings",
        "📁  Activity",
    ])
    with t1: tab_upload()
    with t2: tab_analytics()
    with t3: tab_holdings()
    with t4: tab_activity()


if __name__ == "__main__":
    main()
