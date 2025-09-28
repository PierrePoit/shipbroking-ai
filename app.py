import io, os, re, hashlib
import pandas as pd
import streamlit as st

# ======= DEBUG BANNER (proves which file is running) =======
APP_VERSION = "APP v2025-09-28-01"
CODE_PATH = os.path.abspath(__file__)
try:
    with open(CODE_PATH, "rb") as f:
        CODE_SHA1 = hashlib.sha1(f.read()).hexdigest()[:12]
except Exception:
    CODE_SHA1 = "unknown"

st.success(f"{APP_VERSION} | Running: {CODE_PATH} | sha1:{CODE_SHA1}")

EXCEL_FILE = "LNG_FleetList.xlsx"

# ---------- Helpers ----------
CONTROL_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]")
NAME_HINT = re.compile(r"(vessel|ship|name)", re.I)
CHARTERER_HINT = re.compile(r"(charter|charterer|chartered\\s+to|tc\\b|t\\/c\\b|lessee|cp\\b|c\\/p\\b|chtr|main charterer)", re.I)
CH_START_HINT = re.compile(r"\\b(start|commenc|from|delivery|dlvy|deliv|dlvry)\\b", re.I)
CH_RATE_HINT  = re.compile(r"(rate|hire|usd|(\\$|€|£)|per\\s*day|/day|\\bp\\.?d\\b|\\bp\\/d\\b|k/day|k\\s*pd|charter\\s*rate)", re.I)

def clean(s: str) -> str:
    return CONTROL_CHARS.sub("", str(s))

def normalize(s: str) -> str:
    return re.sub(r"\\s+", " ", clean(s)).strip()

def is_nonempty(val) -> bool:
    if val is None: return False
    s = str(val).strip()
    return bool(s) and s.lower() != "nan"

def score_header_row(vals):
    nonempty = [str(x).strip() for x in vals if pd.notna(x) and str(x).strip()]
    if not nonempty: return 0.0
    short = sum(1 for v in nonempty if len(v) <= 30)
    alpha = sum(1 for v in nonempty if re.search(r"[A-Za-z]", v))
    namey = sum(1 for v in nonempty if re.search(r"(vessel|ship|name|built|year|owner|charter|status|yard|m3|cbm|flag|type|design|capacity|rate|hire)", str(v), re.I))
    return (short * 1.0) + (alpha * 0.5) + (namey * 2.0)

# Use cache_resource for non-serializable ExcelFile objects
@st.cache_resource
def load_workbook_from_bytes(file_bytes: bytes):
    return pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")

@st.cache_resource
def load_workbook_from_path(path: str):
    return pd.ExcelFile(path, engine="openpyxl")

def build_df(xl: pd.ExcelFile, sheet: str, header_row: int | None):
    raw = xl.parse(sheet_name=sheet, header=None, dtype=object, engine="openpyxl")
    raw = raw.applymap(lambda x: clean(x) if pd.notna(x) else x)

    # Auto-guess header row if not provided
    if header_row is None:
        scan = min(15, len(raw))
        scores = [(r, score_header_row(list(raw.iloc[r].values))) for r in range(scan)]
        header_row, best = max(scores, key=lambda t: t[1])
        if best < 2.5:
            header_row = 0

    cols = [str(x).strip() if pd.notna(x) and str(x).strip() else f"col_{i}"
            for i, x in enumerate(raw.iloc[header_row].values)]
    df = raw.iloc[header_row+1:].copy()
    df.columns = cols
    df = df.dropna(how="all")
    df = df.apply(lambda c: c.map(lambda x: clean(x) if pd.notna(x) else x))
    return df, header_row

def guess_name_cols(df: pd.DataFrame):
    likely = [c for c in df.columns if NAME_HINT.search(str(c) or "")]
    if likely: return likely[:2]
    scored = []
    for c in df.columns:
        vals = [str(x).strip() for x in df[c] if pd.notna(x) and str(x).strip()]
        if not vals: continue
        stringy = sum(bool(re.search(r"[A-Za-z]", v)) for v in vals)/len(vals)
        scored.append((stringy, c))
    scored.sort(reverse=True)
    return [c for _, c in scored[:2]]

def summarize_row_name(df, i, name_cols):
    parts = []
    for c in name_cols:
        v = df.iloc[i].get(c, "")
        if pd.notna(v):
            s = str(v).strip()
            if s and s.lower() != "nan":
                parts.append(s)
    return " / ".join(parts) or f"Row {i}"

def build_charterer_cols(df):
    cols = [c for c in df.columns if CHARTERER_HINT.search(str(c) or "")]
    return cols[:8] if cols else []

def guess_charter_start_cols(df):
    bad = re.compile(r"(re-?delivery|redel|end|expiry|exp$)", re.I)
    cols = [c for c in df.columns if CH_START_HINT.search(str(c) or "") and not bad.search(str(c) or "")]
    return cols[:6]

def guess_charter_rate_cols(df):
    cols = [c for c in df.columns if CH_RATE_HINT.search(str(c) or "")]
    return cols[:6]

def extract_charter_fields(row: pd.Series, charterer_cols, start_cols, rate_cols):
    charterers = []
    for c in charterer_cols:
        v = str(row.get(c, "") or "").strip()
        if is_nonempty(v):
            charterers.append(f"{c}: {v}")
    start = None
    for c in start_cols:
        v = row.get(c, "")
        if is_nonempty(v):
            start = f"{c}: {v}"
            break
    rate = None
    for c in rate_cols:
        v = row.get(c, "")
        if is_nonempty(v):
            rate = f"{c}: {v}"
            break
    return charterers, start, rate

# ---------- UI ----------
st.set_page_config(page_title="Shipbroking Excel Assistant", layout="wide")
st.title("📊 Shipbroking Excel Assistant")
st.caption("If you can read the green banner above (with version and path), you're running the correct app.py.")

with st.sidebar:
    st.header("Data source")
    uploaded = st.file_uploader("Upload Excel (optional)", type=["xlsx"])
    try:
        if uploaded is not None:
            xl = load_workbook_from_bytes(uploaded.read())
        else:
            xl = load_workbook_from_path(EXCEL_FILE)
    except Exception as e:
        st.error(f"Could not open Excel. Error: {e}")
        st.stop()

    sheets = xl.sheet_names
    sheet = st.selectbox("Sheet", sheets, index=0)

    auto_df, auto_header = build_df(xl, sheet, header_row=None)
    header_row = st.number_input("Header row (0 = first row)", min_value=0, value=int(auto_header), step=1)
    df, used_header = build_df(xl, sheet, header_row)
    st.caption(f"Using header row: {used_header}")
    st.write("Preview top rows:")
    st.dataframe(df.head(8), use_container_width=True)

name_cols_default = guess_name_cols(df)
charterer_cols = build_charterer_cols(df)
ch_start_cols  = guess_charter_start_cols(df)
ch_rate_cols   = guess_charter_rate_cols(df)

with st.sidebar:
    st.header("Column selection")
    name_cols = st.multiselect("Vessel name columns", df.columns.tolist(), default=name_cols_default)
    charterer_cols = st.multiselect("Charterer columns", df.columns.tolist(), default=charterer_cols)
    ch_start_cols  = st.multiselect("Start date columns", df.columns.tolist(), default=ch_start_cols)
    ch_rate_cols   = st.multiselect("Rate columns", df.columns.tolist(), default=ch_rate_cols)

st.markdown("---")

col1, col2 = st.columns(2)

with col1:
    st.subheader("🔎 Vessel lookup")
    q_vessel = st.text_input("Vessel name (partial or full)")
    if st.button("Show vessel row"):
        if not name_cols:
            st.warning("Select at least one vessel name column in the sidebar.")
        else:
            q = normalize(q_vessel).lower()
            candidates = []
            for i in range(len(df)):
                name = " ".join(str(df.iloc[i].get(c, "") or "") for c in name_cols)
                name_n = normalize(name).lower()
                if q and (q == name_n or q in name_n or name_n.startswith(q)):
                    candidates.append(i)
            if not candidates:
                st.info("No close vessel match found.")
            elif len(candidates) > 1:
                st.write("Multiple matches:")
                st.dataframe(pd.DataFrame({
                    "Row": candidates,
                    "Name": [summarize_row_name(df, i, name_cols) for i in candidates]
                }), use_container_width=True)
                st.info("Narrow your search string.")
            else:
                i = candidates[0]
                st.success(summarize_row_name(df, i, name_cols) + f" (Row {i})")
                st.dataframe(df.iloc[[i]], use_container_width=True)

    st.subheader("📄 Charter info by vessel")
    q_charter_v = st.text_input("Vessel for charter info")
    if st.button("Get charter info"):
        if not name_cols:
            st.warning("Select name columns first.")
        else:
            q = normalize(q_charter_v).lower()
            hits = []
            for i in range(len(df)):
                n = " ".join(str(df.iloc[i].get(c, "") or "") for c in name_cols)
                n_norm = normalize(n).lower()
                if q and (q == n_norm or q in n_norm or n_norm.startswith(q)):
                    hits.append(i)
            if not hits:
                st.info("No close vessel match found.")
            elif len(hits) > 1:
                st.write("Multiple matches:")
                st.dataframe(pd.DataFrame({
                    "Row": hits,
                    "Name": [summarize_row_name(df, i, name_cols) for i in hits]
                }), use_container_width=True)
                st.info("Narrow your search string.")
            else:
                i = hits[0]
                row = df.iloc[i]
                chs, start, rate = extract_charter_fields(row, charterer_cols, ch_start_cols, ch_rate_cols)
                st.write(f"**Vessel:** { summarize_row_name(df, i, name_cols) } (Row {i})")
                st.write("**Charterer(s):** " + (" | ".join(chs) if chs else "(none)"))
                st.write("**Start:** " + (start or "(none)"))
                st.write("**Rate:** " + (rate or "(none)"))

with col2:
    st.subheader("🏷️ List vessels by charterer")
    q_charterer = st.text_input("Charterer name (e.g., 'Shell')")
    if st.button("List vessels (by charterer)"):
        if not charterer_cols:
            st.warning("No charterer-like columns detected/selected.")
        else:
            q = normalize(q_charterer).lower()
            rows_out = []
            for i in range(len(df)):
                row = df.iloc[i]
                if any(q in normalize(str(row.get(c, "") or "")).lower() for c in charterer_cols):
                    chs, start, rate = extract_charter_fields(row, charterer_cols, ch_start_cols, ch_rate_cols)
                    rows_out.append({
                        "Row": i,
                        "Name": summarize_row_name(df, i, name_cols),
                        "Charterer": " | ".join(chs) if chs else "",
                        "Start": start or "",
                        "Rate": rate or "",
                    })
            if rows_out:
                out = pd.DataFrame(rows_out)
                st.dataframe(out, use_container_width=True)
                st.success(f"{len(rows_out)} vessel(s) found.")
                st.download_button(
                    "⬇️ Download CSV",
                    out.to_csv(index=False),
                    file_name=f"vessels_by_charterer_{q_charterer or 'all'}.csv",
                    mime="text/csv"
                )
            else:
                st.info("No matches for that charterer.")

    st.subheader("🔢 Count vessels by charterer")
    q_charterer_cnt = st.text_input("Charterer to count", key="charterer_cnt")
    if st.button("Count"):
        if not charterer_cols:
            st.warning("No charterer-like columns detected/selected.")
        else:
            q = normalize(q_charterer_cnt).lower()
            cnt = 0
            for i in range(len(df)):
                row = df.iloc[i]
                if any(q in normalize(str(row.get(c, "") or "")).lower() for c in charterer_cols):
                    cnt += 1
            st.metric(label="Vessels chartered", value=cnt)

st.markdown("---")
st.caption("Tip: Keep this app running on your Mac and browse to http://<your-mac-ip>:8501 from your phone (same Wi-Fi).")
