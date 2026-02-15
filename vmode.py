# app_cma_parser.py
import streamlit as st
import pandas as pd
import numpy as np
import io, os, re
from difflib import get_close_matches
import joblib

# optional fuzzy
try:
    from rapidfuzz import process as rf_process, fuzz as rf_fuzz
    HAVE_RAPIDFUZZ = True
except Exception:
    HAVE_RAPIDFUZZ = False

st.set_page_config(layout="wide", page_title="CMA Parser — Patched")
st.title("📦 CMA Agentic Rate Sheet Parser — Patched (with Port Matching Fix)")

# -------------------------
# Helpers
# -------------------------
def flatten_and_unique_columns(df):
    """Flatten tuple column names & ensure uniqueness."""
    new_cols = []
    for col in df.columns:
        if isinstance(col, tuple):
            parts = [str(p).strip() for p in col if str(p).strip() and str(p).lower() != "nan"]
            name = " ".join(parts).strip() or "_".join([str(p) for p in col])
        else:
            name = str(col).strip()
        name = re.sub(r"\s+", " ", name)
        new_cols.append(name)

    seen, unique = {}, []
    for n in new_cols:
        key = n if n else "COL"
        if key in seen:
            seen[key] += 1
            unique.append(f"{key}__{seen[key]}")
        else:
            seen[key] = 0
            unique.append(key)
    df.columns = unique
    return df


def detect_header_row(df_preview, candidates=("Quotation Reference","POL","POD","Place of Receipt")):
    for i in range(min(20, len(df_preview))):
        row_text = " ".join(df_preview.iloc[i].astype(str).fillna("").values).lower()
        for cand in candidates:
            if cand.lower() in row_text:
                return i
    return 2


def extract_numbers(text):
    text = str(text).replace(",", " ")
    nums = re.findall(r"[-+]?\d*\.\d+|\d+", text)
    return [float(n) for n in nums] if nums else []


def normalize_rate(val):
    if pd.isna(val):
        return None
    if isinstance(val, (int, float, np.number)):
        try:
            return float(val)
        except:
            return None
    s = str(val).strip()
    if s == "":
        return None
    s2 = re.sub(r"[A-Za-z\$€£,()]", " ", s)
    nums = extract_numbers(s2)
    return nums[0] if nums else None


# -------------------------
# 🔧 Improved Port Matcher
# -------------------------
def normalize_port_text(s):
    if not s or pd.isna(s):
        return ""
    t = str(s).upper().strip()

    # remove punctuation and commas
    t = re.sub(r"[^\w\s]", " ", t)

    # drop suffixes like "PORT", "HARBOUR", "CITY"
    t = re.sub(r"\b(PORT|HARBOR|HARBOUR|TERMINAL|SEA|CITY)\b", " ", t)

    # drop 2-letter country codes (IT, CO, US etc.)
    t = re.sub(r"\b[A-Z]{2}\b", " ", t)

    # collapse spaces
    t = re.sub(r"\s+", " ", t).strip()
    return t


def build_port_matcher(port_lookup_dict):
    names = list(port_lookup_dict.keys())

    def match(name, cutoff=70):
        if not name:
            return ""
        key = normalize_port_text(name)

        # 1. exact match
        if key in port_lookup_dict:
            return port_lookup_dict[key]

        # 2. substring match
        for n in names:
            if key.startswith(n) or key.endswith(n) or n in key:
                return port_lookup_dict[n]

        # 3. fuzzy match
        if HAVE_RAPIDFUZZ and names:
            res = rf_process.extractOne(key, names, scorer=rf_fuzz.WRatio)
            if res and res[1] >= cutoff:
                return port_lookup_dict.get(res[0], "")

        return ""
    return match


def to_excel_bytes(sheets: dict):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    return out.getvalue()

# -------------------------
# Sidebar Options
# -------------------------
st.sidebar.header("Options")
port_file = st.sidebar.file_uploader("Optional: Port code dump (CSV/XLSX)", type=["csv","xlsx"])
model_toggle = st.sidebar.checkbox("Use ML model for missing rates", value=False)

# ML model
model = None
if model_toggle:
    model_path = "models/cma_rate_predictor.joblib"
    if os.path.exists(model_path):
        try:
            model = joblib.load(model_path)
            st.sidebar.success("ML model loaded")
        except Exception as e:
            st.sidebar.error(f"Failed loading model: {e}")
            model = None
    else:
        st.sidebar.warning(f"Model not found at {model_path}")

# Load Port Dump
port_lookup = {}
if port_file is not None:
    try:
        if port_file.name.lower().endswith(".csv"):
            p_df = pd.read_csv(port_file)
        else:
            p_df = pd.read_excel(port_file)

        cols = list(p_df.columns)
        name_col = next((c for c in cols if "name" in c.lower() or "port" in c.lower()), cols[0])
        code_col = next((c for c in cols if "code" in c.lower() or "locode" in c.lower()), (cols[1] if len(cols) > 1 else cols[0]))

        for _, r in p_df.iterrows():
            pn = normalize_port_text(r[name_col])
            if pn:
                port_lookup[pn] = str(r[code_col]).strip().upper()
        st.sidebar.success("Port dump loaded")
    except Exception as e:
        st.sidebar.error(f"Port dump error: {e}")
        port_lookup = {}

port_match = build_port_matcher(port_lookup) if port_lookup else (lambda x: "")

# -------------------------
# File Upload
# -------------------------
uploaded = st.file_uploader("Upload CMA Rate Sheet (Excel)", type=["xlsx","xls"])
if not uploaded:
    st.info("Upload a CMA rate sheet; optionally upload a port dump.")
    st.stop()

xls = pd.ExcelFile(uploaded)
sheet_candidates = [s for s in xls.sheet_names if 'standard' in s.lower() or 'rate' in s.lower()]
sheet_name = sheet_candidates[0] if sheet_candidates else xls.sheet_names[0]
preview = xls.parse(sheet_name, header=None, nrows=30)
header_row = detect_header_row(preview) or 2

try:
    df_raw = pd.read_excel(uploaded, sheet_name=sheet_name, header=header_row)
except Exception as e:
    st.error(f"Failed to read Excel: {e}")
    st.stop()

df_raw = flatten_and_unique_columns(df_raw)
df_raw = df_raw.dropna(axis=1, how='all')
df_raw = df_raw.applymap(lambda v: v.strip() if isinstance(v, str) else v)

st.markdown(f"**Detected sheet:** `{sheet_name}` — header row index: {header_row}")
st.dataframe(df_raw.head(8), use_container_width=True)

# -------------------------
# Rename + Normalize
# -------------------------
rename_candidates = {
    'quotation reference':'Carrier', 'pol':'POL','pod':'POD',
    'place of receipt':'POL','place of delivery':'POD',
    '20st':'20GP','20 gp':'20GP','20ft':'20GP','20 ft':'20GP',
    '40st':'40GP','40 gp':'40GP','40ft':'40GP','40 ft':'40GP',
    '40hc':'40HC','45hc':'45HC',
    'charge section':'Charge Name','charge description':'Charge Name',
    'currency':'Currency','curr.':'Currency',
    'valid from':'Valid From','valid to':'Valid To'
}
cols_map = {c: rename_candidates.get(c.lower().strip(), c) for c in df_raw.columns}
df = df_raw.rename(columns=cols_map).copy()

# Detect size cols
size_map = {
    '20GP': r"\b20\D*?(gp|st|ft)?\b",
    '40GP': r"\b40\D*?(gp|st|ft)?\b(?!.*hc)",
    '40HC': r"\b40\D*?hc\b",
    '45HC': r"\b45\D*?hc\b"
}
for std, pat in size_map.items():
    found = [c for c in df.columns if re.search(pat, str(c), flags=re.I)]
    if found and std not in df.columns:
        df = df.rename(columns={found[0]: std})
size_cols = [c for c in ['20GP','40GP','40HC','45HC'] if c in df.columns]

# Melt
id_vars = [c for c in df.columns if c not in size_cols]
df_long = df.melt(id_vars=id_vars, value_vars=size_cols, var_name='Size', value_name='Rate') if size_cols else df.copy()
if not size_cols:
    df_long['Size'] = pd.NA
    df_long['Rate'] = pd.NA

df_long['RateNum'] = df_long['Rate'].apply(normalize_rate)

# Port Matching
df_long['OriginCode'] = df_long['POL'].apply(lambda x: port_match(x))
df_long['DestinationCode'] = df_long['POD'].apply(lambda x: port_match(x))

# -------------------------
# Final DataFrames
# -------------------------
detailed_df = df_long.rename(columns={'POL':'Origin','POD':'Destination','RateNum':'Rate'})
pivot_df = df_long.pivot_table(index=id_vars, columns='Size', values='RateNum', aggfunc='first').reset_index()

for c in ['20GP','40GP','40HC','45HC']:
    if c not in pivot_df.columns:
        pivot_df[c] = np.nan

st.success("Parsing complete ✅")
st.subheader("Detailed Output")
st.dataframe(detailed_df.head(50), use_container_width=True)

st.subheader("Pivoted IM Output")
st.dataframe(pivot_df.head(50), use_container_width=True)

if st.button("🔽 Download Excel"):
    sheets = {"Detailed": detailed_df, "Pivoted_IM": pivot_df}
    excel_bytes = to_excel_bytes(sheets)
    st.download_button("📥 Download IM Excel", data=excel_bytes, file_name="IM_Output.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
