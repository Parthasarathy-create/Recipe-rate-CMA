import streamlit as st
import pandas as pd
import numpy as np
import io, os, re
from difflib import get_close_matches
import joblib

# optional fuzzy matcher
try:
    from rapidfuzz import process as rf_process, fuzz as rf_fuzz
    HAVE_RAPIDFUZZ = True
except Exception:
    HAVE_RAPIDFUZZ = False

st.set_page_config(layout="wide", page_title="CMA Parser — Improved")
st.title("📦 CMA Agentic Rate Sheet Parser — Improved (Full Sheet + Port Codes)")

# ---------------- Helpers ----------------
def flatten_and_unique_columns(df):
    new_cols = []
    for col in df.columns:
        if isinstance(col, tuple):
            parts = [str(p).strip() for p in col if str(p).strip() and str(p).lower() != 'nan']
            name = " ".join(parts).strip() or "_".join([str(p) for p in col])
        else:
            name = str(col).strip()
        name = re.sub(r"\s+", " ", name)
        new_cols.append(name)
    seen = {}
    unique_cols = []
    for n in new_cols:
        if n in seen:
            seen[n] += 1
            unique_cols.append(f"{n}__{seen[n]}")
        else:
            seen[n] = 0
            unique_cols.append(n)
    df.columns = unique_cols
    return df

def detect_header_row(df_preview, candidates=("Quotation Reference","POL","POD","Place of Receipt")):
    for i in range(min(20, len(df_preview))):
        row_text = " ".join(df_preview.iloc[i].astype(str).fillna("").values).lower()
        for cand in candidates:
            if cand.lower() in row_text:
                return i
    return 2  # fallback

def extract_numbers(text):
    text = str(text).replace(",", " ")
    nums = re.findall(r"[-+]?\d*\.\d+|\d+", text)
    return [float(n) for n in nums] if nums else []

def normalize_rate(val):
    if pd.isna(val): return None
    if isinstance(val, (int,float,np.number)):
        return float(val)
    s = str(val).strip()
    if not s: return None
    s2 = re.sub(r"[A-Za-z\$€£,()]", " ", s)
    nums = extract_numbers(s2)
    return nums[0] if nums else None

def normalize_port_text(s):
    if not s or pd.isna(s): return ""
    t = str(s).upper().strip()
    # keep city + country (CARTAGENA, CO → CARTAGENA CO)
    t = t.replace(",", " ")
    t = re.sub(r"[^\w\s]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t

def build_port_matcher(port_lookup_dict):
    names = list(port_lookup_dict.keys())
    def match(name, cutoff=70):  # lowered cutoff
        if not name: return ""
        key = normalize_port_text(name)
        if key in port_lookup_dict:
            return port_lookup_dict[key]
        if HAVE_RAPIDFUZZ and names:
            res = rf_process.extractOne(key, names, scorer=rf_fuzz.WRatio)
            if res and res[1] >= cutoff:
                return port_lookup_dict.get(res[0], "")
        else:
            matches = get_close_matches(key, names, n=1, cutoff=cutoff/100)
            if matches:
                return port_lookup_dict.get(matches[0], "")
        return ""
    return match

def to_excel_bytes(sheets: dict):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    return out.getvalue()

# ---------------- Sidebar ----------------
st.sidebar.header("Options")
port_file = st.sidebar.file_uploader("Optional: Port code dump (CSV or XLSX)", type=["csv","xlsx"])
model_toggle = st.sidebar.checkbox("Use ML model to fill missing rates (optional)", value=False)

model = None
if model_toggle:
    model_path = "models/cma_rate_predictor.joblib"
    if os.path.exists(model_path):
        try:
            model = joblib.load(model_path)
            st.sidebar.success("ML model loaded")
        except Exception as e:
            st.sidebar.error(f"Model load error: {e}")

port_lookup = {}
if port_file is not None:
    try:
        if port_file.name.endswith(".csv"):
            p_df = pd.read_csv(port_file)
        else:
            p_df = pd.read_excel(port_file)
        cols = list(p_df.columns)
        name_col = next((c for c in cols if "name" in c.lower() or "port" in c.lower()), cols[0])
        code_col = next((c for c in cols if "code" in c.lower() or "locode" in c.lower()), cols[1] if len(cols)>1 else cols[0])
        for _, r in p_df.iterrows():
            pn = normalize_port_text(r[name_col])
            if pn:
                port_lookup[pn] = str(r[code_col]).strip().upper()
        st.sidebar.success(f"Port dump loaded ({len(port_lookup)} entries)")
    except Exception as e:
        st.sidebar.error(f"Port dump error: {e}")
matcher = build_port_matcher(port_lookup) if port_lookup else (lambda x: "")

# ---------------- File Upload ----------------
uploaded = st.file_uploader("Upload CMA Rate Sheet (Excel)", type=["xlsx","xls"])
if not uploaded:
    st.info("Upload a CMA rate sheet to continue.")
    st.stop()

xls = pd.ExcelFile(uploaded)
sheet_candidates = [s for s in xls.sheet_names if "rate" in s.lower() or "standard" in s.lower()]
sheets_to_process = sheet_candidates if sheet_candidates else xls.sheet_names

all_rows = []
for sheet in sheets_to_process:
    preview = xls.parse(sheet, header=None, nrows=30)
    header_row = detect_header_row(preview)
    try:
        df = pd.read_excel(uploaded, sheet_name=sheet, header=header_row)
        df = flatten_and_unique_columns(df).dropna(axis=1, how='all')
        all_rows.append(df)
    except Exception as e:
        st.warning(f"Skipping {sheet}: {e}")

if not all_rows:
    st.error("No valid sheets found.")
    st.stop()

df_raw = pd.concat(all_rows, ignore_index=True)
st.markdown(f"**Sheets processed:** {sheets_to_process}")
st.dataframe(df_raw.head(20), use_container_width=True)

# ---------------- Port Mapping ----------------
if 'POL' in df_raw.columns:
    df_raw['OriginCode'] = df_raw['POL'].apply(lambda x: matcher(x))
if 'POD' in df_raw.columns:
    df_raw['DestinationCode'] = df_raw['POD'].apply(lambda x: matcher(x))

st.subheader("Processed Output (with Port Codes)")
st.dataframe(df_raw.head(50), use_container_width=True)

st.download_button("📥 Download Excel Output", 
                   data=to_excel_bytes({"Output": df_raw}), 
                   file_name="IM_Output_Full.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
