
import streamlit as st
import pandas as pd
import numpy as np
import io, os, re
from collections import Counter
from difflib import get_close_matches
import joblib


try:
    from rapidfuzz import process as rf_process, fuzz as rf_fuzz
    HAVE_RAPIDFUZZ = True
except Exception:
    HAVE_RAPIDFUZZ = False

st.set_page_config(layout="wide", page_title="CMA Parser — Patched")
st.title("📦 CMA Agentic Rate Sheet Parser — Patched (Robust)")


def flatten_and_unique_columns(df):
    """Flatten MultiIndex-like tuple column names and produce unique string column names."""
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
        key = n if n else "COL"
        if key in seen:
            seen[key] += 1
            unique_cols.append(f"{key}__{seen[key]}")
        else:
            seen[key] = 0
            unique_cols.append(key)
    df.columns = unique_cols
    return df

def detect_header_row(df_preview, candidates=("Quotation Reference","POL","POD","Place of Receipt")):
    for i in range(min(20, len(df_preview))):
        row_text = " ".join(df_preview.iloc[i].astype(str).fillna("").values).lower()
        for cand in candidates:
            if cand.lower() in row_text:
                return i
    return None

def extract_numbers(text):
    text = str(text).replace(",", " ")
    nums = re.findall(r"[-+]?\d*\.\d+|\d+", text)
    return [float(n) for n in nums] if nums else []

def normalize_rate(val):
    if pd.isna(val): return None
    if isinstance(val, (int,float,np.number)):
        try: return float(val)
        except: return None
    s = str(val).strip()
    if s == "": return None
    s2 = re.sub(r"[A-Za-z\$€£,()]", " ", s)
    nums = extract_numbers(s2)
    return nums[0] if nums else None

def normalize_port_text(s):
    if not s or pd.isna(s): return ""
    t = str(s).upper().strip()
    
    t = t.split(",")[0].strip()
    t = re.sub(r"[^\w\s]", " ", t)
    t = re.sub(r"\b(PORT|HARBOR|HARBOUR|TERMINAL|SEA|CITY)\b", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t

def build_port_matcher(port_lookup_dict):
    names = list(port_lookup_dict.keys())
    def match(name, cutoff=85):
        if not name or str(name).strip() == "": return ""
        key = normalize_port_text(name)
        if key in port_lookup_dict:
            return port_lookup_dict[key]
        if HAVE_RAPIDFUZZ and names:
            res = rf_process.extractOne(key, names, scorer=rf_fuzz.QRatio)
            if res and res[1] >= cutoff:
                return port_lookup_dict.get(res[0], "")
            return ""
        else:
            matches = get_close_matches(key, names, n=1, cutoff=cutoff/100)
            return port_lookup_dict.get(matches[0], "") if matches else ""
    return match

def to_excel_bytes(sheets: dict):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
        writer.save()
    return out.getvalue()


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
            st.sidebar.error(f"Failed loading model: {e}")
            model = None
    else:
        st.sidebar.warning(f"Model not found at {model_path}")


port_lookup = {}
if port_file is not None:
    try:
        if port_file.name.lower().endswith(".csv"):
            p_df = pd.read_csv(port_file)
        else:
            p_df = pd.read_excel(port_file)
       
        cols = list(p_df.columns)
        name_col = next((c for c in cols if "name" in c.lower() or "port" in c.lower()), cols[0])
        code_col = next((c for c in cols if "code" in c.lower() or "locode" in c.lower()), (cols[1] if len(cols)>1 else cols[0]))
        
        for _, r in p_df.iterrows():
            pn = normalize_port_text(r[name_col])
            if pn:
                port_lookup[pn] = str(r[code_col]).strip().upper()
        st.sidebar.success("Port dump loaded")
    except Exception as e:
        st.sidebar.error(f"Port dump error: {e}")
        port_lookup = {}

port_match = build_port_matcher(port_lookup) if port_lookup else (lambda x: "")


uploaded = st.file_uploader("Upload CMA Rate Sheet (Excel). Header often in 2nd/3rd row", type=["xlsx","xls"])
if not uploaded:
    st.info("Upload a CMA rate sheet; optionally upload a port dump and toggle ML model in the sidebar.")
    st.stop()


xls = pd.ExcelFile(uploaded)

sheet_candidates = [s for s in xls.sheet_names if 'standard' in s.lower() or 'rate' in s.lower()]
sheet_name = sheet_candidates[0] if sheet_candidates else xls.sheet_names[0]
preview = xls.parse(sheet_name, header=None, nrows=30)
header_row = detect_header_row(preview) or 2

try:
    df_raw = pd.read_excel(uploaded, sheet_name=sheet_name, header=header_row)
except Exception as e:
    st.error(f"Failed to read Excel sheet: {e}")
    st.stop()


df_raw = flatten_and_unique_columns(df_raw)
df_raw = df_raw.dropna(axis=1, how='all')
df_raw = df_raw.applymap(lambda v: v.strip() if isinstance(v, str) else v)

st.markdown(f"**Detected sheet:** `{sheet_name}` — header row index: {header_row}")
st.dataframe(df_raw.head(8), use_container_width=True)


rename_candidates = {
    'quotation reference':'Carrier', 'pol':'POL','pod':'POD',
    'place of receipt':'POL','place of delivery':'POD',
    '20st':'20GP','20 gp':'20GP','20ft':'20GP','20 ft':'20GP',
    '40st':'40GP','40 gp':'40GP','40ft':'40GP','40 ft':'40GP',
    '40hc':'40HC','45hc':'45HC',
    'charge section':'Charge Name','charge description':'Charge Name','charge description':'Charge Name',
    'currency':'Currency','curr.':'Currency',
    'valid from':'Valid From','valid to':'Valid To'
}
cols_map = {}
for c in df_raw.columns:
    key = c.lower().strip()
    cols_map[c] = rename_candidates.get(key, c)
df = df_raw.rename(columns=cols_map).copy()


if 'Charge Name' not in df.columns:
    text_cols = [c for c in df.columns if df[c].dtype == object]
    if not text_cols:
        text_cols = df.columns.tolist()
    sampleN = min(300, len(df))
    avg_len = {}
    for c in text_cols:
        sample = df[c].astype(str).head(sampleN)
        avg_len[c] = sample.str.len().replace({0: pd.NA}).dropna().mean() if not sample.empty else 0
    desc_col = max(avg_len, key=lambda k: avg_len.get(k) if avg_len.get(k) is not None else -1)
    df = df.rename(columns={desc_col: 'Charge Name'})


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


id_vars = [c for c in df.columns if c not in size_cols]
if size_cols:
    try:
        df_long = df.melt(id_vars=id_vars, value_vars=size_cols, var_name='Size', value_name='Rate')
    except Exception as e:
        st.error(f"Error during melt. id_vars sample: {id_vars[:10]} size_cols: {size_cols} Error: {e}")
        st.stop()
else:
    df_long = df.copy()
    df_long['Size'] = pd.NA
    df_long['Rate'] = pd.NA


df_long['RateNum'] = df_long['Rate'].apply(normalize_rate)

def inline_extract(row):
    if pd.notna(row['RateNum']): return row['RateNum']
    # join textual id var fields for number patterns
    txt = " ".join(str(row.get(c,"")) for c in id_vars if c in row.index)
    nums = extract_numbers(txt)
    if not nums: return None
    if len(nums) >= 3 and row.get('Size') in ('20GP','40GP','40HC','45HC'):
        order = {'20GP':0,'40GP':1,'40HC':2,'45HC':2}
        idx = order.get(row.get('Size'),0)
        try: return nums[idx]
        except: return nums[0]
    return nums[0]

df_long['RateNum'] = df_long.apply(lambda r: r['RateNum'] if pd.notna(r['RateNum']) else inline_extract(r), axis=1)


if model is not None:
    missing_mask = df_long['RateNum'].isna()
    if missing_mask.any():
        try:
            feats = ['Carrier','POL','POD','Charge Name','Currency','Size']
            X_missing = df_long.loc[missing_mask, feats].astype(str)
            preds = model.predict(X_missing)
            df_long.loc[missing_mask, 'RateNum'] = preds
            st.info(f"ML model filled {missing_mask.sum()} missing rates.")
        except Exception as e:
            st.warning(f"Model prediction failed: {e}")

# mark numeric present
df_long['HasNumericRate'] = df_long['RateNum'].notna()

# Normalize text columns (avoid None strings)
for c in ['Carrier','POL','POD','Charge Name','Currency','Valid From','Valid To','Size']:
    if c not in df_long.columns:
        df_long[c] = ""
    df_long[c] = df_long[c].astype(str).str.strip().replace('None','')


if port_lookup:
    matcher = build_port_matcher(port_lookup)
    df_long['OriginCode'] = df_long['POL'].apply(lambda x: matcher(x))
    df_long['DestinationCode'] = df_long['POD'].apply(lambda x: matcher(x))
else:
    df_long['OriginCode'] = ""
    df_long['DestinationCode'] = ""


unmatched_orig = df_long[df_long['OriginCode']==""]['POL'].dropna().unique().tolist()[:20]
unmatched_dest = df_long[df_long['DestinationCode']==""]['POD'].dropna().unique().tolist()[:20]
st.sidebar.subheader("Port match summary")
st.sidebar.write(f"Rows processed: {len(df_long)}")
st.sidebar.write(f"Origin unmatched examples ({len(unmatched_orig)}): {unmatched_orig[:10]}")
st.sidebar.write(f"Destination unmatched examples ({len(unmatched_dest)}): {unmatched_dest[:10]}")


group_cols = ['Carrier','POL','POD','Charge Name','Currency','Valid From','Valid To']
df_long['charge_seq'] = df_long.groupby(group_cols).cumcount()


detailed_cols = ['Carrier','POL','OriginCode','POD','DestinationCode','Charge Name','Currency','Valid From','Valid To','Size','RateNum','HasNumericRate']
detailed_df = df_long[detailed_cols].copy().rename(columns={'POL':'Origin','POD':'Destination','RateNum':'Rate'})


pivot_index = group_cols + ['charge_seq']
if 'Size' in df_long.columns:
    pivot_df = df_long.pivot_table(index=pivot_index, columns='Size', values='RateNum', aggfunc='first').reset_index()
    
    for c in ['20GP','40GP','40HC','45HC']:
        if c not in pivot_df.columns:
            pivot_df[c] = np.nan
    helper = df_long[group_cols + ['charge_seq','OriginCode','DestinationCode']].drop_duplicates()
    pivot_df = pivot_df.merge(helper, on=group_cols+['charge_seq'], how='left')
    pivot_df = pivot_df[['Carrier','POL','OriginCode','POD','DestinationCode','Charge Name','Currency','Valid From','Valid To','20GP','40GP','40HC','45HC']]
    pivot_df = pivot_df.rename(columns={'POL':'Origin','POD':'Destination','OriginCode':'OriginCode','DestinationCode':'DestinationCode'})
else:
    pivot_df = detailed_df.copy()


st.success("Parsing complete — duplicates preserved; port matching attempted per-row.")
st.subheader("Detailed (all rows: charge × size)")
st.dataframe(detailed_df.head(200), use_container_width=True)

st.subheader("Pivoted IM (duplicates preserved as separate rows)")
st.dataframe(pivot_df.head(200), use_container_width=True)


if st.button("🔽 Generate & Download Excel (Detailed + Pivot)"):
    sheets = {"Detailed": detailed_df, "Pivoted_IM": pivot_df}
    excel_bytes = to_excel_bytes(sheets)
    st.download_button("📥 Download Combined IM Excel", data=excel_bytes, file_name="IM_Output_Patched.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


b_det = to_excel_bytes({"Detailed": detailed_df})
b_piv = to_excel_bytes({"Pivoted_IM": pivot_df})
st.download_button("📥 Download Detailed only", data=b_det, file_name="IM_Detailed_Patched.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.download_button("📥 Download Pivoted IM only", data=b_piv, file_name="IM_Pivoted_Patched.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

st.info("""
Notes:
• All rows are preserved; duplicates are kept and shown separately (charge_seq).
• Port matching runs per-row; upload a port dump (name + code) for best results. Use rapidfuzz for better fuzzy matching.
• Rows without numeric rates are kept and marked (HasNumericRate=False). You can enable the ML model in the sidebar to attempt auto-fill.
""")
