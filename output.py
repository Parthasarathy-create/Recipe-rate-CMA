
import streamlit as st
import pandas as pd
import numpy as np
import io
import os
import re
from difflib import get_close_matches

st.set_page_config(layout="wide", page_title="CMA Agentic Rate Parser")

st.title("📦 CMA Agentic Rate Sheet Parser — Detailed + Pivoted IM Output")


def detect_header_row(df, candidates=("Quotation Reference","POL","POD","Place of Receipt")):
    for i in range(min(10, len(df))):
        row = df.iloc[i].astype(str).str.lower()
        for cand in candidates:
            if cand.lower() in " ".join(row.values):
                return i
    return None


def extract_numbers_from_text(text):
    if not isinstance(text, str):
        return []
    text = text.replace(",", "")  
    
    nums = re.findall(r"[-+]?\d*\.\d+|\d+", text)
    return [float(n) for n in nums]


def normalize_rate(value):
    if pd.isna(value):
        return None
    if isinstance(value, (int, float, np.number)):
        return float(value)
    s = str(value).strip()
    if s == "":
        return None
    
    s2 = re.sub(r"[A-Za-z$€£]", " ", s)
    nums = extract_numbers_from_text(s2)
    if nums:
        return nums[0]
    return None


@st.cache_data
def load_port_dump(path):
    if not os.path.exists(path):
        return None
    try:
        if path.lower().endswith(".csv"):
            return pd.read_csv(path)
        else:
            return pd.read_excel(path)
    except Exception:
        return None

st.sidebar.header("Options / Files")
port_dump_file = st.sidebar.file_uploader("Optional: Upload port code dump (CSV or XLSX)", type=["csv","xlsx"])
use_port_matching = False
port_df = None
if port_dump_file:
    
    try:
        if port_dump_file.name.lower().endswith(".csv"):
            port_df = pd.read_csv(port_dump_file)
        else:
            port_df = pd.read_excel(port_dump_file)
        st.sidebar.success("Port dump loaded")
 
        cols = [c.lower() for c in port_df.columns]
        name_col = None; code_col = None
        for c in port_df.columns:
            lc = c.lower()
            if any(k in lc for k in ("portname","port_name","name","port")) and not any(k in lc for k in ("code","id")):
                name_col = c
            if any(k in lc for k in ("code","portcode","port_code","unlocode","locode")):
                code_col = c
        if name_col is None:
            # fallback guess: first string column
            string_cols = [c for c in port_df.columns if port_df[c].dtype == object]
            name_col = string_cols[0] if string_cols else port_df.columns[0]
        if code_col is None:
            code_col = port_df.columns[1] if len(port_df.columns) > 1 else port_df.columns[0]
        # create lookup dict with uppercase keys
        port_df['__pname__'] = port_df[name_col].astype(str).str.upper().str.strip()
        port_df['__pcode__'] = port_df[code_col].astype(str).str.upper().str.strip()
        port_lookup = dict(zip(port_df['__pname__'], port_df['__pcode__']))
        use_port_matching = True
    except Exception as e:
        st.sidebar.error(f"Port dump read error: {e}")
        use_port_matching = False

uploaded_file = st.file_uploader("Upload CMA Rate Sheet (Excel) — header may be in 2nd/3rd row", type=["xlsx","xls"])
if not uploaded_file:
    st.info("Upload a CMA rate sheet to parse. If you want port codes mapped include a port dump on the left.")
    st.stop()

# Read file (we'll load first sheet; if multiple sheets, user can re-upload with desired sheet)
try:
    xls = pd.ExcelFile(uploaded_file)
    sheet = xls.sheet_names[0]
    raw_preview = xls.parse(sheet, header=None, nrows=12)
    header_row = detect_header_row(raw_preview)
    if header_row is None:
        header_row = 2  # fallback
    df_raw = pd.read_excel(uploaded_file, sheet_name=sheet, header=header_row)
except Exception as e:
    st.error(f"Failed reading uploaded file: {e}")
    st.stop()

df_raw = df_raw.dropna(axis=1, how='all')
df_raw.columns = [str(c).strip() for c in df_raw.columns]


st.markdown("**Detected header row**: {}".format(header_row))
st.dataframe(df_raw.head(6), use_container_width=True)


rename_map = {
    'Quotation Reference':'Carrier', 'quotation reference':'Carrier',
    'POL':'POL','Origin':'POL','Load Port':'POL',
    'POD':'POD','Destination':'POD','Discharge Port':'POD',
    '20ST':'20GP','20GP':'20GP','20 ST':'20GP','20 FT':'20GP',
    '40ST':'40GP','40GP':'40GP','40 ST':'40GP','40 FT':'40GP',
    '40HC':'40HC','45HC':'45HC',
    'Charge section':'Charge Name','Charge Section':'Charge Name','Charge description':'Charge Name',
    'Currency':'Currency','currency':'Currency',
    'Valid from':'Valid From','Valid to':'Valid To','Valid From':'Valid From','Valid To':'Valid To'
}

df = df_raw.rename(columns={c:rename_map.get(c, c) for c in df_raw.columns}).copy()


if 'Charge Name' not in df.columns:
    
    text_cols = [c for c in df.columns if df[c].dtype == object]
    if text_cols:
        avg_len = {c: df[c].astype(str).str.len().dropna().head(50).mean() for c in text_cols}
        desc_col = max(avg_len, key=avg_len.get)
        df = df.rename(columns={desc_col:'Charge Name'})


size_candidates = [c for c in df.columns if any(k in c.upper() for k in ('20','40','45')) and any(s in c.upper() for s in ('ST','GP','HC','FT'))]
if not any(s in df.columns for s in ('20GP','40GP','40HC','45HC')) and size_candidates:
    
    for c in size_candidates:
        uc = c.upper()
        if '20' in uc and '20GP' not in df.columns:
            df = df.rename(columns={c:'20GP'})
        elif '40' in uc and '40GP' not in df.columns and 'HC' not in uc:
            df = df.rename(columns={c:'40GP'})
        elif '40' in uc and 'HC' in uc and '40HC' not in df.columns:
            df = df.rename(columns={c:'40HC'})


size_cols = [c for c in ['20GP','40GP','40HC','45HC'] if c in df.columns]
if not size_cols:
    st.warning("No size columns (20GP/40GP/40HC/45HC) detected. The parser will try to extract inline rates from Charge Name.")
    size_cols = []


id_vars = [c for c in df.columns if c not in size_cols]
if size_cols:
    df_long = df.melt(id_vars=id_vars, value_vars=size_cols, var_name='Size', value_name='Rate')
else:
    
    df_long = df.copy()
    df_long['Size'] = None
    df_long['Rate'] = None


df_long['RateNum'] = df_long['Rate'].apply(normalize_rate)


def try_inline_extract(row):
    if pd.notna(row['RateNum']):
        return row['RateNum']
    txt = str(row.get('Charge Name','')) + " " + " ".join(str(row.get(c,'')) for c in id_vars if c not in ('Charge Name',))
    nums = extract_numbers_from_text(txt)
    if not nums:
        return None
    #
    if len(nums) >= 3 and row.get('Size') in ('20GP','20ST','20'):
        mapping = {'20GP':0,'40GP':1,'40HC':2,'45HC':2}
        idx = mapping.get(row.get('Size'), 0)
        try:
            return nums[idx]
        except:
            return nums[0]
    
    return nums[0]

df_long['RateNum'] = df_long.apply(lambda r: r['RateNum'] if pd.notna(r['RateNum']) else try_inline_extract(r), axis=1)


df_long = df_long[df_long['RateNum'].notna()].copy()


for c in ['Carrier','POL','POD','Currency','Valid From','Valid To']:
    if c not in df_long.columns:
        df_long[c] = ""
    df_long[c] = df_long[c].astype(str).str.strip()


if use_port_matching and port_df is not None:
    
    port_names = list(port_lookup.keys())
    def match_port(name):
        if not name or name.upper().strip() == 'NAN' or name.strip()=="":
            return ""
        name_up = name.upper().strip()
        if name_up in port_lookup:
            return port_lookup[name_up]
        
        candidates = get_close_matches(name_up, port_names, n=1, cutoff=0.80)
        if candidates:
            return port_lookup[candidates[0]]
        return ""
    df_long['OriginCode'] = df_long['POL'].apply(match_port)
    df_long['DestinationCode'] = df_long['POD'].apply(match_port)
else:
    df_long['OriginCode'] = ""
    df_long['DestinationCode'] = ""


detailed_cols = ['Carrier','POL','OriginCode','POD','DestinationCode','Charge Name','Currency','Valid From','Valid To','Size','RateNum']
detailed_df = df_long[detailed_cols].copy()
detailed_df = detailed_df.rename(columns={'RateNum':'Rate','POL':'Origin','POD':'Destination'})

st.success("✅ Prediction complete — detailed rows created.")
st.subheader("Detailed (one row per charge × size)")
st.dataframe(detailed_df.head(20), use_container_width=True)


if 'Size' in detailed_df.columns:
    pivot_index = ['Carrier','Origin','Destination','Charge Name','Currency','Valid From','Valid To','OriginCode','DestinationCode']
    pivot_df = detailed_df.pivot_table(index=pivot_index, columns='Size', values='Rate', aggfunc='first').reset_index()
    
    for c in ['20GP','40GP','40HC','45HC']:
        if c not in pivot_df.columns:
            pivot_df[c] = np.nan
    
    cols_order = ['Carrier','Origin','OriginCode','Destination','DestinationCode','Charge Name','Currency','Valid From','Valid To','20GP','40GP','40HC','45HC']
    pivot_df = pivot_df[cols_order]
else:
    
    pivot_df = detailed_df.copy()
    pivot_df = pivot_df.rename(columns={'Rate':'Amount'})

st.subheader("Pivoted IM format (one row per charge, with 20GP/40GP/40HC columns)")
st.dataframe(pivot_df.head(20), use_container_width=True)


def to_excel_bytes(df_dict):
    """df_dict: dict[name->df]. Return bytes of an xlsx workbook containing sheets."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for name, df in df_dict.items():
            # write sheet
            df.to_excel(writer, sheet_name=name[:31], index=False)
        writer.save()
    return output.getvalue()

if st.button("🔽 Generate & Download Excel with both Detailed + Pivot"):
    files = {"Detailed": detailed_df, "Pivoted_IM": pivot_df}
    excel_bytes = to_excel_bytes(files)
    st.download_button("📥 Download IM Excel", data=excel_bytes, file_name="IM_Output_Both.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

buf1 = to_excel_bytes({"Detailed": detailed_df})
buf2 = to_excel_bytes({"Pivoted_IM": pivot_df})
st.download_button("📥 Download Detailed only", data=buf1, file_name="IM_Detailed.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.download_button("📥 Download Pivoted IM only", data=buf2, file_name="IM_Pivoted.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

st.info("Notes:\n• If rates appear identical across sizes, that means the sheet provided explicit same numbers or inline parsing matched same value. More training data or more advanced heuristics can be added.\n• If port code mapping is needed, upload a port dump CSV/XLSX with port-name and port-code columns in the sidebar.\n• You can extend the rename_map for additional column name variants your liners use.")
