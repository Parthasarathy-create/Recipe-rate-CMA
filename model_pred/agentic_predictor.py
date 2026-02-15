import pandas as pd
import joblib
import os

# ========== ⚙️ Settings ==========
rate_sheet_path = "C:\\Users\\Ghirinaath\\OneDrive\Desktop\\IM_AGENTiC\\data\\NEW_CMA_RATESHEET.xlsx.xlsx"   # 🔁 Replace with your actual file path
model_path = "app/models/cma_rate_predictor.joblib"   # 🔁 Should match trained model
output_path = "IM_Output_Predicted.xlsx"

# ========== 📥 Step 1: Load Raw Data ==========
try:
    df_raw = pd.read_excel(rate_sheet_path, sheet_name=0, header=2)  # Read from header row
except Exception as e:
    raise Exception(f"❌ Error reading Excel file: {e}")

# ========== 🧹 Step 2: Preprocess Column Names ==========
rename_map = {
    'Quotation Reference': 'Carrier',
    'POL': 'Origin',
    'POD': 'Destination',
    '20ST': '20GP',
    '40ST': '40GP',
    '40HC': '40HC',
    'Charge section': 'Charge Name',
    'Currency': 'Currency',
    'Valid from': 'Valid From',
    'Valid to': 'Valid To'
}

# Check which columns are available
available_cols = list(df_raw.columns)
expected_cols = list(rename_map.keys())
missing = [col for col in expected_cols if col not in available_cols]

if missing:
    raise ValueError(f"❌ Missing required columns in Excel sheet: {missing}")

# Rename columns
df_raw.rename(columns=rename_map, inplace=True)

# Drop rows where all size values are missing
df_raw = df_raw.dropna(subset=['20GP', '40GP', '40HC'], how='all')

# ========== 🔄 Step 3: Melt Size Columns into Long Format ==========
df_long = df_raw.melt(
    id_vars=['Carrier', 'Origin', 'Destination', 'Charge Name', 'Currency', 'Valid From', 'Valid To'],
    value_vars=['20GP', '40GP', '40HC'],
    var_name='Size',
    value_name='Rates'
).dropna(subset=['Rates'])

# ========== 🤖 Step 4: Load Trained Model ==========
if not os.path.exists(model_path):
    raise FileNotFoundError(f"❌ Model not found at {model_path}")

model = joblib.load(model_path)

# ========== 📈 Step 5: Predict Rates ==========
X_pred = df_long[['Carrier', 'Origin', 'Destination', 'Charge Name', 'Currency', 'Size']]
df_long['Predicted Rate'] = model.predict(X_pred)

# ========== 💾 Step 6: Save IM-style Output ==========
output_columns = [
    'Carrier', 'Origin', 'Destination', 'Charge Name',
    'Currency', 'Valid From', 'Valid To', 'Size', 'Predicted Rate'
]

df_long[output_columns].to_excel(output_path, index=False)

print(f"✅ IM-style predicted output saved to: {output_path}")
