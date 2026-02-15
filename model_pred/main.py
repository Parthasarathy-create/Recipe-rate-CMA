import streamlit as st
import pandas as pd
import joblib
import os

# Load model
@st.cache_resource
def load_model():
    return joblib.load("C:\\Users\\Ghirinaath\\OneDrive\\Desktop\\IM_AGENTiC\\app\\models\\cma_rate_predictor.joblib")

model = load_model()

st.title("📦 CMA Agentic Rate Sheet Predictor")

# File uploader
uploaded_file = st.file_uploader("📤 Upload CMA Rate Sheet (Excel)", type=["xlsx"])

if uploaded_file:
    try:
        df_raw = pd.read_excel(uploaded_file, sheet_name=0, header=2)

        # Rename required columns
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

        df_raw.rename(columns=rename_map, inplace=True)

        # Drop empty charges
        df_raw = df_raw.dropna(subset=['20GP', '40GP', '40HC'], how='all')

        # Melt to long format
        df_melted = df_raw.melt(
            id_vars=['Carrier', 'Origin', 'Destination', 'Charge Name', 'Currency', 'Valid From', 'Valid To'],
            value_vars=['20GP', '40GP', '40HC'],
            var_name='Size',
            value_name='Rates'
        ).dropna(subset=['Rates'])

        # Predict using model
        X_pred = df_melted[['Carrier', 'Origin', 'Destination', 'Charge Name', 'Currency', 'Size']]
        df_melted['Predicted Rate'] = model.predict(X_pred)

        # Pivot to wide format (20GP, 40GP, 40HC)
        df_output = df_melted.pivot_table(
            index=['Carrier', 'Origin', 'Destination', 'Charge Name', 'Currency', 'Valid From', 'Valid To'],
            columns='Size',
            values='Predicted Rate'
        ).reset_index()

        # Rename columns
        df_output.columns.name = None
        df_output = df_output.rename(columns={
            '20GP': 'Predicted 20GP',
            '40GP': 'Predicted 40GP',
            '40HC': 'Predicted 40HC'
        })

        st.success("✅ Prediction complete!")

        st.dataframe(df_output)

        # Download button
        @st.cache_data
        def convert_df(df):
            return df.to_excel(index=False, engine='openpyxl')

        output_excel = convert_df(df_output)
        st.download_button(
            label="📥 Download IM Format Prediction",
            data=output_excel,
            file_name="IM_Predicted_Output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"❌ Error: {e}")
