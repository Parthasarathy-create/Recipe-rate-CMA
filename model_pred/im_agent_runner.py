import os
import pandas as pd
from datetime import datetime
import yaml

class LinerConfigLoader:
    def __init__(self, config_path="liner_config.yaml"):
        with open(config_path, 'r') as f:
            self.config = yaml.safe_load(f)

    def get_profile(self, liner_name):
        return self.config.get(liner_name, {})

class IMAgent:
    def __init__(self, liner_name, config_loader):
        self.liner = liner_name
        self.profile = config_loader.get_profile(liner_name)
        if not self.profile:
            raise ValueError(f"Profile for {liner_name} not found in YAML config.")

    def load_rate_sheet(self, filepath):
        sheet = self.profile["sheet_name"]
        return pd.read_excel(filepath, sheet_name=sheet)

    def extract_charges(self, df):
        rows = []
        for _, row in df.iterrows():
            origin = row.get(self.profile['origin_port_col'])
            destination = row.get(self.profile['destination_port_col'])
            charge_type = row.get(self.profile['charges_col'])
            currency = row.get(self.profile.get('currency_col', ''), self.profile['static_values']['default_currency'])
            valid_from = row.get(self.profile['validity_cols']['from'])
            valid_to = row.get(self.profile['validity_cols']['to'])
            remarks = row.get(self.profile.get('remarks_col', ''), '')

            for size, col in self.profile['size_col_map'].items():
                amount = row.get(col)
                if pd.isna(amount) or amount in ["", "-", "NA"]:
                    continue
                rows.append({
                    "Carrier": self.liner,
                    "POL": origin,
                    "POD": destination,
                    "Type": charge_type,
                    "Size": size,
                    "Currency": currency,
                    "Amount": amount,
                    "Valid From": self.format_date(valid_from),
                    "Valid To": self.format_date(valid_to),
                    "Remarks": remarks
                })
        return pd.DataFrame(rows)

    def format_date(self, date):
        if pd.isnull(date):
            return ""
        if isinstance(date, str):
            try:
                date = pd.to_datetime(date)
            except:
                return date
        return date.strftime("%d-%b-%Y")

if __name__ == "__main__":
    liner_name = "CMA"
    rate_sheet_path = "MECUS0000035-1.xlsx"
    output_path = "IM_Output_CMA.xlsx"

    config_loader = LinerConfigLoader("liner_config.yaml")
    agent = IMAgent(liner_name, config_loader)
    df_raw = agent.load_rate_sheet(rate_sheet_path)
    im_df = agent.extract_charges(df_raw)
    im_df.to_excel(output_path, index=False)
    print(f"✅ IM output saved to {output_path}")
