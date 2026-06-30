import pandas as pd

file_path = r'pitchbook_ids_and_firm_names_ADDITIONAL_SET.xlsx'

df = pd.read_excel(file_path)

mask = df["pitchbook_id"].isna()
filtered_df = df[mask]
print(filtered_df.head())
#filtered_df.to_excel("missing_companies.xlsx")