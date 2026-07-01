import pandas as pd

file_path = r'pitchbook_ids_and_firm_names_ADDITIONAL_SET.xlsx'

if __name__ == "__main__":
    df = pd.read_excel(file_path)
    mask = df["pitchbook_id"].isna()
    filtered_df = df[mask]
    filtered_df.reset_index(drop=True, inplace=True)
    filtered_df.to_excel("missing_companies.xlsx", index=False)
