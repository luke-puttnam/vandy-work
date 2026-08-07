import pandas as pd
import os
import pyperclip
import re
import shutil
import pprint
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from rapidfuzz import fuzz

DEAL_WIDTHS = [5, 30, 14, 12, 14, 12, 12, 12, 20, 10, 80]

FIELDS_MAP = {
    "Website": "Website",
    "LinkedIn": "LinkedIn",
    "Year Founded": "Year Founded",
    "Description": "Description",
    "Primary Industries": "Primary PitchBook Industry",
    "Other Industries": "Other PitchBook Industries",
    "Verticals": "Verticals",
    "Primary Office Address": "Primary Office"
}

DEAL_HEADERS = [
    "#",
    "Deal Type",
    "Date",
    "Amount",
    "Raised to Date",
    "Pre-Val",
    "Post-Val",
    "Status",
    "Stage",
    "Investors",
    "Deal Synopsis",
]

checks = [
    "Primary Industries",
    "Other Industries",
    "Verticals",
]

stop_map = {
    "Primary PitchBook Industry": ["Other PitchBook Industries", "Verticals", "Keywords"],
    "Other PitchBook Industries": ["Verticals", "Keywords"],
    "Verticals": ["Keywords", "GECS"]
}

amount_cols = [
    "Amount",
    "Raised to Date",
    "Pre-Val",
    "Post-Val"
]

NAME_COL = "company_name"
ID_COL = "pitchbook_id"
CANDIDATE_NAME_COLS = ["company_name", "doing_business_as"]

directory = "New_Pitchbook"
comparison_files = "New_Pitchbook_Files"
#Change the path on your own machine
output_dir = rf"C:\Users\adiva\OneDrive\Desktop\Vanderbilt\{directory}\{comparison_files}"
dropbox_file = rf"C:\Users\adiva\OneDrive\Desktop\Vanderbilt\{directory}\additional_ids_to_collect_for.xlsx"

def clean_amount(value):
    if not isinstance(value, str):
        return value
    return re.sub(r"(\$[\d,.]+[MBK])E\b", r"\1", value.strip())

def clean_whitespace(text):
    return re.sub(r'\n+', ', ', text.strip())

def normalize(raw):
    return raw.replace("\r\n", "\n").replace("\r", "\n")

def find_id(text):
    if text is None:
        raise ValueError("There is nothing in the clipboard")
    match = re.search(r"pbID:\s*([\d-]+)", text)
    if match is None:
        raise ValueError("No PitchBook ID in clipboard")
    pb_id = match.group(1) if match else None
    return pb_id

def grab(text, label):
    if text is None:
        raise ValueError("There is nothing in the clipboard")
    m = re.search(rf"(?m)^{re.escape(label)}[\t]*\n?[\t]*(.+)", text)
    return m.group(1).strip() if m else None

def grab_block(text, label, stop_labels):
    email_pattern = re.compile(r'^\S+@\S+\.\S+$')
    if text is None:
        raise ValueError("There is nothing in the clipboard")
    lines = normalize(text).split("\n")
    out, capturing = [], False
    for ln in lines:
        s = ln.strip()
        if not capturing:
            if s == label:
                capturing = True
            continue
        if (
            s == ""
            or any(s.startswith(st) for st in stop_labels)
            or email_pattern.match(s)
            or s.startswith("Phone")
        ):
            break
        out.append(s)
    return ", ".join(out) if out else None

## Struggles on parsing Industries, Verticals, & Keywords
## Will need to implement new method to tackle this issue
## implement stop-start parsing that is used for Alternate Offices
def parse_general(raw, label_map):
    if raw is None:
        raise ValueError("There is nothing in the clipboard")
    text = normalize(raw)
    legal_name = grab(text, "Legal Name")
    if not legal_name:
        legal_name = text.split("\n")[0].strip()
    data = {"Company Name": legal_name}
    for field, label in label_map.items():
        if field == "Primary Office Address":
            data[field] = grab_block(text, label, ["Alternate Offices", "Finances"])
        elif label in stop_map:
            data[field] = parse_industries(text, label, stop_map[label])
        else:
            data[field] = grab(text, label)
    return data

def label_pattern(label):
    return r"\s+".join(re.escape(word) for word in label.split())

def parse_industries(text, target, stop_label):
    if text is None:
        raise ValueError("There is nothing in the clipboard")
    match = None
    for label in stop_label:
        match = re.search(rf"\n{label_pattern(target)}\s+(.+?)\s*(?={label_pattern(label)})", text, re.DOTALL)
        if match is not None:
            break

    if match is None:
        return None
    value = clean_whitespace(match.group(1))
    return value if value else None

#try to fix in the future, the entire stop label idea is hard coded, so some edge cases may fail to capture
# details/the entire deal history table
def parse_table(text):
    if text is None:
        raise ValueError("There is nothing in the clipboard")
    terminate_sequence = ["View Detailed Deal Information", "Cap Table History"]
    deal_text = None
    for terminator in terminate_sequence:
        deal_text = re.search(rf"Deal History\s*(.+?){re.escape(terminator)}", text, re.DOTALL)
        if deal_text is not None:
            break
    if deal_text is None:
        return pd.DataFrame(columns=DEAL_HEADERS)
    rows = re.split(r"\r?\n(?=\d+\t)", deal_text.group(1))
    cleaned = cleaned_rows(rows)
    if not cleaned:
        return pd.DataFrame(columns=DEAL_HEADERS)
    df = pd.DataFrame.from_dict(cleaned, orient="index")
    df.columns = DEAL_HEADERS
    for col in amount_cols:
        df[col] = df[col].apply(clean_amount)
    df.reset_index(drop=True, inplace=True)
    return df


def cleaned_rows(arr):
    deal_dict = {}
    for row in arr:
        row = re.sub(r"[\r\n]+", " ", row)
        fields = [f.strip() for f in row.split("\t")]
        if len(fields) == len(DEAL_HEADERS):
            deal_dict[fields[0]] = fields
    return deal_dict

def excel_functions(general_dict, df, pb_id):
    wb = Workbook()
    general_sheet = wb.active
    general_sheet.title = "General Information"
    general_sheet.append(["Field", "Value"])
    general_sheet.append(["PitchBook ID", pb_id])
    general_sheet.column_dimensions['A'].width = 25
    general_sheet.column_dimensions['B'].width = 100
    highlight_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    general_cells_highlight = ["A1", "B1"]
    for cell in general_cells_highlight:
        general_sheet[cell].fill = highlight_fill
    for key, value in general_dict.items():
        general_sheet.append([key, value])

    deal_sheet = wb.create_sheet(title="Deal History")
    for row in dataframe_to_rows(df, index=False, header=True):
        deal_sheet.append(row)

    deal_highlight_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    for i, cell in enumerate(deal_sheet[1], start=1):     # row 1 = header
        cell.fill = deal_highlight_fill
        col_letter = get_column_letter(i)
        deal_sheet.column_dimensions[col_letter].width = DEAL_WIDTHS[i - 1]

    directory_save(wb, pb_id)

def directory_save(wb_object, pb_id):
    os.makedirs(output_dir, exist_ok=True)
    wb_object.save(os.path.join(output_dir, f"{pb_id}.xlsx"))

def load_master(master_path):
    return pd.read_excel(master_path)

def normalize_name(name):
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return ""

    name = name.lower().strip()
    for suffix in [", inc.", " inc.", " inc", ", llc", " llc", ", ltd", " ltd", ", corp.", " corp"]:
        if name.endswith(suffix):
            name = name[: -len(suffix)]
    return re.sub(r"[^\w\s]", "", name).strip()

def find_best_match(master_df, parsed_name, candidate_cols=CANDIDATE_NAME_COLS):
    best_score = -1
    best_idx = None
    best_matched_name = None
    parsed_norm = normalize_name(parsed_name)
    print(parsed_norm)

    cols = [c for c in candidate_cols if c in master_df.columns]

    for idx, row in master_df.iterrows():
        for col in cols:
            candidate_norm = normalize_name(row[col])
            if not candidate_norm:
                continue
            score = fuzz.token_sort_ratio(candidate_norm, parsed_norm)
            if score > best_score:
                best_score = score
                best_idx = idx
                best_matched_name = row[col]
    return best_idx, best_score, best_matched_name

def resolve_master_row(master_df, parsed_name, pb_id, name_col=NAME_COL,
                       auto_threshold=90, review_threshold=50):
    idx, score, matched_name = find_best_match(master_df, parsed_name)

    if idx is None:
        print(f"No candidate rows found for '{parsed_name}' (PB ID {pb_id})")
        return None

    if score >= auto_threshold:
        return idx

    if score >= review_threshold:
        print(f"\nPossible match for PitchBook ID {pb_id}:")
        print(f"  Parsed name  : {parsed_name}")
        print(f"  Matched on   : {matched_name}  (row {idx})")
        print(f"  Similarity   : {score:.1f}%")
        response = input("Accept this match? (y/n): ").strip().lower()
        return idx if response == "y" else None

    print(f"No confident match for '{parsed_name}' (PB ID {pb_id}, best score {score:.1f}%) — skipping")
    return None

def update_pitchbook_id(master_df, parsed_name, pb_id, id_col=ID_COL, name_col=NAME_COL):
    if id_col not in master_df.columns:
        master_df[id_col] = pd.NA
    idx = resolve_master_row(master_df, parsed_name, pb_id, name_col)
    if idx is not None:
        master_df.at[idx, id_col] = pb_id
        print(f"Updated row {idx} ({master_df.at[idx, name_col]}) with PitchBook ID {pb_id}")
    else:
        log_flagged(pb_id, parsed_name)
        print(f'Flagged: {parsed_name} (PB ID {pb_id} - logged to flagged_companies.txt')
    return master_df

def backup_master(master_path):
    backup_path = master_path.replace(".xlsx", "_backup.xlsx")
    shutil.copy(master_path, backup_path)  # overwrites previous backup each time

def save_master(master_df, master_path):
    try:
        master_df.to_excel(master_path, index=False)
    except PermissionError:
        print(f'Could not save, make sure that master spreadsheet is closed.')

def log_flagged(pb_id, parsed_name, log_path='flagged_companies.txt'):
    with open(log_path, 'a') as f:
        f.write(f'{pb_id}\t{parsed_name}\n')

def main():
    website_text = pyperclip.paste()
    try:
        general_info = parse_general(website_text, FIELDS_MAP)
        deals_df = parse_table(website_text)
        print(deals_df.head())
        arr = [general_info.get("Primary Industries", ""), general_info.get("Other Industries", ""),
               general_info.get("Verticals", "")]
        pprint.pprint(arr)
        print(general_info.get("Company Name", ""))
        PBID = find_id(website_text)
        excel_functions(general_info, deals_df, PBID)

        master_df = load_master(dropbox_file)
        backup_master(dropbox_file)
        master_df = update_pitchbook_id(master_df, general_info["Company Name"], PBID)
        save_master(master_df, dropbox_file)

    except ValueError as e:
        print(f'Skipped this entry: {e}')


if __name__ == "__main__":
    main()
