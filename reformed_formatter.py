import pandas as pd
import os
import pyperclip
import re
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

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
    #"Primary Office"
]

stop_map = {
    "Primary PitchBook Industry": "Other PitchBook Industries",
    "Other PitchBook Industries": "Verticals",
    "Verticals": "Keywords",
    #"Primary Office": "Financials"
}

amount_cols = [
    "Amount",
    "Raised to Date",
    "Pre-Val",
    "Post-Val"
]

directory = "Pitchbook_Output"
#Change the path on your own machine
output_dir = rf"C:\Users\adiva\OneDrive\Desktop\Vanderbilt\{directory}"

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
        legal_name = text.split("\n")[0].strip()  # fallback: first line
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
    match = re.search(rf"\n{label_pattern(target)}\s+(.+?)\s*(?={label_pattern(stop_label)})", text, re.DOTALL)
    if match is None:
        return None
    value = clean_whitespace(match.group(1))
    return value if value else None

#try to fix in the future, the entire stop label idea is hard coded, so some edge cases may fail to capture
# details/the entire deal history table
def parse_table(text):
    if text is None:
        raise ValueError("There is nothing in the clipboard")

    # Try known possible section headings that could follow Deal History.
    # Add to this list if you spot other headings in future companies' pages.
    possible_terminators = [
        "Cap Table History",
        "Investors",
        "Advisors",
        "Similar Companies",
    ]

    deal_text = None
    for terminate_sequence in possible_terminators:
        deal_text = re.search(rf"Deal History\s*(.+?){re.escape(terminate_sequence)}", text, re.DOTALL)
        if deal_text is not None:
            break

    if deal_text is None:
        # None of the known terminators were found — fall back to capturing
        # everything after "Deal History" to the end of the text.
        deal_text = re.search(r"Deal History\s*(.+)", text, re.DOTALL)
        if deal_text is None:
            raise ValueError("Could not find a 'Deal History' section in the clipboard text at all.")

    rows = re.split(r"\r?\n(?=\d+\t)", deal_text.group(1))
    df = pd.DataFrame.from_dict(cleaned_rows(rows), orient="index")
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

def main():
    website_text = pyperclip.paste()
    general_info = parse_general(website_text, FIELDS_MAP)
    deals_df = parse_table(website_text)
    PBID = find_id(website_text)
    excel_functions(general_info, deals_df, PBID)
    print(PBID)






if __name__ == "__main__":
    main()
else:
    raise Exception