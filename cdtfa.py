import os
import re
import pandas as pd

#File paths
file_path = r"C:\Users\ezkop\Desktop\cdtfa_python\deal report.csv"
ros_report_path = r"C:\Users\ezkop\Desktop\cdtfa_python\ROS report.xls"
output_path = r"C:\Users\ezkop\Desktop\cdtfa_python\cdtfa_updated.xlsx"

###Def
def normalize_col(s: str) -> str:
    """Lowercase, strip, remove punctuation, collapse spaces."""
    s = re.sub(r"[^\w\s]", "", str(s)).lower().strip()
    return re.sub(r"\s+", " ", s)

def contains_token(cell, token: str) -> bool:
    if pd.isna(cell):
        return False
    return token in normalize_col(str(cell))

def find_header_row(df_nohdr: pd.DataFrame) -> int | None:
    limit = min(len(df_nohdr), 200)
    for i in range(limit):
        row = df_nohdr.iloc[i]
        has_vin = any(contains_token(x, "vin") for x in row)
        has_ros = any(contains_token(x, "ros") for x in row)
        if has_vin and has_ros:
            return i
    return None

def pick_column(df: pd.DataFrame, targets: list[str]) -> str | None:
    norm_cols = {normalize_col(c): c for c in df.columns}
    norm_targets = [normalize_col(t) for t in targets]
    # exact
    for t in norm_targets:
        if t in norm_cols:
            return norm_cols[t]
    # partial
    for t in norm_targets:
        for nc, orig in norm_cols.items():
            if t in nc:
                return orig
    return None

def clean_number(x):
    if pd.isna(x):
        return 0
    return pd.to_numeric(str(x).replace("$", "").replace(",", "").strip(),
                         errors="coerce") or 0

def clean_vin(v):
    if pd.isna(v):
        return None
    v = str(v).strip().upper().replace(" ", "")
    return v or None

def to_mmddyyyy(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    dt = pd.to_datetime(s, format="%m/%d/%Y", errors="coerce")
    dt = dt.fillna(pd.to_datetime(s, format="%m/%d/%y", errors="coerce"))
    dt = dt.fillna(pd.to_datetime(s, format="%Y-%m-%d", errors="coerce"))
    dt = dt.fillna(pd.to_datetime(s, format="%Y-%m-%d %H:%M:%S", errors="coerce"))
    dt = dt.fillna(pd.to_datetime(s, format="%m/%d/%Y %I:%M:%S %p", errors="coerce"))
    out = dt.dt.strftime("%m/%d/%Y")
    return out.fillna("")

#Load file
df = pd.read_csv(file_path)

#Dates MM/DD/YYYY
df["Created Date"] = to_mmddyyyy(df["Created Date"])

#Calculated columns
df["MODEL"] = df["Vehicle Year Make"].astype(str) + " " + df["Model"].astype(str) + " " + df["Trim"].astype(str)
df["Paid Regst"] = df["License Transfer Fee"].apply(clean_number) + df["Reg Trans Fee"].apply(clean_number)
df["Selling Price"] = df["Vehicle Price"].apply(clean_number) + df["Smog Fee"].apply(clean_number) + df["Doc Fee"].apply(clean_number)
df["Sales Tax Due"] = df["Total Tax"].apply(clean_number) + df["Smog Fee"].apply(clean_number) + df["Doc Fee"].apply(clean_number)
df["Customer Name"] = df["Signer First Name"].astype(str) + " " + df["Signer Last Name"].astype(str)

#DMV sheet
dmv_df = df[[
    "Created Date", "MODEL", "Vehicle VIN", "Paid Regst", "Selling Price", "Sales Tax Due", "Customer Name","Business Name"
]].copy()

#CDTFA sheet map ROS Number
cdtfa_df = df[["Vehicle VIN", "Selling Price", "Sales Tax Due", "Signer State","Business Name"]].copy()
cdtfa_df["Vehicle VIN"] = cdtfa_df["Vehicle VIN"].apply(clean_vin)

#Read the report
ext = os.path.splitext(ros_report_path)[1].lower()
read_kwargs = {"sheet_name": None}
if ext == ".xls":
    # Requires: pip install xlrd
    read_kwargs["engine"] = "xlrd"

all_sheets = pd.read_excel(ros_report_path, **read_kwargs)

#VIN only map one ROS # which has the lastest date of sale
vin_targets  = ["VIN", "Vehicle VIN", "VIN Number", "VIN #"]
ros_targets  = ["ROS Number", "ROS #", "ROS No", "ROS"]
date_targets = ["Date of Sale", "Sale Date", "DOS", "Date"]

vin_to_ros: dict[str, str] = {}

for sheet_name, raw in all_sheets.items():
    if raw is None or raw.empty:
        continue

    #Read this sheet without headers so we can locate the *real* table header
    hdr_kwargs = {"sheet_name": sheet_name, "header": None}
    if ext == ".xls":
        hdr_kwargs["engine"] = "xlrd"
    nohdr = pd.read_excel(ros_report_path, **hdr_kwargs)
    if nohdr.empty:
        continue

    header_row = find_header_row(nohdr)
    if header_row is None:
        continue  # likely a title-only sheet

    #Build DataFrame from the detected header row
    tbl = nohdr.iloc[header_row:].reset_index(drop=True)
    tbl.columns = tbl.iloc[0]
    tbl = tbl.drop(index=0).reset_index(drop=True)
    tbl = tbl.dropna(axis=1, how="all")
    if tbl.empty:
        continue

    vin_col  = pick_column(tbl, vin_targets)
    ros_col  = pick_column(tbl, ros_targets)
    date_col = pick_column(tbl, date_targets)  # may be None

    if not vin_col or not ros_col:
        continue

    keep_cols = [vin_col, ros_col] + ([date_col] if date_col else [])
    tmp = tbl[keep_cols].copy()
    tmp[vin_col] = tmp[vin_col].apply(clean_vin)
    tmp = tmp.dropna(subset=[vin_col])

    if date_col:
        # Parse and sort so newest (max date) is kept per VIN
        tmp[date_col] = pd.to_datetime(tmp[date_col], errors="coerce")
        tmp = tmp.dropna(subset=[date_col])
        tmp = tmp.sort_values([vin_col, date_col])
        tmp = tmp.drop_duplicates(subset=[vin_col], keep="last")
    else:
        # No date available; just keep first occurrence per VIN
        tmp = tmp.drop_duplicates(subset=[vin_col], keep="first")

    for _, r in tmp.iterrows():
        v = r[vin_col]
        ros = r[ros_col]
        if v and pd.notna(ros) and v not in vin_to_ros:
            vin_to_ros[v] = str(ros).strip()

#Insert ROS Number via map (blank if no match)
cdtfa_df.insert(0, "ROS Number", cdtfa_df["Vehicle VIN"].map(vin_to_ros))

#Write Excel with conditional formatting (Signer State != CA) =========
with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
    dmv_df.to_excel(writer, sheet_name="DMV Tax Remittment Table", index=False)
    cdtfa_df.to_excel(writer, sheet_name="cdtfa", index=False)

    workbook = writer.book
    ws = writer.sheets["cdtfa"]

    # Red background for non-CA (case-insensitive)
    red = workbook.add_format({"bg_color": "#FF9999"})
    state_idx = cdtfa_df.columns.get_loc("Signer State")  # 0-based
    col_letter = chr(ord("A") + state_idx)                # Excel column letter
    last_row = len(cdtfa_df) + 1                          # include header

    ws.conditional_format(
        f"{col_letter}2:{col_letter}{last_row}",
        {"type": "formula", "criteria": f'=UPPER(${col_letter}2)<>"CA"', "format": red}
    )

print(f"Saved to: {output_path}")
