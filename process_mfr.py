"""
=======================================================================
  MONTHLY MFR PROCESSOR
=======================================================================
  WHAT THIS DOES:
  Fills in all 11 extra columns (AR through BB) on this month's fresh
  download, so it looks exactly like your database - no VLOOKUPs, no
  Ctrl+D, no MID formulas by hand.

  ------------------------------------------------------------------
  EACH MONTH YOU ONLY CHANGE ONE LINE:  the file name just below.
  ------------------------------------------------------------------
"""

# ================= CHANGE THIS ONE LINE EACH MONTH =================
MFR_FILE = "MFR.xlsx"     # <-- the workbook you are working in this month
# ==================================================================

# Your workbook must contain these three tabs, named EXACTLY like this
# (to rename a tab: double-click the tab name at the bottom of Excel, type, Enter):
HIST_SHEET   = "MFR Drill Through - Copy"   # last month's database you pasted in
INPUT_SHEET  = "MFR Drill Through"          # this month's FRESH download you pasted in
MAP_SHEET    = "Mapping & Control"          # your lookup table (carries over each month)
OUTPUT_SHEET = "Processed"                  # the script creates this tab for you

# ------------------------------------------------------------------
# You should not need to touch anything below this line.
# ------------------------------------------------------------------
import sys
import pandas as pd

FINAL_COLS = [
    'Fiscal Year','Unit Subcode','Account Number','Sub Account','Account Type',
    'Account Status','Record Date','Voucher','Transaction Description','Object Code',
    'Object Code Description','Transaction Type','Amount','Document ID','Image Exists',
    'Document Image Link','DTN','Encumbrance #','Request #','Check Info','Define Code 1',
    'Define Code 2','Define Code 3','Define Code 4','Define Code 5 Encrypted','Define Code 6',
    'Tag A','Tag B','Mail Code','Vendor Name','Vendor EID','Official Service Begin Date',
    'Official Service End Date','Dept Service Begin Date','Dept Service End Date','Notes 1',
    'Notes 2','Notes 3','Define Comments','Voucher Comments 1','Voucher Comments 2',
    'Voucher Comments 3','Transaction Unique ID','Account','ACCOUNT TITLE','DESCRIPTION',
    'Category','High Level','Month','Year','Date','Budget_Category','Budget_Key',
    'Budget_Key|DESCRIPTION',
]


def one_value_per_key(df, key, val):
    """Build a lookup {key: value}. If the history ever disagreed with itself,
       keep the most commonly used value."""
    clean = df.dropna(subset=[key, val])
    clean = clean[clean[val].astype(str).str.strip() != ""]
    return clean.groupby(key)[val].agg(lambda s: s.mode().iloc[0]).to_dict()


def make_account(account_number, sub_account):
    """AR = CONCATENATE(Account Number, Sub Account), sub padded to 2 digits."""
    sub = str(sub_account).strip()
    if sub.endswith('.0'):
        sub = sub[:-2]
    return str(account_number).strip() + sub.zfill(2)


def copy_formatting(book, source_sheet, target_sheet, n_rows):
    """Make 'target_sheet' look like 'source_sheet': copy the header-row style,
       each column's number format, and column widths. This mirrors your real
       tab, so if you ever restyle it, the output follows automatically."""
    from copy import copy
    src = book[source_sheet]
    tgt = book[target_sheet]

    max_col = tgt.max_column

    # 1. Header row (row 1): copy font, fill, alignment, border from source
    for c in range(1, max_col + 1):
        s = src.cell(row=1, column=c)
        t = tgt.cell(row=1, column=c)
        if s.has_style:
            t.font = copy(s.font)
            t.fill = copy(s.fill)
            t.alignment = copy(s.alignment)
            t.border = copy(s.border)
            t.number_format = s.number_format

    # 2. Data cells: copy each column's number format from source row 2
    #    down every data row (rows 2 .. n_rows+1) — cheap and keeps dates/$ right
    for c in range(1, max_col + 1):
        fmt = src.cell(row=2, column=c).number_format
        if fmt and fmt != 'General':
            for r in range(2, n_rows + 2):
                tgt.cell(row=r, column=c).number_format = fmt

    # 3. Column widths
    for letter, dim in src.column_dimensions.items():
        if dim.width:
            tgt.column_dimensions[letter].width = dim.width

    # 4. Freeze the header row like a proper data tab
    tgt.freeze_panes = "A2"


def check_sheets():
    """Friendly check: make sure the three tabs exist before we start."""
    try:
        found = pd.ExcelFile(MFR_FILE).sheet_names
    except FileNotFoundError:
        sys.exit(f"\n  STOP: I can't find a file called '{MFR_FILE}'.\n"
                 f"  Make sure the script and the Excel file are in the SAME folder,\n"
                 f"  and that the name on the CHANGE-THIS line matches exactly.\n")
    for needed in (HIST_SHEET, INPUT_SHEET, MAP_SHEET):
        if needed not in found:
            sys.exit(f"\n  STOP: I opened '{MFR_FILE}' but there is no tab named "
                     f"'{needed}'.\n  The tabs I found are: {found}\n"
                     f"  Rename the tab in Excel (double-click the tab, type the name) "
                     f"and run again.\n")


def process():
    check_sheets()

    raw  = pd.read_excel(MFR_FILE, sheet_name=INPUT_SHEET, dtype=str)
    hist = pd.read_excel(MFR_FILE, sheet_name=HIST_SHEET,  dtype=str)
    m    = pd.read_excel(MFR_FILE, sheet_name=MAP_SHEET, usecols="A:C", dtype=str)

    raw = raw.rename(columns={'Budget Group Number': 'Account Number'})

    # Rebuild the lookup KEY from raw columns (never trust the AR formula column,
    # which reads as blank if Excel hasn't recalculated the file).
    hist['Account'] = [make_account(a, s) for a, s in
                       zip(hist['Account Number'], hist['Sub Account'])]
    m.columns = ['Account', 'Sub', 'TITLE']
    m = m.dropna(subset=['Account'])
    m['Account'] = m['Account'].astype(str).str.strip()

    # --- The lookup tables ---
    title_map = one_value_per_key(m,    'Account', 'TITLE')            # AS <- Mapping & Control
    desc_map  = one_value_per_key(hist, 'Account', 'DESCRIPTION')      # AT <- history
    cat_map   = one_value_per_key(hist, 'Account', 'Category')         # AU <- history
    hl_map    = one_value_per_key(hist, 'Account', 'High Level')       # AV <- history
    bcat_map  = one_value_per_key(hist, 'Account', 'Budget_Category')  # AZ <- history

    # --- Build the 11 columns ---
    raw['Account'] = [make_account(a, s) for a, s in
                      zip(raw['Account Number'], raw['Sub Account'])]        # AR

    rd = raw['Record Date'].astype(str).str.replace('.0', '', regex=False)
    raw['Month'] = rd.str[4:6]   # AW = MID(Record Date, 5, 2)
    raw['Year']  = rd.str[0:4]   # AX = MID(Record Date, 1, 4)
    raw['Date']  = rd.str[6:8]   # AY = MID(Record Date, 7, 2)

    raw['ACCOUNT TITLE']   = raw['Account'].map(title_map)   # AS
    raw['DESCRIPTION']     = raw['Account'].map(desc_map)    # AT
    raw['Category']        = raw['Account'].map(cat_map)     # AU
    raw['High Level']      = raw['Account'].map(hl_map)      # AV
    raw['Budget_Category'] = raw['Account'].map(bcat_map)    # AZ

    raw['Budget_Key'] = raw['Account Number'].astype(str) + '|' + raw['Budget_Category'].astype(str)  # BA
    raw['Budget_Key|DESCRIPTION'] = raw['Budget_Key'] + '|' + raw['DESCRIPTION'].astype(str)          # BB

    # Amount stored as a real number (so it sums and shows as currency)
    raw['Amount'] = pd.to_numeric(raw['Amount'], errors='coerce')

    processed = raw.reindex(columns=FINAL_COLS)

    # --- Tell you about any account we couldn't fill (new accounts) ---
    for col, src in [('ACCOUNT TITLE', "'Mapping & Control'"),
                     ('DESCRIPTION', 'the database'), ('Category', 'the database'),
                     ('High Level', 'the database'), ('Budget_Category', 'the database')]:
        missing = processed[processed[col].isna()]['Account'].dropna().unique()
        if len(missing):
            print(f"  HEADS UP: {col} is blank for {len(missing)} new account(s) "
                  f"not yet in {src}:")
            print(f"           {list(missing)}")

    # --- Write the finished rows to the 'Processed' tab (other tabs untouched) ---
    with pd.ExcelWriter(MFR_FILE, engine="openpyxl",
                        mode="a", if_sheet_exists="replace") as xw:
        processed.to_excel(xw, sheet_name=OUTPUT_SHEET, index=False)
        # Copy styling from the source tab so 'Processed' looks identical
        copy_formatting(xw.book, HIST_SHEET, OUTPUT_SHEET, n_rows=len(processed))

    print(f"\n  SUCCESS. {len(processed):,} rows are ready on the "
          f"'{OUTPUT_SHEET}' tab of {MFR_FILE}.")
    print(f"  Next: copy the '{OUTPUT_SHEET}' rows and paste them at the bottom of "
          f"'{HIST_SHEET}' to grow your database for next month.\n")


if __name__ == "__main__":
    process()
