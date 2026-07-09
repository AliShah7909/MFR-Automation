# MFR Monthly Processor

A small Python tool that turns a raw monthly financial "drill through" export
into a fully classified table — automatically doing the VLOOKUPs, the
concatenations, and the date-splitting that would otherwise be done by hand in
Excel every month.

It replaces this manual routine:

- one `CONCATENATE` to build an account key
- a `VLOOKUP` to pull the account title from a mapping sheet
- four more lookups (description, category, high level, budget category) from
  the running history
- three `MID` formulas to split a date into month / year / day
- two more `CONCATENATE`s to build key fields

...across every row, in one double-click.

---

## How it works

You work inside **one Excel workbook** that has three tabs:

| Tab name              | What it is                                        |
|-----------------------|---------------------------------------------------|
| `MFR Drill Through - Copy` | Your running history / database (grows each month) |
| `MFR Drill Through`   | This month's fresh raw download (paste it in raw) |
| `Mapping & Control`   | Lookup table: account → account title             |

Run the script and it adds a fourth tab, **`Processed`**, containing this
month's rows with all 11 derived columns filled in and formatted to match your
history tab. You then paste those rows into the bottom of the history tab to
grow the database for next month.

### The 11 derived columns

| Column | How it is built |
|--------|-----------------|
| `Account` | `Account Number` + `Sub Account` (padded to 2 digits) |
| `ACCOUNT TITLE` | lookup into `Mapping & Control` |
| `DESCRIPTION` | lookup from history, by account |
| `Category` | lookup from history, by account |
| `High Level` | lookup from history, by account |
| `Month` / `Year` / `Date` | split from `Record Date` (YYYYMMDD) |
| `Budget_Category` | lookup from history, by account |
| `Budget_Key` | `Account Number` + `\|` + `Budget_Category` |
| `Budget_Key\|DESCRIPTION` | `Budget_Key` + `\|` + `DESCRIPTION` |

When an account has never been seen before, the tool leaves its classification
columns blank and prints a **HEADS UP** listing the new accounts, so nothing is
ever silently miscategorized.

---

## Setup (one time)

1. Install [Python](https://www.python.org/downloads/). On the first installer
   screen, check **"Add Python to PATH."**
2. Open a terminal / Command Prompt and install the two libraries:
   ```
   pip install pandas openpyxl
   ```

## Running it

1. Put `process_mfr.py`, `RUN_ME.bat`, and your workbook in the **same folder**.
2. Open `process_mfr.py` and set the file name near the top:
   ```python
   MFR_FILE = "MFR.xlsx"
   ```
3. Make sure the workbook is **saved and closed**.
4. Double-click `RUN_ME.bat` (Windows), or run `python process_mfr.py`.
5. Reopen the workbook — the new `Processed` tab is there.

---

## Try it with the included sample

This repo ships with **`SAMPLE - August 2026.xlsx`** — a workbook of completely
fake data with the right structure. To see the tool work:

1. Edit `process_mfr.py`: `MFR_FILE = "SAMPLE - August 2026.xlsx"`
2. Run it.
3. Open the sample file and look at the new `Processed` tab.

---

## A note on data & privacy

**This repository intentionally contains no real data.** The `.gitignore`
blocks every `.xlsx` / `.xls` / `.csv` file from ever being committed, except
the clearly-labelled fake `SAMPLE - *.xlsx`. Keep your real financial workbooks
out of the repo — run the tool locally against them.

## License

MIT — see [LICENSE](LICENSE).
