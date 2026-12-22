# Group Contributions Cleaning

This Python project cleans a synthetic community savings group dataset and summarizes confirmed contributions in Gambian dalasi (GMD). The practice workbook contains 180 transaction rows with deliberately inserted data issues. All names and phone numbers are fictional.

## Run the project

From the repository root, create a virtual environment, install the dependencies, and run the script. The commands below are for macOS and Linux.

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install "pandas>=2.0" openpyxl matplotlib seaborn
python clean_contributions.py
```

On Windows PowerShell, use `py -m venv .venv` and `.venv\Scripts\Activate.ps1` for the first two steps.

The script reads [the practice workbook](group_contributions_messy_practice_dataset.xlsx) and regenerates [the cleaned workbook](group_contributions_cleaned.xlsx) and [the summary chart](contributions_summary.png) in the current directory.

## Cleaning and reporting

- Keep the first row for each transaction ID and standardize dates, payment methods, statuses, and amounts.
- Flag missing member IDs, names, and phone numbers. Convert ambiguous `PEND` statuses to `Pending` and flag them for review.
- Include only confirmed `Paid` transactions with positive amounts in contribution totals. Summarize those totals by month, payment method, and contribution purpose.

The cleaned workbook includes the raw data, cleaned records, an issue log, summary tables, and the original practice instructions.

## Results

After deduplication, the dataset contains 179 transactions and 57 unique member IDs. The 146 eligible paid transactions total **GMD 73,300**. Two rows marked paid were excluded from that total because their amounts were zero or negative.

![Bar charts of valid paid contributions grouped by month, payment method, and contribution purpose](contributions_summary.png)
