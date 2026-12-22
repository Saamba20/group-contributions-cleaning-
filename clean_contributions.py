from pathlib import Path
import matplotlib.pyplot as plt
import openpyxl
import pandas as pd
import seaborn as sns

INPUT_FILE = Path("group_contributions_messy_practice_dataset.xlsx")
OUTPUT_XLSX = Path("group_contributions_cleaned.xlsx")
CHART_FILE = Path("contributions_summary.png")

raw = pd.read_excel(INPUT_FILE, sheet_name="Raw_Data")
readme = pd.read_excel(INPUT_FILE, sheet_name="Read_Me")

# 1. Deduplicate exact duplicate Transaction IDs (keeps first occurrence)
df = raw.drop_duplicates(subset=["Transaction ID"], keep="first").copy()

# 2. Parse dates as real datetimes
df["Contribution Date"] = pd.to_datetime(df["Contribution Date"], format="mixed")

# 3. Standardize Payment Method
payment_method_map = {
    "wave": "Wave",
    "mobile money": "Mobile Money",
    "cash": "Cash",
    "bank transfer": "Bank Transfer",
    "qmoney": "QMoney",
}
df["Payment Method"] = (
    df["Payment Method"].astype(str).str.strip().str.lower().map(payment_method_map)
)

# 4. Standardize Payment Status (keep raw status check for PEND flag)
raw_status_by_txn = raw.drop_duplicates(subset=["Transaction ID"]).set_index("Transaction ID")["Payment Status"]
df["Payment Status"] = (
    df["Payment Status"]
    .astype(str)
    .str.strip()
    .str.lower()
    .replace({"pend": "pending"})
    .str.capitalize()
)

# 5. Clean Amount (GMD) into numeric values
def clean_amount(val):
    if isinstance(val, (int, float)) and not pd.isna(val):
        return float(val)
    cleaned = str(val).replace("GMD", "").replace(",", "").strip()
    return float(cleaned)

df["Amount (GMD)"] = df["Amount (GMD)"].apply(clean_amount)

# 6. Flag anomalies without inventing missing IDs/names/phones
flags = []
for _, row in df.iterrows():
    row_flags = []
    if row["Amount (GMD)"] <= 0:
        row_flags.append("Non-positive amount")
    if raw_status_by_txn.get(row["Transaction ID"]) == "PEND":
        row_flags.append("Ambiguous status (PEND)")
    if pd.isna(row["Member ID"]):
        row_flags.append("Missing Member ID")
    if pd.isna(row["Full Name"]):
        row_flags.append("Missing Full Name")
    if pd.isna(row["Phone Number"]):
        row_flags.append("Missing Phone Number")
    flags.append("; ".join(row_flags) if row_flags else "OK")
df["Data_Quality_Flag"] = flags

# Format 8-digit phone numbers as strings where present
df["Phone Number"] = df["Phone Number"].apply(
    lambda x: str(int(x)).zfill(8) if pd.notna(x) else ""
)

# 7. Filter strictly to confirmed Paid transactions with positive amounts
valid_paid = df[(df["Payment Status"] == "Paid") & (df["Amount (GMD)"] > 0)].copy()
valid_paid["Month"] = valid_paid["Contribution Date"].dt.to_period("M").astype(str)

by_month = (
    valid_paid.groupby("Month")["Amount (GMD)"]
    .agg(Transactions="count", Total_GMD="sum")
    .reset_index()
)
by_method = (
    valid_paid.groupby("Payment Method")["Amount (GMD)"]
    .agg(Transactions="count", Total_GMD="sum")
    .sort_values("Total_GMD", ascending=False)
    .reset_index()
)
by_purpose = (
    valid_paid.groupby("Contribution Purpose")["Amount (GMD)"]
    .agg(Transactions="count", Total_GMD="sum")
    .sort_values("Total_GMD", ascending=False)
    .reset_index()
)

kpi_df = pd.DataFrame({
    "Metric": [
        "Total Transactions (Deduplicated)",
        "Unique Member IDs",
        "Paid Transactions (All)",
        "Valid Paid Transactions (Amount > 0)",
        "Pending Transactions (incl. PEND)",
        "Failed Transactions",
        "Total Valid Paid Amount (GMD)",
        "Excluded Paid Rows (Zero / Negative)",
    ],
    "Value": [
        len(df),
        df["Member ID"].nunique(),
        int((df["Payment Status"] == "Paid").sum()),
        len(valid_paid),
        int((df["Payment Status"] == "Pending").sum()),
        int((df["Payment Status"] == "Failed").sum()),
        float(valid_paid["Amount (GMD)"].sum()),
        int((df["Payment Status"] == "Paid").sum() - len(valid_paid)),
    ],
})

issue_rows = [
    ("ISS-001", "TXN0026", "Transaction ID", "Exact duplicate row", "Removed duplicate; kept first occurrence", "No", "Verified identical"),
    ("ISS-002", "TXN0023", "Amount (GMD)", 'Text amount "GMD 500"', "Converted to numeric 500", "No", "Valid positive paid"),
    ("ISS-003", "TXN0077", "Amount (GMD)", 'Text amount "1,000"', "Converted to numeric 1000", "No", "Valid positive paid"),
    ("ISS-004", "TXN0068", "Amount (GMD)", "Negative amount (-200) marked Paid", "Excluded from Paid GMD total; flagged", "Yes", "Verify reversal/refund"),
    ("ISS-005", "TXN0139", "Amount (GMD)", "Zero amount (0) marked Paid", "Excluded from Paid GMD total; flagged", "Yes", "Confirm zero-value entry"),
    ("ISS-006", "TXN0020, TXN0160", "Contribution Date", "Slash date formats", "Parsed to datetime; formatted DD-MMM-YYYY", "No", "Consistent date type"),
    ("ISS-007", "Multiple (3 rows)", "Payment Method", "Case inconsistencies", "Normalized to canonical labels", "No", "Wave/Mobile Money/Bank Transfer"),
    ("ISS-008", "Multiple (2 rows)", "Payment Status", "paid / PEND values", "Normalized paid; mapped PEND->Pending & flagged", "Yes", "Confirm PEND with treasurer"),
    ("ISS-009", "TXN0056, TXN0127", "Member ID", "Blank Member ID", "Left blank; flagged for review", "Yes", "Match against roster"),
    ("ISS-010", "TXN0008, TXN0029, TXN0064, TXN0112", "Full Name", "Blank Full Name", "Left blank; flagged for review", "Yes", "Do not invent values"),
    ("ISS-011", "TXN0014, TXN0050, TXN0089, TXN0143", "Phone Number", "Blank Phone Number", "Left blank; flagged for review", "Yes", "Request 8-digit number"),
]
issue_df = pd.DataFrame(
    issue_rows,
    columns=["Issue ID", "Transaction ID", "Column", "Issue Found", "Action Taken", "Needs Follow-up?", "Notes"],
)

with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
    raw.to_excel(writer, sheet_name="Raw_Data", index=False)
    df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
    issue_df.to_excel(writer, sheet_name="Issue_Log", index=False)
    kpi_df.to_excel(writer, sheet_name="Summary", index=False, startrow=0)
    by_month.to_excel(writer, sheet_name="Summary", index=False, startrow=11)
    by_method.to_excel(writer, sheet_name="Summary", index=False, startrow=20)
    by_purpose.to_excel(writer, sheet_name="Summary", index=False, startrow=29)
    readme.to_excel(writer, sheet_name="Read_Me", index=False)

wb = openpyxl.load_workbook(OUTPUT_XLSX)
ws_clean = wb["Cleaned_Data"]
date_col_idx = list(df.columns).index("Contribution Date") + 1
for row_idx in range(2, ws_clean.max_row + 1):
    ws_clean.cell(row=row_idx, column=date_col_idx).number_format = "DD-MMM-YYYY"
wb.save(OUTPUT_XLSX)

sns.set_theme(style="whitegrid")
fig, axes = plt.subplots(1, 3, figsize=(16, 4.8))

axes[0].bar(by_month["Month"], by_month["Total_GMD"], color="#1f77b4")
axes[0].set_title("Valid Paid Contributions by Month (GMD)")
axes[0].set_xlabel("Month")
axes[0].set_ylabel("Total GMD")
axes[0].tick_params(axis="x", rotation=45)

axes[1].barh(by_method["Payment Method"], by_method["Total_GMD"], color="#2ca02c")
axes[1].invert_yaxis()
axes[1].set_title("Valid Paid Contributions by Payment Method")
axes[1].set_xlabel("Total GMD")

axes[2].barh(by_purpose["Contribution Purpose"], by_purpose["Total_GMD"], color="#ff7f0e")
axes[2].invert_yaxis()
axes[2].set_title("Valid Paid Contributions by Purpose")
axes[2].set_xlabel("Total GMD")

plt.tight_layout()
plt.savefig(CHART_FILE, dpi=150)
print(f"Done. Wrote {OUTPUT_XLSX} and {CHART_FILE}.")