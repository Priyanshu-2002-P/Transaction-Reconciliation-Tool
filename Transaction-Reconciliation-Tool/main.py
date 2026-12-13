import os
import pandas as pd

# Create output directory
os.makedirs("output", exist_ok=True)

# Load source files
bank = pd.read_csv("data/bank_transactions.csv")
ledger = pd.read_csv("data/internal_ledger.csv")

required_columns = {"Transaction_ID", "Date", "Description", "Amount"}
for filename, df in [("bank_transactions.csv", bank), ("internal_ledger.csv", ledger)]:
    missing = required_columns - set(df.columns)
    if missing:
        raise ValueError(f"{filename} is missing required columns: {sorted(missing)}")

# Normalize IDs and amounts
for df in (bank, ledger):
    df["Transaction_ID"] = df["Transaction_ID"].astype(str).str.strip()
    df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce")

# Find duplicate IDs before removing duplicates for the comparison
bank_duplicates = bank[bank.duplicated("Transaction_ID", keep=False)].copy()
ledger_duplicates = ledger[ledger.duplicated("Transaction_ID", keep=False)].copy()

# Reconcile one row per transaction ID
bank_unique = bank.drop_duplicates("Transaction_ID", keep="first")
ledger_unique = ledger.drop_duplicates("Transaction_ID", keep="first")

reconciliation = bank_unique.merge(
    ledger_unique,
    on="Transaction_ID",
    how="outer",
    suffixes=("_Bank", "_Ledger"),
    indicator=True
)

missing_in_ledger = reconciliation[reconciliation["_merge"] == "left_only"].copy()
missing_in_bank = reconciliation[reconciliation["_merge"] == "right_only"].copy()

matched = reconciliation[reconciliation["_merge"] == "both"].copy()
amount_mismatches = matched[
    matched["Amount_Bank"].isna()
    | matched["Amount_Ledger"].isna()
    | (matched["Amount_Bank"] != matched["Amount_Ledger"])
].copy()

matched_records = matched[
    matched["Amount_Bank"].notna()
    & matched["Amount_Ledger"].notna()
    & (matched["Amount_Bank"] == matched["Amount_Ledger"])
].copy()

report_path = "output/reconciliation_report.xlsx"
with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
    reconciliation.to_excel(writer, sheet_name="All_Reconciliation", index=False)
    matched_records.to_excel(writer, sheet_name="Matched_Records", index=False)
    missing_in_ledger.to_excel(writer, sheet_name="Missing_In_Ledger", index=False)
    missing_in_bank.to_excel(writer, sheet_name="Missing_In_Bank", index=False)
    amount_mismatches.to_excel(writer, sheet_name="Amount_Mismatches", index=False)
    bank_duplicates.to_excel(writer, sheet_name="Bank_Duplicates", index=False)
    ledger_duplicates.to_excel(writer, sheet_name="Ledger_Duplicates", index=False)

print("Transaction Reconciliation Completed!")
print(f"Excel report generated: {report_path}")
print("\nReconciliation Summary")
print("----------------------")
print(f"Matched records: {len(matched_records)}")
print(f"Missing in ledger: {len(missing_in_ledger)}")
print(f"Missing in bank: {len(missing_in_bank)}")
print(f"Amount mismatches: {len(amount_mismatches)}")
print(f"Bank duplicate rows: {len(bank_duplicates)}")
print(f"Ledger duplicate rows: {len(ledger_duplicates)}")
