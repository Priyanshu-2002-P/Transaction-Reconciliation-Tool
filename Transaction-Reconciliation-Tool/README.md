# Transaction Reconciliation Tool

A Python project that compares bank transaction records with an internal ledger using transaction IDs and creates an Excel exception report.

## Features
- Reconciles bank and ledger transactions by transaction ID.
- Identifies transactions missing from either source.
- Detects amount mismatches and invalid/missing amounts.
- Identifies duplicate transaction IDs in each source file.
- Exports results into separate worksheets in an Excel workbook.
- Prints a reconciliation summary in the terminal.

## Technologies
- Python 3.9+
- Pandas
- OpenPyXL
- CSV and Excel

## Project Structure
```text
Transaction-Reconciliation-Tool/
├── main.py
├── requirements.txt
├── README.md
├── data/
│   ├── bank_transactions.csv
│   └── internal_ledger.csv
└── output/
    └── (generated report)
```

## Setup
Open a terminal in this project folder and install dependencies:

```bash
python -m pip install -r requirements.txt
```

## Run
```bash
python main.py
```

The Excel report is generated at:

`output/reconciliation_report.xlsx`

## Input format
Both CSV files must contain these columns:

- `Transaction_ID`
- `Date`
- `Description`
- `Amount`

Replace the sample CSV files in `data/` with your own data, keeping the same column names.

## Notes
This is a demonstration project with sample transaction data. It does not connect to a live bank account or process real financial records.
