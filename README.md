# Bank Transaction Report Generator

An automated Excel VBA macro that processes 50,000+ real bank transactions, 
flags anomalies, and generates a formatted summary report with one click.

## What It Does

- Loops through 50,000+ transaction records and generates a clean summary report
- Flags anomalies including high-value transactions (>$500), suspicious login 
  attempts (>1), and low balance accounts (<$200)
- Breaks down transactions by channel (ATM, Online, Branch)
- Outputs a formatted, timestamped report sheet automatically

## How to Use

1. Open `Bank_Transaction_Report_Generator.xlsm` in Excel
2. Enable macros when prompted
3. Click the **Generate Report** button on the RawData sheet
4. View the generated report in the **Report** tab

## Tech Stack

- Excel VBA / Macros
- Data: 50,000+ real bank transaction records

## Key Results

| Metric | Value |
|--------|-------|
| Total Transactions | 50,000 |
| Total Debits | 38,747 |
| Total Credits | 11,253 |
| High Value Flags (>$500) | 9,130 |
| Suspicious Login Flags | 2,453 |
| Low Balance Flags | 774 |

## Skills Demonstrated

- Excel VBA / Macro development
- Financial data analysis
- Anomaly detection logic
- Automated reporting
