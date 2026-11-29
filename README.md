# Python Data Cleaner & Automated Excel Reporter

A lightweight, production-ready Python CLI pipeline that ingests messy `.csv` or `.xlsx` exports, normalizes schemas, removes duplicate records, flags data quality anomalies, and generates a formatted multi-sheet Excel report.

## The Problem
Operations and finance teams often spend hours every week manually cleaning exported spreadsheets—fixing mixed date formats, stripping currency symbols, removing duplicate rows, and building summary KPIs by hand.

## The Solution
This tool automates the entire cleanup and reporting workflow in a single command:
- **Schema Normalization:** Converts headers to consistent `snake_case` and trims extra whitespace.
- **Format Standardization:** Parses mixed date formats into `YYYY-MM-DD` and extracts clean numeric values from currency strings (`"$1,250.00"`, `"995 USD"`).
- **Deduplication & Quality Triage:** Removes exact duplicate rows and separates invalid/incomplete records into a dedicated `Data_Quality_Flags` sheet with clear reasons.
- **Formatted Excel Output:** Produces a 3-tab `.xlsx` workbook (`Summary_KPIs`, `Cleaned_Data`, `Data_Quality_Flags`) with frozen headers and auto-fitted columns.

## Quick Start

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run on the included sample dataset
python main.py --input sample_data.csv --output output/cleaned_report.xlsx
```

## Project Structure

```text
python-data-cleaner-reporter/
├── main.py             # Core cleaning, validation, and Excel export CLI
├── sample_data.csv     # Messy sample dataset for quick testing
├── requirements.txt    # Python dependencies (pandas, openpyxl)
├── .gitignore          # Standard Python & output exclusions
└── README.md           # Project documentation
```

## Author
**Mostafa Metwally** — Python Automation & AI Workflow Engineer  
Portfolio: [mostafadev007.github.io](https://www.google.com/search?q=https://mostafadev007.github.io/)
