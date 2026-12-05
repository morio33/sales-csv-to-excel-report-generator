# Sales CSV to Excel Report Generator

A Python automation project that transforms raw sales data stored in CSV files into structured Excel reports.

The application validates and cleans sales records, calculates revenue summaries, identifies suspicious transactions for review, and generates a multi-sheet Excel workbook.

## Project Overview

Small businesses and bookkeeping professionals often receive sales data in CSV format that requires manual checking, cleaning, and reporting.

This tool automates much of that repetitive work by validating sales records, identifying incomplete or suspicious transactions, calculating revenue summaries, and generating an organised Excel workbook. It helps users review their sales data more efficiently while maintaining a record of rejected transactions and data-quality issues.

### What You Provide and Receive

**You provide:** A sales CSV file containing transaction dates, product names, quantities, and unit prices.

**You receive:** An organised Excel workbook containing revenue summaries, cleaned sales records, an audit summary, rejected transactions with explanations, and records flagged for human review.

## Features

- CSV file inspection and preflight validation.
- Required-column checking.
- Detection of missing or invalid sales records.
- Separation of accepted and rejected records.
- Rejection reasons recorded for audit purposes.
- Accurate monetary calculations using Python's `Decimal`.
- Financial rounding using `ROUND_HALF_UP`.
- Revenue summaries by product and month.
- Identification of suspicious records for human review.
- Excel workbook generation with five worksheets.
- Safe output naming to avoid overwriting previous reports.
- Command-line options using `argparse`.
- Automated unit tests using Python's `unittest`.

## Technologies Used

- Python
- CSV
- openpyxl
- Decimal
- argparse
- unittest

## Project Structure

```text
sales-csv-to-excel-report-generator/
|
|-- report_generator.py
|-- test_report_generator.py
|-- raw_sales_messy.csv
|-- README.md
|-- .gitignore
|
`-- demo/
    `-- sales_report.xlsx
```

## Requirements

- Python 3.11 or newer.
- openpyxl.

Install the required package:

```bash
pip install openpyxl
```

## How to Run

Clone or download the project.

Open a terminal in the project directory.

Run the application:

```bash
python report_generator.py raw_sales_messy.csv
```

The application processes the input file and generates an Excel report.

### Command-Line Options

Display available options:

```bash
python report_generator.py --help
```

Specify an output directory:

```bash
python report_generator.py raw_sales_messy.csv --output-dir reports
```

Enable verbose output:

```bash
python report_generator.py raw_sales_messy.csv --verbose
```

Specify a different CSV encoding:

```bash
python report_generator.py raw_sales_messy.csv --encoding cp1252
```

Specify a different CSV delimiter (for example, a semicolon):

```bash
python report_generator.py raw_sales_messy.csv --delimiter ";"
```

## Input Data Format

The application expects a CSV file containing these required columns:

| Column | Description |
|---|---|
| Date | Sales transaction date |
| Product | Product name |
| Quantity | Number of units sold |
| Price | Unit selling price |

A sample input file, `raw_sales_messy.csv`, is included.

## Excel Report Structure

The generated workbook contains five worksheets.

### 1. Summary

Provides:

- Total revenue.
- Top-performing product.
- Revenue by product.
- Revenue by month.

### 2. Details

Contains accepted sales transactions and their calculated line totals.

### 3. Audit

Summarises accepted and rejected records and provides rejection counts by reason.

### 4. Rejected Records

Preserves rejected transactions and documents why they were excluded from the accepted sales calculations.

### 5. Flags

Identifies suspicious transactions that require human review.

Flagged records remain included in the calculated totals. A flag is a review warning, not an automatic rejection.

## Sample Results

Running the application with the included sample CSV produces:

| Metric | Result |
|---|---:|
| Original records | 10 |
| Accepted records | 7 |
| Rejected records | 3 |
| Total revenue | $7,112.50 |
| Top product | Laptop |
| Suspicious records flagged | 0 |

### Rejection Breakdown

| Reason | Count |
|---|---:|
| Missing date | 1 |
| Missing product | 1 |
| Missing quantity | 1 |

The sample workbook is available in the `demo` folder.

## Running the Tests

Run the automated test suite:

```bash
python -m unittest test_report_generator.py -v
```

The tests cover:

- Data cleaning and validation.
- Revenue summary calculations.
- Duplicate detection.
- Suspicious-record flagging.
- Missing-file handling.
- Monetary conversion and financial rounding.
- CSV encoding support.
- Alternative CSV delimiters.
- Invalid encoding error handling.
- Report generation when all records are rejected.
- Excel date and quantity formatting.
- Excel currency formatting.

The current test suite contains 12 automated tests covering data validation, CSV compatibility, error handling, report generation, and Excel formatting.

## Design Considerations

**Financial accuracy:** Monetary calculations use `Decimal` rather than relying on ordinary floating-point arithmetic.

**Data integrity:** Rejected records are preserved with their rejection reasons instead of being silently discarded.

**Auditability:** The generated workbook separates accepted transactions, rejected records and suspicious records for easier review.

**Safe output handling:** Existing reports are not intentionally overwritten when new reports are generated.

## Limitations

This project is a portfolio prototype. Generated reports should be reviewed and validated before being used for business or financial decisions.

- The application expects the specified CSV column names.
- It does not connect directly to accounting software or external databases.
- Suspicious-record flags require human interpretation.
- The sample dataset is intended for demonstration and testing, not as real business financial data.
- The application should be tested with each business's actual data format before being adopted into its workflow.

## Future Improvements

Potential future enhancements include:

- Support for additional CSV formats and column mappings.
- More configurable data-validation rules.
- Additional reporting metrics.
- Automated email delivery of generated reports.
- Integration with external business systems.

## Author

**Okon Morio**

Python Automation | CSV & Excel Reporting | Environmental Science | GIS & Remote Sensing

GitHub: [@morio33](https://github.com/morio33)