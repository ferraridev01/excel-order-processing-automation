# Excel Order Processing Automation

This project automates the processing of Excel order data using Python and openpyxl.

## Features

- Reads an `.xlsx` file
- Accesses a specific worksheet
- Validates row structure and order data
- Groups orders by customer
- Calculates order totals
- Generates:
  - one report per customer
  - one consolidated report
  - one error report
  - one summary report

## Technologies

- Python
- openpyxl
- pathlib
- re

## Input structure

The Excel file must contain a worksheet called `Orders` with the following columns:

1. Order ID
2. Customer
3. Product
4. Quantity
5. Unit Price
6. Status

Accepted status values:

- approved
- pending
- cancelled

## How to run

1. Install dependencies:

```bash
pip install -r requirements.txt
```

2. Place your Excel file in the project root with the name:

```bash
orders.xlsx
```

3. Run the script:

```bash
python main.py
```

## Output

The script creates a `reports/` folder containing:

- customer reports
- `consolidated_report.xlsx`
- `errors.xlsx`
- `summary.xlsx`

## Skills Demonstrated

- File handling with Python
- Excel automation
- Data validation
- Error handling
- Report generation
- Code organization with functions

## Screenshots

### Terminal Output

![Terminal Output](images/terminal.png)

### Generated Reports Folder

![Reports Folder](images/reports-folder.png)

### Consolidated Report Example

![Consolidated Report](images/consolidated-report.png)

