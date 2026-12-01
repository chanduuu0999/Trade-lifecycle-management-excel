# Excel-Based Trade Lifecycle Management (TLC)

## Project Overview

This project demonstrates a simplified End-to-End Trade Lifecycle (TLC) process using Microsoft Excel.

It simulates how equity trades move through different operational stages, from initial trade capture to validation, confirmation, settlement and reconciliation.

The project uses 20 fictional equity trades to demonstrate fundamental investment banking operations concepts and Excel-based workflow management.

## Project Objectives

- Understand the end-to-end trade lifecycle.
- Organise and capture trade information.
- Perform basic trade validation checks.
- Identify counterparty confirmation mismatches.
- Monitor settlement status.
- Perform basic cash reconciliation.
- Summarise operational results through an Excel dashboard.

## Trade Lifecycle Workflow

The workbook contains seven interconnected worksheets:

| Worksheet | Description |
|---|---|
| 1. Raw Data | Contains 20 fictional equity trade records. |
| 2. Trade Capture | Links raw trade information and calculates trade value. |
| 3. Validation | Checks counterparty, quantity, price and execution status. |
| 4. Confirmation | Compares internal trade quantities with simulated counterparty confirmations. |
| 5. Settlement | Determines settlement status based on validation and confirmation results. |
| 6. Reconciliation | Compares trade value with the absolute settlement cash impact. |
| 7. Dashboard | Displays key operational metrics and trade summaries. |

## Excel Functions Used

The project uses the following Excel functions:

- IF()
- AND()
- ABS()
- COUNTIF()
- COUNTA()
- ROW REFERENCES AND CELL REFERENCES

Additional Excel features:
- Data Validation
- Dropdown Lists
- Conditional Formatting
- Excel Tables
- Formula-Based Automation

## Tools & Technologies

- Microsoft Excel
- Excel Formulas
- Data Validation
- Conditional Formatting

**Note:** This beginner version does not use VBA, macros or Power Query.

## Sample Trade Scenarios

The workbook includes simulated operational exceptions, such as:

- Missing counterparty information.
- Zero trade quantity.
- Pending trade execution status.
- Counterparty confirmation quantity mismatches.

These scenarios help demonstrate how operational checks identify potential trade-processing issues.

## Key Learning Outcomes

Through this project, I explored:

- Trade capture and processing.
- Trade validation controls.
- Counterparty confirmation.
- Settlement monitoring.
- Cash reconciliation.
- Exception identification.
- Excel-based operational reporting.

## Project Limitations

This is an educational simulation, not a production-grade investment banking system.

The settlement and reconciliation logic is simplified. It does not cover actual clearing-house processes, delivery-versus-payment mechanisms, transaction fees, taxes, margin requirements or real-world settlement regulations.

All trade records and counterparties are fictional.

## Future Improvements

- Introduce XLOOKUP and SUMIFS.
- Build Pivot Table-based reporting.
- Add automated exception reports.
- Explore Power Query for data processing.
- Introduce VBA macros for workflow automation.

## Project File

`TLC_Beginner_Project_20_Trades.xlsx`

## Disclaimer

This project was developed for educational purposes to understand the fundamentals of trade lifecycle management and Excel-based financial operations.
