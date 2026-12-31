# Automated Procurement Report – Bogotá (Python)

## Overview
This Python script extracts contracts from a SQL Server database and generates an Excel report. Rather than providing raw data, it produces a summary: key performance indicators (KPIs), contracts by month, and the count and total value of contracts by competition group. It automates the manual task of summarizing the database. If the data is updated, you simply re-run the script.

## How it works
- **Load:** Connects to SQL Server and retrieves 101,504 contracts from Bogotá.
- **Prepare:** Classifies each contract by competition group and calculates its duration.
- **Calculate:** Builds the KPI table, the summary by competition group, and the monthly breakdown.
- **Visualize:** Generates two charts in PNG format.
- **Export:** Writes the tables into an Excel file with three sheets.

## Key KPIs
- **Total contracts:** 101,504
- **Total value:** COP 16.67 trillion
- **Median duration:** 272 days
- **% crossing into the next fiscal year:** 51.4% (contracts ending after December 31)
- **% with extensions:** 50.6% (contracts with at least one extension)
- **% of value in the top 1%:** 66.1% (share of total value held by the top 1% of contracts by value)

## Charts
![Contracts by month](grafico_meses.png)
![Competition](grafico_competencia.png)

## How to run
1. Requirements: Python 3, pandas, numpy, pyodbc, matplotlib, openpyxl, and access to the SQL Server database from the [SQL project](https://github.com/ALeguizamonG/secop-bogota-sql-analysis).
2. Run: `python reporte_secop.py`
3. Output: `reporte_secop_bogota.xlsx` and two PNG charts.

## Tools
Python · pandas · NumPy · matplotlib · pyodbc · SQL Server
