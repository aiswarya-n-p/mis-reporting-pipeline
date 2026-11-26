# Automated MIS Reporting Pipeline

Python pipeline that consolidates messy multi-site operations files into a reconciled
Excel MIS workbook (Daily / Weekly / Monthly), with a dashboard, data-quality log and an email draft with charts.
Built as a simulated case study using synthetic data.

## Problem
Three sites send daily volume files with different headers, date formats, duplicates and bad values.
Consolidating them by hand is slow, error-prone and hard to prove accurate.

## What it does
1. Reads CSV/XLSX files and standardises headers, dates and process names
2. Validates data (missing, negative, impossible and duplicate rows) and logs every issue
3. Builds an Excel workbook with live formulas: Dashboard, Daily, Weekly, Monthly, Data
4. Reconciles: raw rows = blank + invalid + duplicate + clean rows, plus cross-checks
5. Creates an HTML email draft with KPI tables and bar/pie charts

## KPIs
Productivity = Processed / Received | Accuracy = 1 - Errors / Processed | SLA = Within SLA / Processed | Backlog = Received - Processed

## Results (simulated)
- Manual preparation time: [X] min (timed by me) vs automated run: ~1 second
- Data issues caught automatically: 25 (13 invalid rows, 9 duplicates, 3 blank rows)
- Reconciliation variance: 0

## How to run
    python -m venv myvenv
    myvenv\Scripts\activate
    pip install -r requirements.txt
    python generate_sample_data.py
    python mis_automation.py
    python mis_automation.py --report-date 2026-11-10

## Tech
Python (pandas, openpyxl, matplotlib), Excel (SUMIFS, conditional formatting, charts)

## Screenshots
![Dashboard](Docs/dashboard.png)
![Reconciliation](Docs/reconciliation.png)
![Email](Docs/email.png)
