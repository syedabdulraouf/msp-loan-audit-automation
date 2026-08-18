# Mortgage Servicing Platform (MSP) Audit & Reporting Engine

A lightweight VBScript automation pipeline designed to process daily loan servicing extracts, calculate portfolio audit KPIs, identify escrow shortage exceptions, and generate automated PDF/XLSX compliance reports.

## Features
- **Data Ingestion:** Parses raw daily loan extract flat files (`.csv`).
- **Data Validation & Business Logic:** Detects negative escrow balances and flags accounts requiring immediate audit action.
- **Automated Reporting:** Utilizes COM automation with Microsoft Excel to compute summary statistics (Portfolio Total, Delinquency/Shortage Counts) and exports polished PDF reports.

## Tech Stack
- **Language:** VBScript
- **Environment:** Windows Script Host (WSH)
- **Integration:** Microsoft Office COM Automation (Excel)

## Usage
1. Place the daily extract file named `loans_daily.csv` in the root folder.
2. Execute the script via Command Prompt or double-click:
   ```cmd
   cscript Generate_MSP_Audit.vbs