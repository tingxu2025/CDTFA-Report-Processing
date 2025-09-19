# CDTFA Report Processing

## Overview
This project is a **backup copy** of a Python script designed to process **Dealer Center exported files** and generate a consolidated Excel workbook for DMV and CDTFA tax remittance reporting.  
**Note**: This repository contains only generic, non-confidential logic. No company-specific or private information is included.

## Features
- Cleans and standardizes Dealer Center CSV and ROS Excel report inputs.
- Normalizes VINs, customer names, and dates to consistent formats.
- Computes key financial columns:
  - **Paid Registration** = License Transfer Fee + Reg Transfer Fee  
  - **Selling Price** = Vehicle Price + Smog Fee + Doc Fee  
  - **Sales Tax Due** = Total Tax + Smog Fee + Doc Fee  
- Maps each Vehicle VIN to the latest ROS Number from the ROS report.
- Generates two output sheets in a single Excel file:
  - **DMV Tax Remittment Table**
  - **cdtfa**
- Applies conditional formatting: highlights non-CA sales in red.

## Input Files
The script expects files downloaded from **Dealer Center**:
1. `deal report.csv` — Dealer Center transaction data export.  
2. `ROS report.xls` — ROS report containing VIN, ROS Number, and Sale Date.

## Output
- `cdtfa_updated.xlsx` containing:
  - DMV Tax Remittment Table
  - CDTFA sheet with ROS Number mapping and non-CA highlights

## Requirements
- pandas
- openpyxl
- xlsxwriter
- xlrd (for `.xls` file support)


## Usage
1. Place `deal report.csv` and `ROS report.xls` in the `cdtfa_python` folder.  
2. Run the script:
   ```bash
   python cdtfa.py
   ```
3. The processed file will be saved as:
   ```
   cdtfa_updated.xlsx
   ```
