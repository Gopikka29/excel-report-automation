# Excel Reporting Automation Script

This project automates cleaning, merging, and generating weekly Excel reports using Python.

## Features
- Clean raw data
- Combine multiple Excel files into one structured output
- Apply formulas and basic formatting
- Create summary sheets and a bar chart
- Save final automated report

## Tech Stack
- Python 3.9+
- pandas
- openpyxl

## How to run (local)
1. Create a virtual environment:
   ```bash
   python -m venv venv
   source venv/bin/activate     # macOS/Linux
   venv\Scripts\activate      # Windows
   ```
2. Install requirements:
   ```bash
   pip install -r requirements.txt
   ```
3. Place your raw Excel file named `raw_data.xlsx` in the project folder (a sample is included).
4. Run:
   ```bash
   python automate_report.py
   ```
5. Output file: `Final_Report.xlsx`

## What to push to GitHub
- automate_report.py
- requirements.txt
- README.md
- sample `raw_data.xlsx`