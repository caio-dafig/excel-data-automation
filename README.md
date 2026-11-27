# Excel Data Automation & Validation Sample

This repository contains a Python script developed to demonstrate programmatic processing of Excel-based systems.

## Features
*   **Robust Data Parsing:** Handles localized numeric formats (e.g., Brazilian currency formatting) and percentage strings.
*   **Validation Rules:** Uses regex to validate year inputs and ensures data integrity.
*   **Automated Transformation:** Converts raw Excel data into a clean, structured JSON format.
*   **Reproducible Output:** The JSON output is designed to be consumed by downstream applications (e.g., JavaScript front-ends for automated proposals).

## Use Case
This script was originally built to extract historical economic data from a complex, non-standardized Excel spreadsheet and transform it into a structured format for automated financial proposals. The logic is directly applicable to processing Multi-Year Dynamic Templates (MYDTs) for statistical surveys.

## How to Run
1. Install dependencies: `pip install openpyxl`
2. Place your Excel file named `input_data.xlsx` in the same directory.
3. Run: `python process_templates.py`
