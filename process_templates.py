import openpyxl
import json
import re

def parse_value(value):
    """
    Converts various string/numeric formats into a float.
    Handles percentages (e.g., '12,5%') and Brazilian numeric formats (e.g., '1.234,56').
    """
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    
    val_str = str(value).strip()
    
    # Handle percentage strings
    if val_str.endswith('%'):
        val_num = val_str[:-1].replace('.', '').replace(',', '.')
        try:
            return float(val_num) / 100
        except ValueError:
            return None
    else:
        # Handle comma as decimal separator
        val_num = val_str.replace('.', '').replace(',', '.')
        try:
            return float(val_num)
        except ValueError:
            return None

def parse_selic_value(value):
    """Converts a raw rate to a monthly multiplier (e.g., 0.5% -> 1.005)."""
    v = parse_value(value)
    if v is not None:
        return round(1 + v, 4)
    return None

def is_valid_year(value):
    """Validates if the input is a four-digit year within a reasonable range."""
    if value is None:
        return False
    val_str = str(value).strip()
    if re.match(r'^\d{4}$', val_str):
        year = int(val_str)
        return 1964 <= year <= 2099
    return False

def extract_table(ws, start_row, end_row, year_col, months, converter_func):
    """
    Extracts a 2D data structure (year -> month -> value) from a worksheet.
    Iterates through rows, validates the year, and applies the converter function.
    """
    table = {}

    for row_idx in range(start_row, end_row + 1):
        year_cell = ws.cell(row=row_idx, column=year_col).value
        if not is_valid_year(year_cell):
            continue
        year = str(year_cell).strip()
        table[year] = {}

        for i, month in enumerate(months):
            val_cell = ws.cell(row=row_idx, column=year_col + 1 + i).value
            val_float = converter_func(val_cell)
            if val_float is not None:
                table[year][month] = val_float

    return table

def main():
    input_file = 'input_data.xlsx' 
    wb = openpyxl.load_workbook(input_file, data_only=True)
    ws = wb.active

    months = ["January", "February", "March", "April", "May", "June",
              "July", "August", "September", "October", "November", "December"]

    # Define row ranges for different data tables within the same sheet
    ipca_start_row = 7
    ipca_end_row = 65
    selic_start_row = 68
    selic_end_row = 73
    year_col = 1

    # Extract and process the data
    ipca_data = extract_table(ws, ipca_start_row, ipca_end_row, year_col, months, parse_value)
    selic_data = extract_table(ws, selic_start_row, selic_end_row, year_col, months, parse_selic_value)

    result = {
        "IPCA": ipca_data,
        "Selic": selic_data
    }

    # Export to JSON for downstream consumption
    with open('output_data.json', 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"JSON generated successfully! IPCA years: {len(ipca_data)} | Selic years: {len(selic_data)}")

if __name__ == "__main__":
    main()
