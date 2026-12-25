# ============================================================
# EXCEL WORKBOOK TO CSV CONVERSION
# ============================================================
# PURPOSE
# - Read one Excel workbook and process every worksheet.
# - Export each worksheet as a separate CSV file using normalized worksheet-based filenames.
# - Avoid overwriting duplicate filenames and preserve the source workbook.
# - This is a format-conversion step only; it does not clean or transform cell values.
#
# INPUT
# - INPUT_EXCEL_FILE: full path to the source .xlsx/.xls workbook. Edit this path in Section 1. CONFIGURATION.
#
# OUTPUT
# - OUTPUT_FOLDER: destination folder for the worksheet CSV files. Edit this path in Section 1. CONFIGURATION.
# - One CSV file is created per worksheet.
#
# HOW TO USE
# 1. Install pandas and the Excel reader dependency used by your workbook (typically openpyxl for .xlsx).
# 2. Edit INPUT_EXCEL_FILE and OUTPUT_FOLDER.
# 3. Run the script and verify that the expected CSV files were created.
#
# IMPORTANT NOTES
# - Current defaults point to D:/Projects/movies/01_data/power_query_transformation.xlsx and D:/Projects/movies/01_data/transformed.
# - The original Excel workbook remains unchanged.
# ============================================================


import re
import csv
from pathlib import Path
from datetime import datetime, date, time
from openpyxl import load_workbook


# ============================================================
# SETTINGS
# ============================================================

# EDIT: Full path of the transformed Excel workbook.
INPUT_EXCEL_FILE = Path(r"D:/Projects/movies/01_data/power_query_transformation.xlsx")

# EDIT: Folder where one CSV per worksheet will be written.
OUTPUT_FOLDER = Path(r"D:/Projects/movies/01_data/transformed")


# ============================================================
# SNAKE CASE
# ============================================================

def to_snake_case(name: str) -> str:
    """Convert worksheet name to snake_case without changing dataset values."""
    
    name = str(name).strip()
    name = re.sub(r"([a-z0-9])([A-Z])", r"\1_\2", name)
    name = re.sub(r"[^A-Za-z0-9]+", "_", name)
    name = re.sub(r"_+", "_", name)
    name = name.strip("_")
    
    return name.lower()


# ============================================================
# SAFE EXCEL → CSV CONVERSION
# ============================================================

def excel_to_csv(input_file: Path, output_folder: Path):
    """
    Convert every worksheet in an Excel workbook
    into a separate CSV file.

    Important:
    - Does NOT clean data.
    - Does NOT modify values.
    - Does NOT remove rows or columns.
    - Does NOT fill missing values.
    - Does NOT change column names.
    - Does NOT modify the original Excel file.
    - One worksheet = one CSV file.
    """

    if not input_file.exists():
        raise FileNotFoundError(
            f"Excel file not found: {input_file}"
        )

    output_folder.mkdir(
        parents=True,
        exist_ok=True
    )

    # Read workbook without modifying it.
    workbook = load_workbook(
        filename=input_file,
        read_only=True,
        data_only=False
    )

    print("=" * 70)
    print("EXCEL → CSV CONVERSION")
    print("=" * 70)

    print(f"Input file : {input_file}")
    print(f"Worksheets : {len(workbook.sheetnames)}")
    print(f"Output     : {output_folder}")
    print()

    created_files = []

    # ========================================================
    # PROCESS EACH WORKSHEET
    # ========================================================

    for worksheet_name in workbook.sheetnames:

        worksheet = workbook[worksheet_name]

        # Convert worksheet name to snake_case.
        csv_name = to_snake_case(worksheet_name)

        # Add .csv extension.
        output_file = output_folder / f"{csv_name}.csv"

        # Prevent accidental overwrite when two worksheet names
        # become identical after snake_case conversion.
        if output_file.exists():
            counter = 2

            while True:
                alternative_file = (
                    output_folder / f"{csv_name}_{counter}.csv"
                )

                if not alternative_file.exists():
                    output_file = alternative_file
                    break

                counter += 1

        print(f"Converting: {worksheet_name}")
        print(f"Saving as : {output_file.name}")

        # ====================================================
        # WRITE CSV
        # ====================================================

        with open(
            output_file,
            mode="w",
            newline="",
            encoding="utf-8-sig"
        ) as csv_file:

            writer = csv.writer(
                csv_file,
                quoting=csv.QUOTE_MINIMAL
            )

            for row in worksheet.iter_rows(
                values_only=True
            ):
                formatted_row = []

                for value in row:
                
                    if isinstance(value, datetime):
                        if value.time() == time(0, 0):
                            value = value.strftime("%Y-%m-%d")
                        else:
                            value = value.strftime("%Y-%m-%d %H:%M:%S")
                
                    elif isinstance(value, date):
                        value = value.strftime("%Y-%m-%d")
                
                    formatted_row.append(value)
                
                writer.writerow(formatted_row)

        created_files.append(output_file)

        print("Completed")
        print()

    workbook.close()

    # ========================================================
    # SUMMARY
    # ========================================================

    print("=" * 70)
    print("CONVERSION COMPLETED")
    print("=" * 70)

    print(f"Worksheets converted : {len(created_files)}")
    print(f"CSV files created    : {len(created_files)}")
    print(f"Output folder        : {output_folder}")
    print()

    for file in created_files:
        print(f" - {file.name}")

    print()
    print("Original Excel file was not modified.")
    print("No data cleaning or transformation was performed.")
    print("No rows or columns were intentionally removed.")
    print("No missing values were filled.")


# ============================================================
# MAIN
# ============================================================

if __name__ == "__main__":
    excel_to_csv(
        input_file=INPUT_EXCEL_FILE,
        output_folder=OUTPUT_FOLDER
    )
