# ============================================================
# LARGE CSV SPLITTER
# ============================================================
# PURPOSE
# - Read a large CSV incrementally in chunks instead of loading the entire file into memory.
# - Write the first output file using FIRST_CHUNK_SIZE rows, then write remaining output files using ROWS_PER_FILE rows per file.
# - Preserve CSV columns and values while splitting.
#
# INPUT
# - INPUT_FILE: full path to the source CSV. Edit this value in the CONFIGURATION section.
# - FIRST_CHUNK_SIZE and ROWS_PER_FILE: number of rows in the first and subsequent output files.
#
# OUTPUT
# - OUTPUT_FOLDER: destination folder. Edit this value in the CONFIGURATION section.
# - Files are named from the source filename with sequential suffixes, for example transactions_01.csv, transactions_02.csv.
#
# HOW TO USE
# 1. Install pandas.
# 2. Edit INPUT_FILE, OUTPUT_FOLDER, FIRST_CHUNK_SIZE and ROWS_PER_FILE.
# 3. Run the script and verify output file counts and row totals.
#
# IMPORTANT NOTES
# - Current defaults point to D:/Projects/zara/01_data/cleaned/transactions.csv and D:/Projects/zara/01_data/transformed/transactions_1.
# - The script does not split by columns or business categories; it splits by row count.
# ============================================================

import pandas as pd
import os

# ==========================================
# CONFIGURATION
# ==========================================

# EDIT: Full path of the large source CSV.
INPUT_FILE = r"D:/Projects/zara/01_data/cleaned/transactions.csv"

# EDIT: Folder where split CSV files will be saved.
OUTPUT_FOLDER = r"D:/Projects/zara/01_data/transformed/transactions_1"

FIRST_CHUNK_SIZE = 50000
ROWS_PER_FILE = 800000

# Automatically extract original file name
FILE_NAME = os.path.splitext(
    os.path.basename(INPUT_FILE)
)[0]

# ==========================================
# CREATE OUTPUT FOLDER
# ==========================================

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# ==========================================
# READ CSV IN CHUNKS
# ==========================================

file_count = 0
total_rows = 0

reader = pd.read_csv(
    INPUT_FILE,
    chunksize=ROWS_PER_FILE,
    low_memory=False
)

# ==========================================
# FIRST FILE: 50,000 ROWS
# ==========================================

first_chunk = reader.get_chunk(FIRST_CHUNK_SIZE)

file_count += 1
total_rows += len(first_chunk)

output_file = os.path.join(
    OUTPUT_FOLDER,
    f"{FILE_NAME}_{file_count:02d}.csv"
)

first_chunk.to_csv(
    output_file,
    index=False,
    encoding="utf-8-sig"
)

print(
    f"Created: {FILE_NAME}_{file_count:02d}.csv "
    f"| Rows: {len(first_chunk):,}"
)

# ==========================================
# REMAINING FILES: 500,000 ROWS EACH
# ==========================================

for chunk in reader:

    file_count += 1
    total_rows += len(chunk)

    output_file = os.path.join(
        OUTPUT_FOLDER,
        f"{FILE_NAME}_{file_count:02d}.csv"
    )

    chunk.to_csv(
        output_file,
        index=False,
        encoding="utf-8-sig"
    )

    print(
        f"Created: {FILE_NAME}_{file_count:02d}.csv "
        f"| Rows: {len(chunk):,}"
    )

# ==========================================
# FINAL SUMMARY
# ==========================================

print("\n========== PROCESS COMPLETED ==========")
print(f"Input File           : {FILE_NAME}.csv")
print(f"Total Rows Processed : {total_rows:,}")
print(f"Total Files Created  : {file_count}")
print(f"First File Rows      : {FIRST_CHUNK_SIZE:,}")
print(f"Remaining File Rows  : {ROWS_PER_FILE:,}")
print(f"Output Folder        : {OUTPUT_FOLDER}")
