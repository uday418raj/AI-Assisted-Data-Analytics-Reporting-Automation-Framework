# ============================================================
# PYTHON TO MYSQL CSV BATCH UPLOADER
# ============================================================
# PURPOSE
# - Upload a CSV file into an existing MySQL table using Python batch inserts; it does not use LOAD DATA LOCAL INFILE.
# - Read CSV rows incrementally and insert them with executemany() to limit memory usage.
# - Check CSV headers against target table columns and ask for confirmation before appending rows.
#
# INPUT
# - All connection and file details are entered at runtime: CSV full path, MySQL host, port, username, password, database, target table and batch size.
# - The target database and table must already exist; CSV header names must match the target table column names.
#
# OUTPUT
# - Appends rows to the selected existing MySQL table.
# - Prints batch progress and final inserted-row/batch summary in the console; no separate output report file is configured.
#
# HOW TO USE
# 1. Install mysql-connector-python.
# 2. Create the target database/table first and confirm column names and compatible data types.
# 3. Run the script and enter the requested CSV path and MySQL connection details.
# 4. Set a suitable batch size (default 10000), review the append confirmation and allow the upload to complete.
#
# IMPORTANT NOTES
# - This is an append uploader, not an automatic deduplication or upsert tool. It does not independently prevent duplicate business records.
# - If a batch fails after earlier batches were committed, those earlier batches may remain in MySQL. Check the target table before retrying.
# ============================================================

from __future__ import annotations
import csv
import getpass
import os
import sys
import time
from pathlib import Path
from typing import Iterable

try:
    import mysql.connector
    from mysql.connector import Error
except ImportError:
    print("Missing dependency. Install it with: pip install mysql-connector-python")
    raise SystemExit(1)


DEFAULT_BATCH_SIZE = 10000


def prompt_non_empty(label: str, default: str | None = None) -> str:
    suffix = f" [{default}]" if default else ""
    while True:
        value = input(f"{label}{suffix}: ").strip()
        if value:
            return value
        if default:
            return default
        print("This field cannot be empty.")


def quote_identifier(identifier: str) -> str:
    """Safely quote a MySQL database/table/column identifier."""
    if not identifier or "\x00" in identifier:
        raise ValueError("Invalid empty or null-byte identifier.")
    return "`" + identifier.replace("`", "``") + "`"


def resolve_csv_path(raw_path: str) -> Path:
    path = Path(raw_path.strip().strip('"')).expanduser()
    if not path.is_file():
        raise FileNotFoundError(f"CSV file not found: {path}")
    if path.suffix.lower() != ".csv":
        raise ValueError("Selected file must have a .csv extension.")
    return path.resolve()


def read_csv_header(csv_path: Path, encoding: str, delimiter: str) -> list[str]:
    with csv_path.open("r", encoding=encoding, newline="") as file:
        reader = csv.reader(file, delimiter=delimiter, quotechar='"', doublequote=True)
        try:
            header = next(reader)
        except StopIteration:
            raise ValueError("CSV file is empty.")

    header = [name.strip() for name in header]
    if not header or any(not name for name in header):
        raise ValueError("CSV contains an empty column name in its header.")
    if len(set(header)) != len(header):
        raise ValueError("CSV contains duplicate column names in its header.")
    return header


def get_table_columns(cursor, database: str, table: str) -> list[str]:
    sql = f"SHOW COLUMNS FROM {quote_identifier(database)}.{quote_identifier(table)}"
    cursor.execute(sql)
    return [row[0] for row in cursor.fetchall()]


def validate_columns(csv_columns: list[str], table_columns: list[str]) -> None:
    missing = [column for column in csv_columns if column not in table_columns]
    if missing:
        raise ValueError(
            "CSV columns not found in target MySQL table: " + ", ".join(missing)
        )
    if not csv_columns:
        raise ValueError("No CSV columns were found.")


def iter_csv_batches(
    csv_path: Path,
    encoding: str,
    delimiter: str,
    expected_header: list[str],
    batch_size: int,
) -> Iterable[list[tuple[str | None, ...]]]:
    with csv_path.open("r", encoding=encoding, newline="") as file:
        reader = csv.DictReader(
            file,
            delimiter=delimiter,
            quotechar='"',
            doublequote=True,
        )
        actual_header = [name.strip() for name in (reader.fieldnames or [])]
        if actual_header != expected_header:
            raise ValueError("CSV header changed between validation and loading.")

        batch: list[tuple[str | None, ...]] = []
        for line_number, row in enumerate(reader, start=2):
            if None in row:
                raise ValueError(
                    f"CSV row {line_number} has more fields than the header. "
                    "Check delimiter/quotation marks."
                )
            values = []
            for column in expected_header:
                value = row.get(column)
                # Only truly empty CSV cells become SQL NULL. Literal text such
                # as None, NA, nan and NULL is kept as text.
                values.append(None if value == "" else value)
            batch.append(tuple(values))
            if len(batch) >= batch_size:
                yield batch
                batch = []
        if batch:
            yield batch


def main() -> int:
    print("=" * 68)
    print("PYTHON → MYSQL CSV UPLOADER (BATCH INSERT)")
    print("No LOAD DATA LOCAL INFILE is used.")
    print("=" * 68)

    host = prompt_non_empty("MySQL host", "localhost")
    port_text = prompt_non_empty("MySQL port", "3306")
    user = prompt_non_empty("MySQL username", "root")
    password = getpass.getpass("MySQL password (input hidden): ")
    database = prompt_non_empty("Target database name")
    table = prompt_non_empty("Existing target table name")
    csv_path = resolve_csv_path(prompt_non_empty("Full path of CSV file"))
    encoding = prompt_non_empty("CSV encoding", "utf-8-sig")
    delimiter_text = prompt_non_empty("CSV delimiter (comma = ,)", ",")
    if len(delimiter_text) != 1:
        raise ValueError("Delimiter must be exactly one character.")
    delimiter = delimiter_text
    batch_text = prompt_non_empty("Rows per batch", str(DEFAULT_BATCH_SIZE))
    batch_size = int(batch_text)
    if batch_size < 1:
        raise ValueError("Batch size must be a positive integer.")

    csv_columns = read_csv_header(csv_path, encoding, delimiter)

    print("\nCSV columns:")
    print(", ".join(csv_columns))
    print(f"\nTarget: {database}.{table}")
    print(f"File:   {csv_path}")
    confirm = input("\nAppend these CSV rows to the existing table? (yes/no): ").strip().lower()
    if confirm not in {"yes", "y"}:
        print("Cancelled. No data was inserted.")
        return 0

    connection = None
    started = time.time()
    inserted = 0
    batch_number = 0

    try:
        connection = mysql.connector.connect(
            host=host,
            port=int(port_text),
            user=user,
            password=password,
            database=database,
            autocommit=False,
            connection_timeout=20,
        )
        cursor = connection.cursor()

        table_columns = get_table_columns(cursor, database, table)
        validate_columns(csv_columns, table_columns)

        quoted_columns = ", ".join(quote_identifier(c) for c in csv_columns)
        placeholders = ", ".join(["%s"] * len(csv_columns))
        insert_sql = (
            f"INSERT INTO {quote_identifier(database)}.{quote_identifier(table)} "
            f"({quoted_columns}) VALUES ({placeholders})"
        )

        print("\nStarting batch upload...")
        for batch in iter_csv_batches(
            csv_path, encoding, delimiter, csv_columns, batch_size
        ):
            cursor.executemany(insert_sql, batch)
            connection.commit()
            inserted += cursor.rowcount if cursor.rowcount >= 0 else len(batch)
            batch_number += 1
            print(
                f"Batch {batch_number}: submitted {len(batch):,} rows | "
                f"reported inserted: {inserted:,}"
            )

        elapsed = time.time() - started
        print("\nUPLOAD COMPLETED")
        print(f"Target table       : {database}.{table}")
        print(f"Rows reported      : {inserted:,}")
        print(f"Batches            : {batch_number:,}")
        print(f"Elapsed time       : {elapsed:.2f} seconds")
        print("\nNote: This is append-only. Existing rows are not updated or deleted.")
        print("MySQL primary/unique-key constraints still apply; duplicate-key errors are not silently ignored.")
        return 0

    except (Error, OSError, ValueError) as exc:
        if connection is not None:
            try:
                connection.rollback()
            except Error:
                pass
        print(f"\nUPLOAD FAILED: {exc}", file=sys.stderr)
        print(
            "Previously committed batches, if any, remain in MySQL. "
            "Check the target table before rerunning to avoid duplicate inserts.",
            file=sys.stderr,
        )
        return 1
    finally:
        if connection is not None and connection.is_connected():
            connection.close()


if __name__ == "__main__":
    raise SystemExit(main())
