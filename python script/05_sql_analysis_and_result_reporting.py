# ============================================================
# UNIVERSAL SQL ANALYSIS + RESULTS REPORTING
# ============================================================
# PURPOSE
# - Connect to MySQL and locate SQL analysis files matching the configured filename pattern.
# - Split SQL statements while respecting quoted strings and comments.
# - Execute only read-only SELECT and WITH...SELECT statements; reject DDL/DML statements.
# - Capture query results and execution status, then export query results and execution logs.
#
# INPUT
# - PROJECT_ROOT: project root. Edit this path in Section 1. CONFIGURATION.
# - SQL_INPUT_DIR: folder containing SQL analysis files; current pattern is 06_business_queries*.sql.
# - BUSINESS_QUESTIONS_FILE: workbook containing the Business_Questions sheet and BQ ID column.
# - DB_CONFIG: host, user, database and port. Password is requested securely at runtime.
#
# OUTPUT
# - 05_excel/reports/07_query_results.xlsx.
# - 05_excel/logs/sql_analysis_log.csv.
#
# HOW TO USE
# 1. Install mysql-connector-python, pandas and openpyxl.
# 2. Ensure MySQL is running and the target database exists.
# 3. Edit PROJECT_ROOT and DB_CONFIG (or set MYSQL_HOST, MYSQL_USER, MYSQL_DATABASE and MYSQL_PORT environment variables).
# 4. Place approved analysis SQL files in SQL_INPUT_DIR and the required Business Questions workbook at BUSINESS_QUESTIONS_FILE.
# 5. Run the script and review query status and exported results.
#
# IMPORTANT NOTES
# - Current PROJECT_ROOT is D:/Projects/movies and default database is movies.
# - Use a MySQL account with SELECT-only permissions. QUERY_TIMEOUT_MS defaults to 30000.
# ============================================================

import os
import re
import time
import logging
import getpass
import hashlib
import math
from datetime import datetime
from pathlib import Path

import pandas as pd
import mysql.connector
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# 1. CONFIGURATION (PROJECT-AGNOSTIC)
# ============================================================

# Original project paths are intentionally preserved as requested.
# For another dataset/project, place its SQL file in this same input folder and
# point MYSQL_DATABASE to the corresponding database.
# EDIT: Project root containing 03_mysql and 05_excel.
PROJECT_ROOT = Path(r"D:/Projects/movies")
SQL_INPUT_DIR = PROJECT_ROOT / "03_mysql"
SQL_FILE_PATTERN = "06_business_queries*.sql"
BUSINESS_QUESTIONS_FILE = PROJECT_ROOT / "05_excel" /"reports"/ "05_business_questions.xlsx"
EDA_REPORT_DIR = PROJECT_ROOT / "05_excel"
REPORTS_DIR = EDA_REPORT_DIR / "reports"
LOGS_DIR = EDA_REPORT_DIR / "logs"
RESULTS_FILE = REPORTS_DIR / "07_query_results.xlsx"
EXECUTION_LOG_FILE = LOGS_DIR / "sql_analysis_log.csv"

# Database identity can change per project; file/report paths do not.
DB_CONFIG = {
    "host": os.getenv("MYSQL_HOST", "localhost"),
    "user": os.getenv("MYSQL_USER", "root"),
    # EDIT: Set MYSQL_DATABASE or change this default database name.
    "database": os.getenv("MYSQL_DATABASE", "movies"),
    "port": int(os.getenv("MYSQL_PORT", "3306")),
}

QUERY_TIMEOUT_MS = int(os.getenv("QUERY_TIMEOUT_MS", "30000"))
SQL_EXTENSIONS = (".sql",)

# ============================================================
# 2. LOGGING
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)
logger = logging.getLogger("universal_sql_pipeline")


# ============================================================
# 3. INPUT / OUTPUT PATH SETUP
# ============================================================

def configure_output_paths():
    """Create report and log folders under the Final EDA output root."""
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    return EDA_REPORT_DIR


# ============================================================
# 4. READ BUSINESS QUESTIONS
# ============================================================

def load_business_questions(file_path):
    """Load the mandatory Business_Questions sheet; fail fast on any issue."""
    if file_path is None or not Path(file_path).is_file():
        raise FileNotFoundError(
            "Mandatory Business Questions workbook not found: %s" % file_path
        )

    extension = Path(file_path).suffix.lower()
    if extension not in (".xlsx", ".xls", ".xlsm"):
        raise ValueError(
            "Business Questions input must be an Excel workbook (.xlsx/.xls/.xlsm). "
            "Received: %s" % extension
        )

    try:
        excel_file = pd.ExcelFile(file_path)
        sheet_lookup = {
            str(sheet).strip().casefold(): sheet
            for sheet in excel_file.sheet_names
        }
        selected_sheet = sheet_lookup.get("business_questions")
        if selected_sheet is None:
            raise ValueError(
                "Required sheet 'Business_Questions' not found. "
                "Available sheets: %s" % excel_file.sheet_names
            )

        df = pd.read_excel(file_path, sheet_name=selected_sheet)
        if df.empty:
            raise ValueError("Required sheet 'Business_Questions' is empty.")

        normalized_columns = {
            re.sub(r"\\s+", " ", str(column).strip()).casefold()
            for column in df.columns
        }
        if "bq id" not in normalized_columns:
            raise ValueError(
                "Required column 'BQ ID' is missing from Business_Questions."
            )

        logger.info(
            "Business Questions loaded: %d rows from sheet '%s'.",
            len(df), selected_sheet
        )
        return df
    except Exception as exc:
        logger.exception("Business Questions pre-flight failed.")
        raise RuntimeError(
            "Pre-flight failed while reading Business Questions workbook: %s" % exc
        ) from exc


# ============================================================
# 5. LOAD SQL FILES
# ============================================================

def load_sql_files(folder_path):
    """Load SQL files matching the preserved project input pattern."""
    folder_path = Path(folder_path)
    if not folder_path.is_dir():
        raise NotADirectoryError("SQL input folder not found: %s" % folder_path)

    paths = sorted(
        p for p in folder_path.rglob(SQL_FILE_PATTERN)
        if p.is_file() and p.suffix.lower() in SQL_EXTENSIONS
    )

    if not paths:
        raise FileNotFoundError(
            "No SQL files matching '%s' found in %s" % (SQL_FILE_PATTERN, folder_path)
        )

    loaded = []
    for path in paths:
        # Never ingest files located inside the report output tree.
        try:
            path.resolve().relative_to(EDA_REPORT_DIR.resolve())
            continue
        except ValueError:
            pass

        with path.open("r", encoding="utf-8-sig") as f:
            sql_text = f.read()
        if sql_text.strip():
            loaded.append((str(path), sql_text))
            logger.info("Loaded SQL file: %s", path)
        else:
            logger.warning("Skipping empty SQL file: %s", path)

    if not loaded:
        raise ValueError("All matching SQL files are empty or excluded.")
    return loaded


# ============================================================
# 6. SQL LEXER / STATEMENT SPLITTER
# ============================================================

def split_sql_statements(sql_text):
    """Split on semicolons outside quoted strings and comments.

    Leading comments are retained with each statement so BQ/Q metadata can
    be extracted before comments are removed for execution.
    Supports: single/double quoted strings, backticks, -- comments, # comments,
    and /* block comments */. Does not implement custom DELIMITER routines.
    """
    statements = []
    buffer = []
    i = 0
    n = len(sql_text)
    quote = None

    while i < n:
        ch = sql_text[i]
        nxt = sql_text[i + 1] if i + 1 < n else ""

        if quote:
            buffer.append(ch)
            if ch == "\\" and i + 1 < n:
                buffer.append(sql_text[i + 1])
                i += 2
                continue
            if ch == quote:
                # SQL doubled quote escaping: '' or ""
                if i + 1 < n and sql_text[i + 1] == quote and quote != "`":
                    buffer.append(sql_text[i + 1])
                    i += 2
                    continue
                quote = None
            i += 1
            continue

        if ch in ("'", '"', "`"):
            quote = ch
            buffer.append(ch)
            i += 1
            continue

        if ch == "/" and nxt == "*":
            end = sql_text.find("*/", i + 2)
            if end == -1:
                buffer.append(sql_text[i:])
                i = n
            else:
                buffer.append(sql_text[i:end + 2])
                i = end + 2
            continue

        if ch == "#":
            end = sql_text.find("\n", i)
            if end == -1:
                buffer.append(sql_text[i:])
                i = n
            else:
                buffer.append(sql_text[i:end + 1])
                i = end + 1
            continue

        if ch == "-" and nxt == "-" and (i + 2 == n or sql_text[i + 2].isspace()):
            end = sql_text.find("\n", i)
            if end == -1:
                buffer.append(sql_text[i:])
                i = n
            else:
                buffer.append(sql_text[i:end + 1])
                i = end + 1
            continue

        if ch == ";":
            statement = "".join(buffer).strip()
            if statement:
                statements.append(statement)
            buffer = []
            i += 1
            continue

        buffer.append(ch)
        i += 1

    tail = "".join(buffer).strip()
    if tail:
        statements.append(tail)
    return statements


def strip_sql_comments(sql_text):
    """Remove SQL comments without damaging comment-like text in strings."""
    out = []
    i = 0
    n = len(sql_text)
    quote = None

    while i < n:
        ch = sql_text[i]
        nxt = sql_text[i + 1] if i + 1 < n else ""

        if quote:
            out.append(ch)
            if ch == "\\" and i + 1 < n:
                out.append(sql_text[i + 1])
                i += 2
                continue
            if ch == quote:
                if i + 1 < n and sql_text[i + 1] == quote and quote != "`":
                    out.append(sql_text[i + 1])
                    i += 2
                    continue
                quote = None
            i += 1
            continue

        if ch in ("'", '"', "`"):
            quote = ch
            out.append(ch)
            i += 1
            continue

        if ch == "/" and nxt == "*":
            end = sql_text.find("*/", i + 2)
            i = n if end == -1 else end + 2
            out.append(" ")
            continue

        if ch == "#" or (
            ch == "-" and nxt == "-" and
            (i + 2 == n or sql_text[i + 2].isspace())
        ):
            end = sql_text.find("\n", i)
            i = n if end == -1 else end
            out.append(" ")
            continue

        out.append(ch)
        i += 1

    return "".join(out).strip()


def extract_comment_header(raw_statement):
    """Return leading SQL comments only; ignore metadata-like text in SQL literals."""
    lines = []
    i = 0
    n = len(raw_statement)
    while i < n:
        while i < n and raw_statement[i].isspace():
            i += 1
        if i >= n:
            break
        if raw_statement.startswith("--", i) or raw_statement[i] == "#":
            end = raw_statement.find("\n", i)
            if end == -1:
                end = n
            line = raw_statement[i:end]
            lines.append(re.sub(r"^\s*(?:--|#)\s?", "", line).strip())
            i = end + 1
            continue
        if raw_statement.startswith("/*", i):
            end = raw_statement.find("*/", i + 2)
            if end == -1:
                block = raw_statement[i + 2:]
                i = n
            else:
                block = raw_statement[i + 2:end]
                i = end + 2
            for line in block.splitlines():
                cleaned = re.sub(r"^\s*\*\s?", "", line).strip()
                if cleaned:
                    lines.append(cleaned)
            continue
        break
    return "\n".join(lines)


def extract_query_metadata(raw_statement, query_number, active_validation=None, validation_check_number=0):
    """Extract optional metadata from leading comments without requiring a schema.

    Recognizes common query IDs (SQ/QRY/QUERY/Q), BQ IDs, KPI IDs and validation
    block IDs (VC/VAL/VALIDATION/CHECK). Missing metadata is valid and receives
    a deterministic fallback query name. Metadata-looking text inside SQL code
    or string literals is deliberately ignored.
    """
    header_text = extract_comment_header(raw_statement)
    query_id_match = re.search(r"\b(SQ|QRY|QUERY|Q)[-_ ]?(\d+)\b", header_text, re.I)
    bq_match = re.search(r"\b(BQ|BUSINESS[_ -]?QUESTION)[-_ ]?(\d+)\b", header_text, re.I)
    kpi_ids = list(dict.fromkeys(
        re.sub(r"[_ ]", "-", m.group(0)).upper()
        for m in re.finditer(r"\bKPI[-_ ]?\d+\b", header_text, re.I)
    ))
    validation_match = re.search(
        r"\b(VC|VAL|VALIDATION|CHECK)[-_ ]?(\d+)\b\s*(?:\|\s*([^\r\n]+))?",
        header_text, re.I,
    )

    if validation_match:
        prefix = validation_match.group(1).upper()
        number = int(validation_match.group(2))
        validation_id = ("VC-%02d" % number) if prefix == "VC" else ("%s-%02d" % (prefix, number))
        active_validation = {
            "id": validation_id,
            "label": (validation_match.group(3) or "Validation checks").strip(" -\t*/"),
        }

    # Validation block takes precedence over any query/KPI references in its comments.
    if validation_match or (active_validation and not (query_id_match or bq_match or kpi_ids)):
        if active_validation is None:
            active_validation = {"id": "VALIDATION", "label": "Validation checks"}
        check_no = max(int(validation_check_number or 1), 1)
        validation_id = active_validation["id"]
        source_query_id = "%s-CHECK-%02d" % (validation_id, check_no)
        bq_id = ""
        label = "%s | Check %02d" % (active_validation["label"], check_no)
        query_name = "%s_Check%02d" % (re.sub(r"[^A-Za-z0-9]", "", validation_id), check_no)
        query_type = "VALIDATION"
        kpi_ids = []

    elif query_id_match or bq_match or kpi_ids:
        if query_id_match:
            prefix = query_id_match.group(1).upper()
            number = query_id_match.group(2).zfill(3)
            source_query_id = ("SQ-" if prefix in ("SQ", "QRY", "QUERY") else "Q-") + number
        else:
            source_query_id = "SQ-%03d" % query_number
        bq_id = ("BQ-%s" % bq_match.group(2).zfill(3)) if bq_match else ""

        description = ""
        for line in header_text.splitlines():
            if re.search(r"\b(?:SQ|QRY|QUERY|Q)[-_ ]?\d+\b", line, re.I):
                parts = [part.strip(" */\t") for part in line.split("|")]
                description = parts[-1][:180] if len(parts) >= 2 else ""
                break
        if not description:
            description = "Business query %s" % source_query_id
        label_parts = (["; ".join(kpi_ids)] if kpi_ids else []) + [description]
        label = " | ".join(part for part in label_parts if part)
        query_name = source_query_id
        query_type = "BUSINESS"
        validation_id = ""
        active_validation = None

    else:
        source_query_id = ""
        bq_id = ""
        label = "Unclassified query %03d (no recognized metadata)" % query_number
        validation_id = ""
        query_name = "Q%03d_Query" % query_number
        query_type = "UNCLASSIFIED"
        kpi_ids = []
        # Do not leak a validation marker into unrelated following statements.
        active_validation = None

    return {
        "Business_Question_ID": bq_id,
        "Source_Query_ID": source_query_id,
        "Query_Label": label,
        "Query_Name": query_name[:31],
        "KPI_IDs": "; ".join(kpi_ids),
        "Query_Type": query_type,
        "Validation_Check_ID": validation_id,
        "Active_Validation": active_validation,
    }

def _sql_code_tokens(sql_text):
    """Tokenize SQL code while ignoring comments, string literals and quoted identifiers."""
    clean = strip_sql_comments(sql_text)
    tokens = []
    i = 0
    n = len(clean)
    depth = 0

    while i < n:
        ch = clean[i]

        # Ignore string literals entirely.
        if ch in ("'", '"'):
            quote = ch
            i += 1
            while i < n:
                if clean[i] == "\\":
                    i += 2
                    continue
                if clean[i] == quote:
                    if i + 1 < n and clean[i + 1] == quote:
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            continue

        # Backtick identifiers are not SQL command keywords.
        if ch == "`":
            i += 1
            while i < n:
                if clean[i] == "`":
                    if i + 1 < n and clean[i + 1] == "`":
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            tokens.append(("IDENT", None, depth))
            continue

        if ch == "(":
            tokens.append(("PUNCT", ch, depth))
            depth += 1
            i += 1
            continue
        if ch == ")":
            depth = max(0, depth - 1)
            tokens.append(("PUNCT", ch, depth))
            i += 1
            continue

        if ch.isalpha() or ch == "_":
            j = i + 1
            while j < n and (clean[j].isalnum() or clean[j] in ("_", "$")):
                j += 1
            tokens.append(("WORD", clean[i:j].upper(), depth))
            i = j
            continue

        if ch == ";":
            tokens.append(("PUNCT", ";", depth))
        elif ch == ":" and i + 1 < n and clean[i + 1] == "=":
            tokens.append(("OP", ":=", depth))
            i += 1
        i += 1

    return tokens


def is_read_only_select(query):
    """Allow one SELECT or WITH...SELECT; reject write/DDL tokens at every nesting level."""
    clean = strip_sql_comments(query).strip()
    if not clean:
        return False, "Empty SQL statement."

    tokens = _sql_code_tokens(clean)

    # Only a semicolon token outside strings/comments is a statement delimiter.
    # A semicolon inside a quoted text value (e.g. 'paid; pending') is valid SQL.
    # A single optional trailing delimiter is also valid; reject only when
    # executable SQL tokens appear after a delimiter.
    semicolon_positions = [
        index for index, (token_type, value, _depth) in enumerate(tokens)
        if token_type == "PUNCT" and value == ";"
    ]
    if semicolon_positions:
        first_semicolon = semicolon_positions[0]
        if any(
            not (token_type == "PUNCT" and value == ";")
            for token_type, value, _depth in tokens[first_semicolon + 1:]
        ):
            return False, "Rejected: multiple SQL statements detected in one query block."
    words = [token for token in tokens if token[0] == "WORD"]
    if not words or words[0][1] not in ("SELECT", "WITH"):
        return False, "Rejected: only SELECT or WITH...SELECT statements are allowed."

    # Conservative deny-list: checks the full statement, including every CTE body.
    # Reserved command words used as unquoted aliases/identifiers may also be rejected.
    forbidden = {
        "INSERT": "INSERT is not allowed.",
        "UPDATE": "UPDATE is not allowed, including inside CTEs.",
        "DELETE": "DELETE is not allowed, including inside CTEs.",
        "REPLACE": "REPLACE is not allowed.",
        "CREATE": "CREATE is not allowed.",
        "ALTER": "ALTER is not allowed.",
        "DROP": "DROP is not allowed.",
        "TRUNCATE": "TRUNCATE is not allowed.",
        "RENAME": "RENAME is not allowed.",
        "GRANT": "GRANT is not allowed.",
        "REVOKE": "REVOKE is not allowed.",
        "CALL": "Stored procedure calls are not allowed.",
        "DO": "DO statements are not allowed.",
        "LOAD": "LOAD statements are not allowed.",
        "SET": "SET statements are not allowed.",
        "USE": "USE statements are not allowed.",
        "LOCK": "LOCK statements are not allowed.",
        "UNLOCK": "UNLOCK statements are not allowed.",
        "COMMIT": "COMMIT is not allowed.",
        "ROLLBACK": "ROLLBACK is not allowed.",
        "START": "START statements are not allowed.",
        "HANDLER": "HANDLER statements are not allowed.",
        "PREPARE": "Prepared statements are not allowed.",
        "EXECUTE": "Dynamic SQL execution is not allowed.",
        "DEALLOCATE": "Prepared statement deallocation is not allowed.",
    }
    for token_type, value, _depth in tokens:
        if token_type == "WORD" and value in forbidden:
            return False, "Rejected: " + forbidden[value]
        if token_type == "OP" and value == ":=":
            return False, "Rejected: SQL variable assignment is not allowed."

    if re.search(r"\bINTO\b", clean, re.I):
        return False, "Rejected: SELECT INTO is not allowed."
    if re.search(r"\bFOR\s+(UPDATE|SHARE)\b", clean, re.I):
        return False, "Rejected: locking SELECT clauses are not allowed."
    if re.search(r"\bLOCK\s+IN\s+SHARE\s+MODE\b", clean, re.I):
        return False, "Rejected: locking SELECT clauses are not allowed."

    risky_functions = (
        r"\b(GET_LOCK|RELEASE_LOCK|RELEASE_ALL_LOCKS|LOAD_FILE|SLEEP|BENCHMARK)\s*\("
    )
    if re.search(risky_functions, clean, re.I):
        return False, "Rejected: potentially side-effecting or resource-intensive function is not allowed."

    # WITH must contain a top-level SELECT after all CTE definitions.
    top_level_select = any(
        token_type == "WORD" and value == "SELECT" and depth == 0
        for token_type, value, depth in tokens
    )
    if words[0][1] == "WITH" and not top_level_select:
        return False, "Rejected: WITH statement must end in a top-level SELECT."

    return True, None


# ============================================================
# 7. MYSQL CONNECTION
# ============================================================

def create_connection(password=None):
    """Connect using UI-supplied credentials or a hidden password prompt; never log credentials."""
    if not DB_CONFIG.get("database"):
        raise ValueError("MYSQL_DATABASE is not configured. Set it in the environment or DB_CONFIG.")
    if password is None:
        password = getpass.getpass(
            "Enter MySQL password for user '%s' (input hidden): " % DB_CONFIG["user"]
        )
    try:
        connection = mysql.connector.connect(
            host=DB_CONFIG["host"],
            user=DB_CONFIG["user"],
            password=password,
            database=DB_CONFIG["database"],
            port=DB_CONFIG["port"],
            connection_timeout=15,
        )
        if not connection.is_connected():
            raise RuntimeError("MySQL connector did not establish a connection.")
        logger.info("MySQL connection successful.")
        return connection
    except mysql.connector.Error:
        logger.exception("MySQL connection failed. Check host, username, password and database.")
        raise



def validate_connection(connection):
    cursor = connection.cursor()
    try:
        cursor.execute("SELECT DATABASE(), VERSION()")
        database_name, mysql_version = cursor.fetchone()
    finally:
        cursor.close()

    logger.info("Connected database: %s | MySQL version: %s", database_name, mysql_version)
    if not str(mysql_version).startswith("8."):
        logger.warning("This pipeline is designed for MySQL 8.0+. Current version: %s", mysql_version)
    return database_name


# ============================================================
# 8. EXECUTE ONE QUERY
# ============================================================

def execute_query(connection, query):
    """Execute one SELECT; mark MySQL execution-time-limit errors as SKIPPED."""
    start_time = time.perf_counter()
    cursor = None
    try:
        cursor = connection.cursor()
        cursor.execute(query)

        if cursor.description is None:
            raise RuntimeError("Statement returned no result set; expected SELECT output.")

        rows = cursor.fetchall()
        columns = [column[0] for column in cursor.description]
        df = pd.DataFrame(rows, columns=columns)
        elapsed = time.perf_counter() - start_time
        return df, "SUCCESS", None, elapsed

    except Exception as exc:
        elapsed = time.perf_counter() - start_time

        # MySQL error 3024 = ER_QUERY_TIMEOUT (MAX_EXECUTION_TIME exceeded).
        # Return SKIPPED so the main loop can continue with the next query.
        if getattr(exc, "errno", None) == 3024:
            message = (
                "Skipped: query exceeded the configured %s-second execution limit."
                % (QUERY_TIMEOUT_MS / 1000)
            )
            logger.warning("%s", message)
            return pd.DataFrame(), "SKIPPED", message, elapsed

        return pd.DataFrame(), "FAILED", str(exc), elapsed

    finally:
        if cursor is not None:
            try:
                cursor.close()
            except Exception:
                pass


# ============================================================
# 9. SUMMARIES
# ============================================================

def create_execution_summary(records):
    columns = [
        "Query_ID", "Business_Question_ID", "Source_Query_ID", "Query_Name",
        "Query_Label", "Source_File", "Status", "Rows_Returned",
        "Columns_Returned", "Execution_Time_Seconds", "Error",
    ]
    return pd.DataFrame(records, columns=columns)


def create_quality_summary(results):
    records = []
    for result in results:
        df = result["DataFrame"]
        rows, cols = df.shape
        total_cells = rows * cols
        missing_cells = int(df.isna().sum().sum()) if total_cells else 0
        records.append({
            "Query_ID": result["Query_ID"],
            "Query_Name": result["Query_Name"],
            "Status": result["Status"],
            "Rows": rows,
            "Columns": cols,  # Retain column count even when zero rows returned.
            "Duplicate_Rows": int(df.duplicated().sum()) if rows else 0,
            "Missing_Cells": missing_cells,
            "Missing_Cell_%": round(missing_cells / total_cells * 100, 2) if total_cells else 0,
        })
    return pd.DataFrame(records)


def make_unique_sheet_name(name, used_names):
    """Excel sheet names are limited to 31 chars and must be unique."""
    base = re.sub(r"[\\/*?:\[\]]", "_", str(name)).strip("'") or "Query"
    base = base[:31]
    candidate = base
    counter = 1
    while candidate.lower() in used_names:
        suffix = "_%d" % counter
        candidate = base[:31 - len(suffix)] + suffix
        counter += 1
    used_names.add(candidate.lower())
    return candidate


# ============================================================
# 10. EXPORT EXCEL AND LOG
# ============================================================

def autofit_worksheet(worksheet):
    """Apply practical column widths, wrapped text and estimated row heights."""
    column_widths = {}

    for column_cells in worksheet.columns:
        column_index = column_cells[0].column
        letter = get_column_letter(column_index)
        max_length = 0

        for cell in column_cells:
            if cell.value is not None:
                text_value = str(cell.value)
                longest_line = max((len(line) for line in text_value.splitlines()), default=0)
                max_length = max(max_length, longest_line)

        width = min(max(max_length + 3, 12), 60)
        worksheet.column_dimensions[letter].width = width
        column_widths[column_index] = width

    for row in worksheet.iter_rows():
        max_visual_lines = 1
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if cell.value is None:
                continue

            width = max(column_widths.get(cell.column, 12) - 2, 1)
            explicit_lines = str(cell.value).splitlines() or [""]
            visual_lines = sum(max(1, math.ceil(len(line) / width)) for line in explicit_lines)
            max_visual_lines = max(max_visual_lines, visual_lines)

        worksheet.row_dimensions[row[0].row].height = min(max(18, max_visual_lines * 15), 120)

    if worksheet.max_row >= 1:
        worksheet.freeze_panes = "A2"
    if worksheet.max_row > 1 and worksheet.max_column > 0:
        worksheet.auto_filter.ref = worksheet.dimensions


def export_results_to_excel(results, execution_summary, quality_summary, business_questions):
    used_names = {"execution_summary", "result_quality", "business_questions"}

    with pd.ExcelWriter(str(RESULTS_FILE), engine="openpyxl") as writer:
        execution_summary.to_excel(writer, sheet_name="Execution_Summary", index=False)
        quality_summary.to_excel(writer, sheet_name="Result_Quality", index=False)

        if not business_questions.empty:
            business_questions.to_excel(writer, sheet_name="Business_Questions", index=False)

        for result in results:
            sheet_name = make_unique_sheet_name(result["Query_Name"], used_names)
            df = result["DataFrame"]

            if result["Status"] == "REJECTED":
                export_df = pd.DataFrame({"Execution_Status": ["REJECTED"], "Reason": [result["Error"]]})
            elif result["Status"] in ("FAILED", "SKIPPED"):
                export_df = pd.DataFrame({"Execution_Status": [result["Status"]], "Error": [result["Error"]]})
            elif df.empty:
                export_df = pd.DataFrame(columns=df.columns)
                if len(export_df.columns) == 0:
                    export_df = pd.DataFrame({"Message": ["Query succeeded but returned zero rows."]})
            else:
                export_df = df

            export_df.to_excel(writer, sheet_name=sheet_name, index=False)

        # Auto-fit every generated worksheet, including summaries and query results.
        for worksheet in writer.book.worksheets:
            autofit_worksheet(worksheet)

    logger.info("Results workbook saved: %s", RESULTS_FILE)


def export_execution_log(execution_summary):
    execution_summary.to_csv(str(EXECUTION_LOG_FILE), index=False, encoding="utf-8-sig")
    logger.info("Execution log saved: %s", EXECUTION_LOG_FILE)


# ============================================================
# 11. MAIN PIPELINE
# ============================================================

def run_preflight_checks():
    """Validate every mandatory input before connecting to MySQL or creating outputs."""
    problems = []

    if not SQL_INPUT_DIR.is_dir():
        problems.append("SQL input folder missing: %s" % SQL_INPUT_DIR)

    if not BUSINESS_QUESTIONS_FILE.is_file():
        problems.append("Mandatory workbook missing: %s" % BUSINESS_QUESTIONS_FILE)

    if not problems:
        try:
            load_business_questions(BUSINESS_QUESTIONS_FILE)
        except Exception as exc:
            problems.append(str(exc))

    if not problems:
        try:
            sql_files = load_sql_files(SQL_INPUT_DIR)
            if not sql_files:
                problems.append("No usable SQL input files found.")
        except Exception as exc:
            problems.append(str(exc))

    if problems:
        message = "PRE-FLIGHT FAILED. Pipeline stopped before MySQL connection:\n- " + "\n- ".join(problems)
        logger.error(message)
        raise RuntimeError(message)

    logger.info("Pre-flight passed: mandatory workbook and SQL inputs are present and readable.")


def run_sql_analysis_pipeline(db_password=None):
    logger.info("=" * 72)
    logger.info("STARTING UNIVERSAL SQL ANALYSIS & RESULTS REPORTING PIPELINE")
    logger.info("=" * 72)

    # Strict pre-flight: stop before connecting or creating output files.
    run_preflight_checks()
    configure_output_paths()
    business_questions = load_business_questions(BUSINESS_QUESTIONS_FILE)
    sql_files = load_sql_files(SQL_INPUT_DIR)

    work_items = []
    query_number = 0

    for file_path, sql_text in sql_files:
        statements = split_sql_statements(sql_text)
        logger.info("%s: %d SQL statements detected", os.path.basename(file_path), len(statements))

        active_validation = None
        validation_check_number = 0

        for raw_statement in statements:
            clean_query = strip_sql_comments(raw_statement).strip()
            # Ignore comment-only fragments left by SQL files; they are not queries.
            if not clean_query:
                continue

            query_number += 1

            # A validation marker starts a block that may contain multiple SELECTs.
            validation_match = re.search(
                r"\b(VC|VAL|VALIDATION|CHECK)[-_ ]?(\d+)\s*(?:\|\s*([^\r\n*/]+))?",
                raw_statement,
                re.I,
            )
            if validation_match:
                prefix = validation_match.group(1).upper()
                number = int(validation_match.group(2))
                validation_id = ("VC-%02d" % number) if prefix == "VC" else ("%s-%02d" % (prefix, number))
                active_validation = {
                    "id": validation_id,
                    "label": (validation_match.group(3) or "Validation checks").strip(" -\t"),
                }
                validation_check_number = 0

            if active_validation:
                validation_check_number += 1

            metadata = extract_query_metadata(
                raw_statement,
                query_number,
                active_validation=active_validation,
                validation_check_number=validation_check_number,
            )

            # Business-query blocks are independently identified by SQ/BQ metadata.
            if metadata["Query_Type"] == "BUSINESS":
                active_validation = None
                validation_check_number = 0

            allowed, rejection_reason = is_read_only_select(clean_query)
            work_items.append({
                "Query_ID": "Q%03d" % query_number,
                "Source_File": os.path.basename(file_path),
                "Raw_SQL": raw_statement,
                "SQL": clean_query,
                "Metadata": metadata,
                "Allowed": allowed,
                "Rejection_Reason": rejection_reason,
            })

    if not work_items:
        raise ValueError("No SQL statements found in the selected folder.")

    logger.info("Total SQL statements detected: %d", len(work_items))
    connection = create_connection(password=db_password)
    results = []
    execution_records = []

    try:
        validate_connection(connection)

        # Limit execution time for SELECT statements.
        timeout_cursor = connection.cursor()
        try:
            timeout_cursor.execute("SET SESSION MAX_EXECUTION_TIME = %s" % int(QUERY_TIMEOUT_MS))
        finally:
            timeout_cursor.close()

        # Start a read-only transaction as an additional guard.
        # Also use a dedicated MySQL account granted SELECT only on the target schema.
        # The script cannot safely grant/revoke account privileges by itself.
        transaction_cursor = connection.cursor()
        try:
            transaction_cursor.execute("START TRANSACTION READ ONLY")
        finally:
            transaction_cursor.close()

        for item in work_items:
            meta = item["Metadata"]
            query_id = item["Query_ID"]
            query_name = meta["Query_Name"]

            logger.info("Processing %s | %s", query_id, query_name)

            if not item["Allowed"]:
                df = pd.DataFrame()
                status = "REJECTED"
                error = item["Rejection_Reason"]
                elapsed = 0.0
                logger.warning("%s %s", query_id, error)
            else:
                df, status, error, elapsed = execute_query(connection, item["SQL"])
                if status == "SUCCESS":
                    logger.info("%s succeeded | rows=%d | columns=%d", query_id, len(df), len(df.columns))
                elif status == "SKIPPED":
                    logger.warning("%s %s: %s", query_id, status, error)
                else:
                    logger.error("%s %s: %s", query_id, status, error)

            result_record = {
                "Query_ID": query_id,
                "Business_Question_ID": meta["Business_Question_ID"],
                "Source_Query_ID": meta["Source_Query_ID"],
                "Query_Name": query_name,
                "Query_Label": meta["Query_Label"],
                "Source_File": item["Source_File"],
                "DataFrame": df,
                "Status": status,
                "Error": error,
            }
            results.append(result_record)

            execution_records.append({
                "Query_ID": query_id,
                "Business_Question_ID": meta["Business_Question_ID"],
                "Source_Query_ID": meta["Source_Query_ID"],
                "Query_Name": query_name,
                "Query_Label": meta["Query_Label"],
                "Source_File": item["Source_File"],
                "Status": status,
                "Rows_Returned": len(df),
                "Columns_Returned": len(df.columns),
                "Execution_Time_Seconds": round(elapsed, 4),
                "Error": error,
            })

    finally:
        try:
            connection.rollback()  # Read-only transaction; no source data is committed.
        except Exception:
            pass
        connection.close()
        logger.info("MySQL connection closed.")

    execution_summary = create_execution_summary(execution_records)
    quality_summary = create_quality_summary(results)

    export_results_to_excel(results, execution_summary, quality_summary, business_questions)
    export_execution_log(execution_summary)

    successful = int(execution_summary["Status"].eq("SUCCESS").sum())
    failed = int(execution_summary["Status"].eq("FAILED").sum())
    skipped = int(execution_summary["Status"].eq("SKIPPED").sum())
    rejected = int(execution_summary["Status"].eq("REJECTED").sum())

    logger.info("=" * 72)
    logger.info("PIPELINE COMPLETED")
    logger.info("Total statements : %d", len(work_items))
    logger.info("Successful       : %d", successful)
    logger.info("Failed           : %d", failed)
    logger.info("Skipped          : %d", skipped)
    logger.info("Rejected         : %d", rejected)
    logger.info("Results workbook : %s", RESULTS_FILE)
    logger.info("Execution log    : %s", EXECUTION_LOG_FILE)
    logger.info("=" * 72)

    return execution_summary, quality_summary, results


# ============================================================
# 12. RUN
# ============================================================

# ============================================================
# MYSQL CONNECTION INPUTS + RUN BUTTON (JUPYTER FRONTEND)
# ============================================================
# Host and Username are entered here. Password remains hidden.
# Query timeout remains 30 seconds by default (QUERY_TIMEOUT_MS = 30000).

try:
    import ipywidgets as widgets
    from IPython.display import display, clear_output

    mysql_host_input = widgets.Text(
        value=DB_CONFIG["host"],
        description="Host:",
        placeholder="localhost",
        layout=widgets.Layout(width="520px"),
        style={"description_width": "110px"},
    )
    mysql_username_input = widgets.Text(
        value=DB_CONFIG["user"],
        description="Username:",
        placeholder="MySQL username",
        layout=widgets.Layout(width="520px"),
        style={"description_width": "110px"},
    )
    mysql_password_input = widgets.Password(
        value="",
        description="Password:",
        placeholder="Enter MySQL password",
        layout=widgets.Layout(width="520px"),
        style={"description_width": "110px"},
    )
    run_pipeline_button = widgets.Button(
        description="Run SQL Analysis",
        button_style="primary",
        icon="play",
        tooltip="Connect to MySQL and execute the SQL files",
    )
    pipeline_output = widgets.Output()

    def _run_sql_pipeline_from_ui(_):
        run_pipeline_button.disabled = True
        try:
            with pipeline_output:
                clear_output(wait=True)

                host_value = mysql_host_input.value.strip()
                username_value = mysql_username_input.value.strip()
                password_value = mysql_password_input.value

                if not host_value:
                    raise ValueError("MySQL Host is required.")
                if not username_value:
                    raise ValueError("MySQL Username is required.")
                if not password_value:
                    raise ValueError("MySQL Password is required.")

                DB_CONFIG["host"] = host_value
                DB_CONFIG["user"] = username_value

                print("Connecting to MySQL...")
                print("Database:", DB_CONFIG["database"])
                print("Query timeout:", QUERY_TIMEOUT_MS / 1000, "seconds")
                run_sql_analysis_pipeline(db_password=password_value)
                print("SQL analysis pipeline finished.")
        except Exception as exc:
            # A widget callback should report the exception in the output area.
            # Re-raising here can leave an unhandled callback exception in some
            # Jupyter/ipykernel combinations.
            with pipeline_output:
                print("Pipeline stopped:", str(exc))
                traceback.print_exc()
        finally:
            mysql_password_input.value = ""
            run_pipeline_button.disabled = False

    run_pipeline_button.on_click(_run_sql_pipeline_from_ui)

    display(widgets.VBox([
        widgets.HTML("<h3>MySQL Connection</h3>"),
        mysql_host_input,
        mysql_username_input,
        mysql_password_input,
        widgets.HTML(
            "<small>Database and port are taken from DB_CONFIG. "
            "Default query timeout: 30 seconds. Timed-out queries are skipped "
            "and the next query continues.</small>"
        ),
        run_pipeline_button,
        pipeline_output,
    ]))

except ImportError:
    print("ipywidgets is not installed. Using secure terminal input instead.")
    host_value = input("MySQL Host [%s]: " % DB_CONFIG["host"]).strip()
    username_value = input("MySQL Username [%s]: " % DB_CONFIG["user"]).strip()
    if host_value:
        DB_CONFIG["host"] = host_value
    if username_value:
        DB_CONFIG["user"] = username_value
    print("Database:", DB_CONFIG["database"])
    print("Query timeout:", QUERY_TIMEOUT_MS / 1000, "seconds")
    run_sql_analysis_pipeline()  # Password is requested with getpass (hidden input).
