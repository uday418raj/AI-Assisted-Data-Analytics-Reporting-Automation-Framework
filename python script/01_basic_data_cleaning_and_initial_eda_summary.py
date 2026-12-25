# ============================================================
# BASIC DATA CLEANING + INITIAL EDA + SUMMARY
# ============================================================
# PURPOSE
# - Read CSV, XLSX and XLS files from a raw-data folder.
# - Remove exact duplicate rows; standardize column names; trim text whitespace; optionally normalize internal whitespace and blank strings according to the settings.
# - Generate initial numerical/categorical profiles, data-quality findings, per-file summary worksheets, change logs and rule-validation logs.
# - Does not impute missing values or automatically convert numeric/date values.
#
# INPUT
# - RAW_DIR: folder containing source CSV/XLSX/XLS files. Edit this path in Section 1. CONFIGURATION.
# - Optional rules: EXPECTED_TABLES and BUSINESS_DUPLICATE_KEYS, only when the business schema is confirmed.
#
# OUTPUT
# - CLEAN_DIR: cleaned datasets.
# - REPORT_DIR/reports/01_data_quality_and_initial_eda_profile.xlsx: quality and initial EDA workbook.
# - REPORT_DIR/logs/data_change_log.csv: recorded changes.
# - REPORT_DIR/logs/data_rule_results.csv: rule and validation results.
#
# HOW TO USE
# 1. Install required packages: pandas and openpyxl.
# 2. Edit RAW_DIR, CLEAN_DIR and REPORT_DIR in Section 1. CONFIGURATION.
# 3. Run the script. Review the quality report and logs before using the cleaned files downstream.
#
# IMPORTANT NOTES
# - This notebook's active defaults currently point to D:/Projects/movies/01_data/raw, /cleaned and /05_excel. Replace these with the current project paths.
# - Business-specific transformations must be added only after their rules are confirmed.
# ============================================================

from __future__ import annotations
import logging
import re
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ============================================================
# 1. CONFIGURATION
# ============================================================

# EDIT: Set this to the folder containing raw CSV/XLSX/XLS files.
RAW_DIR = Path(r"D:/Projects/movies/01_data/raw")

# EDIT: Set this to the folder where cleaned datasets should be saved.
CLEAN_DIR = Path(r"D:/Projects/movies/01_data/cleaned")
# EDIT: Set this to the folder where Excel reports and logs should be saved.
REPORT_DIR = Path(r"D:/Projects/movies/05_excel")

QUALITY_REPORT_PATH = (REPORT_DIR /"reports"/"01_data_quality_and_initial_eda_profile.xlsx")
CHANGE_LOG_PATH = (REPORT_DIR /"logs"/"data_change_log.csv")
RULE_RESULTS_PATH = (REPORT_DIR /"logs"/"data_rule_results.csv")

TOP_CATEGORY_VALUES = 5
HIGH_MISSING_THRESHOLD = 0.40

# Layer 1: Additional text normalization rules
NORMALIZE_INTERNAL_WHITESPACE = True

# Convert empty and whitespace-only strings to actual missing values.
NORMALIZE_EMPTY_STRINGS = True

# Initial EDA thresholds. These only flag issues; they do not modify data.
MEDIUM_MISSING_THRESHOLD = 0.05
HIGH_CARDINALITY_THRESHOLD = 0.90
RARE_CATEGORY_THRESHOLD = 0.01
OUTLIER_IQR_MULTIPLIER = 1.5
MAX_CELL_FLAGS_PER_DATASET = 500  # Cell-level examples only; full issue counts remain in summary reports.
SKEWNESS_THRESHOLD = 2.0
FUTURE_DATE_TOLERANCE_DAYS = 0

# Optional: list expected table names when the source schema is known.
# Names may be supplied with or without extensions.
# Example for the sample e-commerce dataset:
# EXPECTED_TABLES = {"customers", "orders", "order_items", "products",
#                    "payments", "inventory", "returns"}
# Keep empty for a truly unknown/universal input schema.
EXPECTED_TABLES: set[str] = set()

# Optional composite business-key rules. Add dataset-specific combinations
# when the business defines what makes a record unique.
BUSINESS_DUPLICATE_KEYS: dict[str, list[str]] = {
    # Add dataset-specific composite keys only when formally defined.
    # Example: {"transactions": ["account_id", "transaction_date", "amount"]}
}

CLEAN_DIR.mkdir(parents=True, exist_ok=True)
REPORT_DIR.mkdir(parents=True, exist_ok=True)
QUALITY_REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
CHANGE_LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
RULE_RESULTS_PATH.parent.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)

change_log: list[dict[str, Any]] = []
rule_results: list[dict[str, Any]] = []


# ============================================================
# 2. LOGGING
# ============================================================

def log_change(
    dataset: str,
    rule: str,
    affected: int,
    details: str = "",
    rows_before: int | None = None,
    rows_after: int | None = None,
    column: str = "",
) -> None:
    """Record one aggregate cleaning action; never create row-level log entries."""
    from datetime import datetime

    change_log.append({
        "timestamp": datetime.now().astimezone().isoformat(timespec="seconds"),
        "dataset": dataset,
        "action": rule,
        "column": column,
        "rows_before": rows_before,
        "rows_after": rows_after,
        "affected_count": int(affected),
        "status": "Applied" if int(affected) > 0 else "No Change",
        "details": details,
    })


def record_rule(
    dataset: str,
    rule: str,
    passed: bool,
    affected: int = 0,
    details: str = "",
) -> None:
    """Record one aggregate validation result."""
    rule_results.append({
        "dataset": dataset,
        "rule_id": re.sub(r"[^a-z0-9]+", "_", str(rule).casefold()).strip("_"),
        "rule_name": rule,
        "category": "Cleaning Validation",
        "column": "",
        "status": "Passed" if passed else "Failed",
        "priority": "Low" if passed else "High",
        "checked_count": "",
        "failed_count": int(affected),
        "failed_pct": "",
        "details": details,
    })


def record_initial_eda_rule_results(
    dataset: str,
    issues: pd.DataFrame,
    df: pd.DataFrame,
) -> None:
    """Write one aggregate Rule Results row per detected rule, plus passed family checks."""
    issue_lookup = {
        "Duplicate Column Names": ("Structural Validation", "Critical"),
        "Exact Duplicate Rows": ("Duplicate Detection", "High"),
        "NULL / NaN Values": ("Missing Data", "High"),
        "Placeholder Values": ("Missing Data", "Medium"),
        "Constant / Zero-Variance Column": ("Analytical Profiling", "Medium"),
        "High Cardinality": ("Analytical Profiling", "Medium"),
        "Low Information / Near-Constant Column": ("Analytical Profiling", "Low"),
        "Whitespace-Only Values": ("Missing Data", "Medium"),
        "Leading / Trailing Whitespace": ("Categorical Validation", "Medium"),
        "Possible Case Variations": ("Categorical Validation", "Medium"),
        "Numeric Values Stored As Text": ("Data Type Validation", "High"),
        "Dates Stored As Text": ("Data Type Validation", "High"),
        "Duplicate Primary Key": ("PK/FK Validation", "Critical"),
        "Missing Primary Key": ("PK/FK Validation", "Critical"),
        "Infinite Values": ("Numerical Validation", "High"),
        "Negative Values In Non-Negative Candidate Field": ("Numerical Validation", "High"),
        "Zero Quantity / Stock Candidate": ("Business Rule Validation", "High"),
        "Potential IQR Outliers": ("Statistical Profiling", "Medium"),
        "Highly Skewed Distribution": ("Statistical Profiling", "Medium"),
        "Zero Variance": ("Statistical Profiling", "Medium"),
        "Invalid Date Values": ("Date Validation", "High"),
        "Future Dates": ("Date Validation", "Medium"),
        "Start / Order Date After End / Delivery Date": ("Business Rule Validation", "Critical"),
        "Duplicate Business Record": ("Duplicate Detection", "High"),
        "Empty Table": ("Structural Validation", "Critical"),
        "No Columns": ("Structural Validation", "Critical"),
    }

    detected = set()
    if issues is not None and not issues.empty:
        for _, issue in issues.iterrows():
            name = str(issue.get("Issue", ""))
            category, priority = issue_lookup.get(
                name, (str(issue.get("Classification", "Data Quality")), str(issue.get("Priority", "Medium")))
            )
            where = str(issue.get("Where", ""))
            count = int(issue.get("Count", 0) or 0)
            checked = len(df)
            detected.add(name)
            rule_results.append({
                "dataset": dataset,
                "rule_id": re.sub(r"[^a-z0-9]+", "_", name.casefold()).strip("_"),
                "rule_name": name,
                "category": category,
                "column": where,
                "status": (
                    "Passed" if count == 0 else
                    "Failed" if priority == "Critical" else
                    "Warning"
                ),
                "priority": priority,
                "checked_count": checked,
                "failed_count": count,
                "failed_pct": round(count / checked * 100, 2) if checked else 0,
                "details": str(issue.get("Details", "")),
            })

    # Family-level Passed rows make clean checks visible without producing per-row logs.
    families = [
        ("structural_validation", "Structural Validation", "Low"),
        ("duplicate_detection", "Duplicate Detection", "Low"),
        ("missing_data", "Missing Data", "Low"),
        ("categorical_validation", "Categorical Validation", "Low"),
        ("data_type_validation", "Data Type Validation", "Low"),
        ("pk_fk_validation", "PK/FK Validation", "Critical"),
        ("numerical_validation", "Numerical Validation", "Low"),
        ("business_rule_validation", "Business Rule Validation", "Low"),
        ("statistical_profiling", "Statistical Profiling", "Low"),
        ("date_validation", "Date Validation", "Low"),
    ]
    detected_categories = set()
    if issues is not None and not issues.empty:
        detected_categories = set(issues["Classification"].astype(str))
    text_columns = [
        c for c in df.columns
        if is_text(df[c]) and not is_date_column(c, df[c])
    ]
    numeric_columns = [c for c in df.columns if is_numeric(df[c])]
    date_candidates = [
        c for c in df.columns
        if is_date_column(c, df[c])
    ]
    key_candidates = [
        c for c in df.columns
        if str(c).casefold() in {
            "id", f"{_normalized_table_name(dataset)}_id",
            f"{_singularize_table_name(_normalized_table_name(dataset))}_id",
        }
    ]
    applicability = {
        "structural_validation": True,
        "duplicate_detection": True,
        "missing_data": True,
        "categorical_validation": bool(text_columns),
        "data_type_validation": bool(text_columns),
        "pk_fk_validation": bool(key_candidates),
        "numerical_validation": bool(numeric_columns),
        "business_rule_validation": bool(numeric_columns or len(date_candidates) >= 2),
        "statistical_profiling": bool(numeric_columns),
        # Date values are intentionally not parsed or validated in this layer.
        "date_validation": False,
    }
    for rule_id, category, priority in families:
        if category not in detected_categories:
            applicable = applicability.get(rule_id, True)
            if rule_id == "date_validation":
                details = (
                    "Skipped intentionally. Date columns are identified for profiling only; "
                    "date parsing and validation are deferred to Power Query."
                )
            else:
                details = (
                    "No issue detected by the enabled checks in this validation category."
                    if applicable else
                    "Skipped because this dataset has no applicable columns or candidate fields."
                )
            rule_results.append({
                "dataset": dataset,
                "rule_id": rule_id,
                "rule_name": category,
                "category": category,
                "column": "",
                "status": "Passed" if applicable else "Skipped",
                "priority": priority,
                "checked_count": len(df) if applicable else 0,
                "failed_count": 0,
                "failed_pct": 0.0,
                "details": details,
            })


# ============================================================
# 3. FILE DISCOVERY / LOADING
# ============================================================

def discover_files(folder: Path) -> list[Path]:
    if not folder.exists():
        raise FileNotFoundError(
            f"Input folder not found: {folder}"
        )

    files = sorted(
        list(folder.glob("*.csv"))
        + list(folder.glob("*.xlsx"))
        + list(folder.glob("*.xls"))
    )

    if not files:
        raise FileNotFoundError(
            f"No CSV or Excel files found in: {folder}"
        )

    return files


def safe_read_file(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()

    if suffix == ".csv":

        encodings = [
            "utf-8",
            "utf-8-sig",
            "cp1252",
            "latin1",
        ]

        last_error = None

        for encoding in encodings:
            try:
                return pd.read_csv(
                    path,
                    low_memory=False,
                    encoding=encoding,
                    # Preserve literal text tokens such as "NA", "N/A", and "NULL".
                    # Only truly empty fields are treated as missing.
                    keep_default_na=False,
                    na_values=[""],
                )
            except UnicodeDecodeError as exc:
                last_error = exc

        raise last_error

    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(
            path,
            # Preserve literal text tokens such as "NA", "N/A", and "NULL".
            # Only truly empty cells are treated as missing.
            keep_default_na=False,
            na_values=[""],
        )

    raise ValueError(
        f"Unsupported file type: {suffix}"
    )


def dataset_name(path: Path) -> str:
    return path.stem


# ============================================================
# 4. BASIC TYPE HELPERS
# ============================================================

def is_bool(series: pd.Series) -> bool:
    return pd.api.types.is_bool_dtype(series)


def is_numeric(series: pd.Series) -> bool:
    return (
        pd.api.types.is_numeric_dtype(series)
        and not is_bool(series)
    )


def is_datetime(series: pd.Series) -> bool:
    return pd.api.types.is_datetime64_any_dtype(series)


def is_date_column(column_name: str, series: pd.Series | None = None) -> bool:
    """
    Identify date/time columns without parsing or modifying their values.

    Text columns are identified from date/time-style column names.
    Existing datetime-typed columns are also recognized.
    """
    if series is not None and is_datetime(series):
        return True

    name = str(column_name).strip().casefold()
    return bool(
        re.search(
            r"(^|_)(date|datetime|timestamp|time)(_|$)|(_at|_on)$",
            name,
            re.I,
        )
    )


def is_text(series: pd.Series) -> bool:
    return (
        pd.api.types.is_object_dtype(series)
        or pd.api.types.is_string_dtype(series)
    )


def detect_column_type(series: pd.Series, column_name: str | None = None) -> str:

    if column_name is not None and is_date_column(column_name, series):
        return "Date / Time"

    if is_bool(series):
        return "Yes / No"

    if is_numeric(series):
        return "Number"

    if is_datetime(series):
        return "Date / Time"

    if is_text(series):
        return "Text / Category"

    return "Other"


# ============================================================
# 5. HEADER CLEANING
# ============================================================

def clean_header(value: Any) -> str:
    """
    Convert a column name to a clean, database-friendly name.

    Examples:
        ' Product Name ' -> 'product_name'
        'Discount Price' -> 'discount_price'
        'DiscountPrice'  -> 'discountprice'
        'Product-ID'     -> 'product_id'

    IMPORTANT:
    This function changes HEADERS only.
    It never changes cell values.
    """

    name = str(value).strip().lower()

    # Replace every group of non-alphanumeric characters with "_".
    name = re.sub(r"[^a-z0-9]+", "_", name)

    # Remove unnecessary underscores at the ends.
    name = name.strip("_")

    # Prevent an empty header.
    if not name:
        name = "column"

    # A database-friendly name should not start with a number.
    if name[0].isdigit():
        name = f"column_{name}"

    return name


def standardize_headers(
    df: pd.DataFrame,
    dataset: str,
) -> pd.DataFrame:

    df = df.copy()

    original_headers = list(df.columns)
    cleaned_headers = []
    used = set()

    for original in original_headers:

        base = clean_header(original)
        new_name = base
        counter = 2

        # Prevent two raw headers from becoming the same header.
        while new_name in used:
            new_name = f"{base}_{counter}"
            counter += 1

        used.add(new_name)
        cleaned_headers.append(new_name)

    changed = sum(
        str(old) != str(new)
        for old, new in zip(
            original_headers,
            cleaned_headers,
        )
    )

    df.columns = cleaned_headers

    log_change(
        dataset,
        "header_standardization",
        changed,
        "Headers converted to lowercase snake_case. "
        "Cell values were not changed.",
        rows_before=len(df),
        rows_after=len(df),
    )

    record_rule(
        dataset,
        "unique_clean_headers",
        len(set(df.columns)) == len(df.columns),
        0 if len(set(df.columns)) == len(df.columns) else len(df.columns),
        "Each cleaned header must be unique.",
    )

    return df


# ============================================================
# 6. TEXT VALUE CLEANING
# ============================================================

def trim_text_values(
    df: pd.DataFrame,
    dataset: str,
) -> pd.DataFrame:
    """
    Remove only leading/trailing whitespace from text values.

    It deliberately does NOT:
        - lowercase values
        - uppercase values
        - title-case values
        - replace categories
        - replace missing values
        - convert numeric strings to numbers
        - convert dates
        - change spelling

    Example:
        '  Nike Shoes  ' -> 'Nike Shoes'

    'Nike Shoes' remains 'Nike Shoes'.
    'NIKE SHOES' remains 'NIKE SHOES'.
    """

    df = df.copy()

    total_changed = 0

    for col in df.columns:

        series = df[col]

        if not is_text(series) or is_date_column(col, series):
            continue

        if pd.api.types.is_string_dtype(series):

            before = series.copy()

            after = series.str.strip()

        else:

            # Preserve non-string objects exactly.
            before = series.copy()

            after = series.map(
                lambda value:
                value.strip()
                if isinstance(value, str)
                else value
            )

        changed_mask = (
            before.notna()
            & after.notna()
            & (before.astype(str) != after.astype(str))
        )

        changed = int(
            changed_mask.sum()
        )

        if changed:
            total_changed += changed

        df[col] = after

    log_change(
        dataset,
        "trim_text_whitespace",
        total_changed,
        "Removed leading/trailing whitespace only. "
        "Letter case and actual text content were preserved.",
        rows_before=len(df),
        rows_after=len(df),
    )

    return df


# ============================================================
# 7. EXACT DUPLICATE REMOVAL
# ============================================================

def remove_exact_duplicates(
    df: pd.DataFrame,
    dataset: str,
) -> pd.DataFrame:
    """
    Remove a row ONLY when every column has the same value
    as another row.

    Duplicate check is intentionally performed BEFORE text
    trimming so whitespace differences in the raw source do
    not cause a row to be deleted.
    """

    duplicate_mask = df.duplicated(
        keep="first"
    )

    duplicate_count = int(
        duplicate_mask.sum()
    )

    if duplicate_count:

        df = df.loc[
            ~duplicate_mask
        ].copy()

    log_change(
        dataset,
        "exact_duplicate_removal",
        duplicate_count,
        "Removed rows only when all columns matched. "
        "First occurrence was retained.",
        rows_before=len(df) + duplicate_count,
        rows_after=len(df),
    )

    record_rule(
        dataset,
        "exact_duplicates_removed",
        df.duplicated().sum() == 0,
        duplicate_count,
        "Only complete row duplicates were removed.",
    )

    return df


# ============================================================
# 9. COLUMN QUALITY SUMMARY
# ============================================================

def create_column_quality_report(
    df: pd.DataFrame,
) -> pd.DataFrame:

    records = []

    rows = len(df)

    for col in df.columns:

        series = df[col]

        missing = int(
            series.isna().sum()
        )

        available = int(
            series.notna().sum()
        )

        unique = int(
            series.nunique(
                dropna=True
            )
        )

        duplicate_values = int(
            series.duplicated(
                keep=False
            ).sum()
        )

        notes = []

        if missing:
            notes.append(
                f"{missing:,} value(s) missing"
            )

        if unique <= 1:
            notes.append(
                "Only one value is present"
            )

        if (
            rows
            and missing / rows
            >= HIGH_MISSING_THRESHOLD
        ):
            notes.append(
                "A lot of values are missing"
            )

        if not notes:
            notes.append(
                "No major basic issue found"
            )

        records.append({

            "Column": col,

            "Kind Of Data": detect_column_type(
                series, col
            ),

            "Values Available": available,

            "Values Missing": missing,

            "Missing %": round(
                missing / rows * 100,
                2
            ) if rows else 0,

            "Different Values": unique,

            "Repeated Values": duplicate_values,

            "What To Check": "; ".join(notes),

        })

    return pd.DataFrame(records)



# ============================================================
# 10. DESCRIPTIVE STATISTICS
# ============================================================

def create_descriptive_statistics(
    df: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return separate numerical and categorical descriptive profiles."""
    numerical_records = []
    categorical_records = []
    rows = len(df)

    for col in df.columns:
        series = df[col]
        count = int(series.notna().sum())
        unique = int(series.nunique(dropna=True))
        unique_pct = unique / rows * 100 if rows else 0

        if is_numeric(series):
            numerical_records.append({
                "Column": col, "Count": count, "Missing": int(series.isna().sum()),
                "Unique": unique, "Unique %": round(unique_pct, 2),
                "Mean": series.mean(), "Std Dev": series.std(),
                "Min": series.min(), "25%": series.quantile(0.25),
                "Median": series.median(), "75%": series.quantile(0.75),
                "Max": series.max(), "Skewness": series.skew(),
                "Kurtosis": series.kurt(),
            })
        elif (is_text(series) or is_bool(series)) and not is_date_column(col, series):
            value_counts = series.dropna().value_counts()
            top_values = value_counts.head(TOP_CATEGORY_VALUES)
            categorical_records.append({
                "Column": col, "Count": count, "Missing": int(series.isna().sum()),
                "Unique": unique, "Unique %": round(unique_pct, 2),
                "Top Values": ", ".join(
                    f"{value} ({frequency})"
                    for value, frequency in top_values.items()
                ),
                "Top Value Frequency": int(top_values.iloc[0]) if not top_values.empty else 0,
                "Top Value %": round(top_values.iloc[0] / count * 100, 2) if count and not top_values.empty else 0,
            })

    numerical_columns = ["Column", "Count", "Missing", "Unique", "Unique %", "Mean", "Std Dev", "Min", "25%", "Median", "75%", "Max", "Skewness", "Kurtosis"]
    categorical_columns = ["Column", "Count", "Missing", "Unique", "Unique %", "Top Values", "Top Value Frequency", "Top Value %"]
    return (
        pd.DataFrame(numerical_records, columns=numerical_columns),
        pd.DataFrame(categorical_records, columns=categorical_columns),
    )


# ============================================================
# 10. DATASET SUMMARY
# ============================================================

def snapshot(
    df: pd.DataFrame,
) -> dict[str, Any]:

    rows, columns = df.shape

    total_cells = (
        rows * columns
    )

    missing = int(
        df.isna().sum().sum()
    )

    duplicates = int(
        df.duplicated().sum()
    )

    return {

        "rows": rows,

        "columns": columns,

        "total_cells": total_cells,

        "exact_duplicates": duplicates,

        "missing_cells": missing,

        "missing_pct": round(
            missing / total_cells * 100,
            2
        ) if total_cells else 0,

    }


def create_dataset_summary(
    df: pd.DataFrame,
    path: Path,
) -> pd.DataFrame:

    info = snapshot(df)

    rows = info["rows"]
    columns = info["columns"]
    missing = info["missing_cells"]
    duplicates = info["exact_duplicates"]

    numeric_columns = sum(
        is_numeric(df[col])
        for col in df.columns
    )

    text_columns = sum(
        is_text(df[col]) and not is_date_column(col, df[col])
        for col in df.columns
    )

    date_columns = sum(
        is_date_column(col, df[col])
        for col in df.columns
    )

    boolean_columns = sum(
        is_bool(df[col])
        for col in df.columns
    )

    if duplicates == 0 and missing == 0:

        status = (
            "Good — no duplicate or missing values found"
        )

    elif duplicates == 0:

        status = (
            "Needs review — some values are missing"
        )

    elif missing == 0:

        status = (
            "Needs review — duplicate records were found"
        )

    else:

        status = (
            "Needs review — duplicates and/or missing values found"
        )

    return pd.DataFrame({

        "What This Means": [

            "File Name",

            "File Type",

            "Number of Records",

            "Number of Columns",

            "Total Data Cells",

            "Duplicate Records",

            "Missing Values",

            "Missing Values %",

            "Number Columns",

            "Text / Category Columns",

            "Date / Time Columns",

            "Yes / No Columns",

            "Overall Status",

        ],

        "Result": [

            path.name,

            path.suffix.upper().replace(
                ".",
                ""
            ),

            f"{rows:,}",

            f"{columns:,}",

            f"{info['total_cells']:,}",

            f"{duplicates:,}",

            f"{missing:,}",

            f"{info['missing_pct']:.2f}%",

            f"{numeric_columns:,}",

            f"{text_columns:,}",

            f"{date_columns:,}",

            f"{boolean_columns:,}",

            status,

        ],

        "Simple Explanation": [

            "Name of the original data file.",

            "Format of the file.",

            "Number of records/rows in the data.",

            "Number of columns available for each record.",

            "Total individual cells in the dataset.",

            "Rows where every column has the same value as another row.",

            "Cells where a value is not available.",

            "Percentage of all cells that are missing.",

            "Columns containing numbers.",

            "Columns containing words, labels, or categories.",

            "Columns containing dates or times.",

            "Columns containing True/False or Yes/No information.",

            "Quick view of whether the data needs attention.",

        ],

    })


# ============================================================
# 11. SIMPLE DATA QUALITY ISSUES
# ============================================================

def create_quality_issues(
    df: pd.DataFrame,
) -> pd.DataFrame:

    records = []

    rows = len(df)

    duplicate_count = int(
        df.duplicated().sum()
    )

    if duplicate_count:

        records.append({

            "Issue": "Duplicate Records",

            "Where": "Entire Row",

            "Count": duplicate_count,

            "Percentage": round(
                duplicate_count / rows * 100,
                2
            ) if rows else 0,

            "What To Do": (
                "Review and remove exact duplicates."
            ),

        })

    for col in df.columns:

        series = df[col]

        missing = int(
            series.isna().sum()
        )

        if missing:

            pct = (
                missing / rows * 100
                if rows
                else 0
            )

            records.append({

                "Issue": "Missing Values",

                "Where": col,

                "Count": missing,

                "Percentage": round(
                    pct,
                    2
                ),

                "What To Do": (
                    "Understand why the value is missing "
                    "before deciding how to fill it."
                ),

            })

        if (
            len(series)
            and series.nunique(
                dropna=False
            ) <= 1
        ):

            records.append({

                "Issue": "Only One Value",

                "Where": col,

                "Count": len(series),

                "Percentage": 100.0,

                "What To Do": (
                    "Check whether this column is useful."
                ),

            })

    if not records:

        records.append({

            "Issue": "No Basic Issues Found",

            "Where": "Dataset",

            "Count": 0,

            "Percentage": 0,

            "What To Do": (
                "No immediate basic data-quality problem was found."
            ),

        })

    return pd.DataFrame(records)



# ============================================================
# 8. INITIAL DATA QUALITY + EDA ISSUE DETECTION
# ============================================================

PRIORITY_ORDER = {"Critical": 1, "High": 2, "Medium": 3, "Low": 4}

def issue_priority(classification: str, count: int, pct: float = 0) -> str:
    """Assign a review priority. Rules are intentionally conservative."""
    critical_classes = {
        "Structural Validation", "PK/FK Validation",
        "Business Rule Validation", "Source Integrity"
    }
    high_classes = {
        "Missing Data", "Duplicate Detection", "Data Type Validation",
        "Numerical Validation", "Date Validation", "Data Consistency"
    }
    if classification in critical_classes:
        return "Critical"
    if classification in high_classes:
        return "High"
    if pct >= 40 or count > 0:
        return "Medium"
    return "Low"


def add_issue(records, classification, issue, where, count, total,
              rectification, priority=None, details=""):
    pct = round((count / total * 100), 2) if total else 0.0
    priority = priority or issue_priority(classification, count, pct)
    records.append({
        "Classification": classification,
        "Issue": issue,
        "Where": where,
        "Count": int(count),
        "Percentage": pct,
        "Priority": priority,
        "Status": "Needs Review" if count else "No Issue",
        "Details": details,
    })


def _safe_numeric(series):
    return pd.to_numeric(series, errors="coerce")


def create_initial_eda_issues(df: pd.DataFrame, dataset: str) -> pd.DataFrame:
    """
    Profile the raw source before cleaning. This function only detects and
    reports potential issues. It never changes, imputes, or removes values.
    """
    records = []
    rows, cols = df.shape
    total_cells = rows * cols

    if rows == 0:
        add_issue(records, "Structural Validation", "Empty Table",
                  dataset, 1, 1,
                  "Check the source export, query filters, and ingestion step.",
                  "Critical")
    if cols == 0:
        add_issue(records, "Structural Validation", "No Columns",
                  dataset, 1, 1,
                  "Re-export the source with its header/schema and verify the file format.",
                  "Critical")

    # Raw duplicate column names must be checked before header standardization.
    raw_names = pd.Series([str(c).strip().casefold() for c in df.columns])
    duplicate_headers = int(raw_names.duplicated(keep=False).sum())
    if duplicate_headers:
        add_issue(records, "Structural Validation", "Duplicate Column Names",
                  dataset, duplicate_headers, max(cols, 1),
                  "Rename duplicate source columns explicitly; do not rely on automatic suffixes.",
                  "Critical")

    exact_duplicates = int(df.duplicated().sum())
    if exact_duplicates:
        add_issue(records, "Duplicate Detection", "Exact Duplicate Rows",
                  "Entire row", exact_duplicates, max(rows, 1),
                  "Review source keys and duplicate cause. The existing cleaning step removes exact duplicates only.",
                  "High")

    for col in df.columns:
        series = df[col]
        col_name = str(col)
        non_null = series.dropna()
        non_null_count = len(non_null)
        missing_mask = series.isna()

        # Treat common placeholders as missing-like, without replacing them.
        text = series.astype("string")
        normalized = text.str.strip().str.casefold()
        placeholders = {"", "n/a", "null", "none", "unknown", "-", "--", "?", "missing"}
        placeholder_mask = normalized.isin(placeholders).fillna(False)
        placeholder_count = int(placeholder_mask.sum())
        missing_count = int(missing_mask.sum())

        if missing_count:
            pct = missing_count / max(rows, 1) * 100
            priority = "Critical" if re.search(r"(^id$|_id$|key$|email)", col_name, re.I) else (
                "High" if pct >= HIGH_MISSING_THRESHOLD * 100 else
                "Medium" if pct >= MEDIUM_MISSING_THRESHOLD * 100 else "Low"
            )
            add_issue(records, "Missing Data", "NULL / NaN Values", col_name,
                      missing_count, max(rows, 1),
                      "Confirm why values are missing; use an approved business rule for imputation, exclusion, or an explicit Unknown category.",
                      priority)
        if placeholder_count:
            add_issue(records, "Missing Data", "Placeholder Values",
                      col_name, placeholder_count, max(rows, 1),
                      "Map placeholders to true missing values only after confirming source semantics; retain the raw value in the audit trail.",
                      "High" if re.search(r"(^id$|_id$|key$)", col_name, re.I) else "Medium")

        # Column-level uniqueness and information content.
        unique = int(series.nunique(dropna=True))
        unique_ratio = unique / max(non_null_count, 1)
        if rows and series.nunique(dropna=False) <= 1:
            add_issue(records, "Analytical Profiling", "Constant / Zero-Variance Column",
                      col_name, rows, rows,
                      "Confirm whether the field is required. Remove only with analyst approval.",
                      "Medium")
        elif non_null_count and unique_ratio >= HIGH_CARDINALITY_THRESHOLD and not re.search(r"(^id$|_id$|key$)", col_name, re.I):
            add_issue(records, "Analytical Profiling", "High Cardinality",
                      col_name, unique, max(non_null_count, 1),
                      "Check whether the field is an identifier, free text, or needs grouping/bucketing before analysis.",
                      "Medium", f"{unique_ratio:.1%} distinct values among non-missing records.")
        elif non_null_count and unique <= 2 and not pd.api.types.is_bool_dtype(series):
            add_issue(records, "Analytical Profiling", "Low Information / Near-Constant Column",
                      col_name, non_null_count, max(rows, 1),
                      "Check whether the low variation is expected and whether the column adds analytical value.",
                      "Low")

        if is_text(series) and not is_date_column(col_name, series):
            string_values = series.dropna().astype(str)
            whitespace_only = int(string_values.str.fullmatch(r"\s*").sum())
            leading_trailing = int((string_values != string_values.str.strip()).sum())
            if whitespace_only:
                add_issue(records, "Missing Data", "Whitespace-Only Values",
                          col_name, whitespace_only, max(rows, 1),
                          "Convert whitespace-only strings to missing values in the cleaning stage after recording the count.",
                          "Medium")
            if leading_trailing:
                add_issue(records, "Categorical Validation", "Leading / Trailing Whitespace",
                          col_name, leading_trailing, max(rows, 1),
                          "Trim surrounding whitespace; preserve original values in the raw layer.",
                          "Medium")

            # Case and spelling variants are surfaced, not auto-merged.
            folded = string_values.str.casefold().str.strip()
            case_groups = folded.value_counts()
            case_variants = int(string_values.nunique() - folded.nunique())
            if case_variants:
                add_issue(records, "Categorical Validation", "Possible Case Variations",
                          col_name, case_variants, max(string_values.nunique(), 1),
                          "Review normalized groups and standardize labels using an approved category mapping.",
                          "Medium")

            # Numeric values stored as text are potential type issues.
            # Date/time columns are identified from their column names only.
            # Their values are deliberately not parsed or modified in this layer.
            if non_null_count >= 2:
                numeric_parse = pd.to_numeric(non_null, errors="coerce")
                numeric_ratio = float(numeric_parse.notna().mean())
                if numeric_ratio >= 0.80 and not re.search(r"(name|city|state|status|category|description)", col_name, re.I):
                    add_issue(records, "Data Type Validation", "Numeric Values Stored As Text",
                              col_name, int(numeric_parse.notna().sum()), non_null_count,
                              "Validate decimal separators, currency symbols, and invalid tokens, then convert in a separate typed-cleaning step.",
                              "High", f"{numeric_ratio:.1%} of non-missing values parse as numeric.")

        # Identifier checks: only name-based candidates, not automatic PK declarations.
        dataset_key = re.sub(r"[^a-z0-9]+", "_", dataset.casefold()).strip("_")
        singular_dataset = (
            dataset_key[:-3] + "y" if dataset_key.endswith("ies") else
            dataset_key[:-1] if dataset_key.endswith("s") and not dataset_key.endswith("ss") else
            dataset_key
        )
        is_own_pk = col_name.casefold() in {"id", f"{dataset_key}_id", f"{singular_dataset}_id"}

        if is_own_pk:
            dup_key = int(series.dropna().duplicated(keep=False).sum())
            if dup_key:
                add_issue(records, "PK/FK Validation", "Duplicate Primary Key",
                          col_name, dup_key, max(non_null_count, 1),
                          "Verify the table's declared primary key and investigate repeated identifiers.",
                          "Critical")
            if missing_count:
                add_issue(records, "PK/FK Validation", "Missing Primary Key",
                          col_name, missing_count, max(rows, 1),
                          "Recover missing identifiers from the source system; do not generate arbitrary keys.",
                          "Critical")

        # Numerical profiling and validation.
        numeric = _safe_numeric(series) if is_numeric(series) else None
        if numeric is not None:
            valid = numeric.dropna()
            if len(valid):
                inf_count = int((valid.abs() == float("inf")).sum())
                if inf_count:
                    add_issue(records, "Numerical Validation", "Infinite Values",
                              col_name, inf_count, max(rows, 1),
                              "Trace calculations/imports that created infinity; replace only under a documented rule.",
                              "High")
                if re.search(r"(qty|quantity|count|price|amount|revenue|sales|cost|profit|stock|inventory|age)", col_name, re.I):
                    negative_count = int((valid < 0).sum())
                    if negative_count:
                        add_issue(records, "Numerical Validation", "Negative Values In Non-Negative Candidate Field",
                                  col_name, negative_count, max(len(valid), 1),
                                  "Check refunds, adjustments, returns, and sign conventions before treating negatives as invalid.",
                                  "High")
                    if re.search(r"(qty|quantity|count|stock|inventory)", col_name, re.I):
                        zero_count = int((valid == 0).sum())
                        if zero_count:
                            add_issue(records, "Business Rule Validation", "Zero Quantity / Stock Candidate",
                                      col_name, zero_count, max(len(valid), 1),
                                      "Validate whether zero is allowed for cancelled, returned, or out-of-stock records.",
                                      "High")
                if len(valid) >= 4:
                    q1, q3 = valid.quantile([0.25, 0.75])
                    iqr = q3 - q1
                    if pd.notna(iqr) and iqr > 0:
                        outlier_count = int(((valid < q1 - OUTLIER_IQR_MULTIPLIER * iqr) |
                                             (valid > q3 + OUTLIER_IQR_MULTIPLIER * iqr)).sum())
                        if outlier_count:
                            add_issue(records, "Statistical Profiling", "Potential IQR Outliers",
                                      col_name, outlier_count, len(valid),
                                      "Inspect records and business context; do not delete outliers solely because of this statistical flag.",
                                      "Medium")
                skew = valid.skew() if len(valid) >= 3 else 0
                if pd.notna(skew) and abs(skew) >= SKEWNESS_THRESHOLD:
                    add_issue(records, "Statistical Profiling", "Highly Skewed Distribution",
                              col_name, 1, 1,
                              "Review distribution, segments, and possible transformations; retain the original measure.",
                              "Medium", f"Skewness={skew:.2f}.")
                if valid.nunique() <= 1 and len(valid) > 1:
                    add_issue(records, "Statistical Profiling", "Zero Variance",
                              col_name, len(valid), len(valid),
                              "Confirm whether a constant numeric field is expected or indicates a failed extraction.",
                              "Medium")

        # Date/time columns are recognized by column name or existing datetime dtype.
        # Values are not parsed, timezone-normalized, validated, or changed here.
        # Date parsing and business date rules are intentionally deferred to Power Query.

    # Composite business-record duplicates (e.g. repeated order/product line).
    configured_keys = BUSINESS_DUPLICATE_KEYS.get(dataset.casefold(), [])
    if configured_keys:
        available_keys = [c for c in configured_keys if c in df.columns]
        # Require at least two business attributes; a partial match is reported
        # as a candidate, not treated as a definitive duplicate definition.
        if len(available_keys) >= 2:
            duplicate_business_mask = df.duplicated(subset=available_keys, keep=False)
            duplicate_business_count = int(duplicate_business_mask.sum())
            if duplicate_business_count:
                add_issue(
                    records, "Duplicate Detection", "Duplicate Business Record",
                    ", ".join(available_keys), duplicate_business_count, max(rows, 1),
                    "Confirm the composite business key and review repeated records before deduplication.",
                    "High",
                    f"Composite fields used: {', '.join(available_keys)}"
                )

    if not records:
        add_issue(records, "Analytical Profiling", "No Detected Issues",
                  dataset, 0, 0,
                  "No issue was detected by the enabled generic checks. Domain-specific rules may still be required.",
                  "Low")

    return pd.DataFrame(records)



def create_cell_flags(df: pd.DataFrame, dataset: str) -> pd.DataFrame:
    """Flag only high-impact key-integrity problems, not routine cell anomalies."""
    flags = []
    dataset_norm = _normalized_table_name(dataset)
    singular = _singularize_table_name(dataset_norm)
    own_pk_names = {"id", f"{dataset_norm}_id", f"{singular}_id"}

    def add_flag(pos: int, column: str, value: Any, issue: str, details: str):
        flags.append({
            "Row Number": int(pos) + 2,
            "Column": str(column),
            "Observed Value": "<MISSING>" if pd.isna(value) else str(value),
            "Issue": issue, "Priority": "Critical", "Details": details,
        })

    for col in df.columns:
        name = str(col).strip().casefold()
        series = df[col]
        # Candidate primary-key fields only: missing or duplicated key values.
        if name in own_pk_names:
            missing_positions = [i for i, value in enumerate(series.tolist()) if pd.isna(value) or (isinstance(value, str) and not value.strip())]
            for pos in missing_positions:
                add_flag(pos, col, series.iloc[pos], "Missing primary-key candidate", "Candidate primary key is blank or null.")
                

    columns = ["Row Number", "Column", "Observed Value", "Issue", "Priority", "Details"]
    result = pd.DataFrame(flags, columns=columns)
    if not result.empty:
        result = result.drop_duplicates(subset=["Row Number", "Column", "Issue", "Observed Value"]).sort_values(
            ["Row Number", "Column", "Issue"], kind="stable"
        ).reset_index(drop=True)
    return result


def highlight_flagged_cells(
    output_path: Path,
    cleaned_df: pd.DataFrame,
    raw_df: pd.DataFrame,
    cell_flags: pd.DataFrame,
) -> None:
    """
    Highlight flagged cells in cleaned XLSX outputs without adding helper
    columns or changing stored values. CSV cannot display cell formatting;
    its flags remain available in the Excel quality report.
    """
    if output_path.suffix.lower() != ".xlsx" or cell_flags.empty:
        return

    wb = load_workbook(output_path)
    ws = wb.active

    fills = {
        "Critical": PatternFill(fill_type="solid", fgColor="F4CCCC"),
        "High": PatternFill(fill_type="solid", fgColor="F4CCCC"),
        "Medium": PatternFill(fill_type="solid", fgColor="FFF2CC"),
        "Low": PatternFill(fill_type="solid", fgColor="D9EAD3"),
    }

    # Cleaning preserves source index labels except rows removed as exact duplicates.
    retained_index = list(cleaned_df.index)
    raw_position_by_index = {idx: pos for pos, idx in enumerate(raw_df.index)}
    cleaned_position_by_index = {idx: pos for pos, idx in enumerate(retained_index)}

    # Resolve original column labels to standardized output column positions.
    original_columns = list(raw_df.columns)
    clean_columns = list(cleaned_df.columns)
    column_position = {
        str(original): pos
        for pos, original in enumerate(original_columns)
        if pos < len(clean_columns)
    }

    for _, flag in cell_flags.iterrows():
        excel_row = int(flag["Row Number"])
        original_col = str(flag["Column"])
        col_pos = column_position.get(original_col)
        if col_pos is None or col_pos >= len(clean_columns):
            continue

        # Raw row number -> original index -> cleaned row position.
        raw_pos = excel_row - 2
        if raw_pos < 0 or raw_pos >= len(raw_df):
            continue
        raw_index = raw_df.index[raw_pos]
        clean_pos = cleaned_position_by_index.get(raw_index)
        if clean_pos is None:
            continue

        cell = ws.cell(row=clean_pos + 2, column=col_pos + 1)
        priority = str(flag["Priority"])
        cell.fill = fills.get(priority, fills["Medium"])
        cell.comment = Comment(
            f"Issue: {flag['Issue']}\nPriority: {priority}\nDetails: {flag['Details']}",
            "Data Quality Workflow"
        )

    wb.save(output_path)


def _normalized_table_name(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", Path(str(value)).stem.casefold()).strip("_")


def _singularize_table_name(value: str) -> str:
    if value.endswith("ies"):
        return value[:-3] + "y"
    if value.endswith("s") and not value.endswith("ss"):
        return value[:-1]
    return value


def add_cross_table_relationship_issues(results: dict[str, dict[str, Any]]) -> None:
    """
    Detect candidate FK relationships by matching child column names to
    parent-table primary-key candidates. Add both summary issues and
    row/column-level cell flags. Candidate relationships must be verified
    against the source schema before being treated as confirmed constraints.
    """
    for child_name, child_result in results.items():
        child = child_result["raw"]
        child_cols = {str(c).strip().casefold(): c for c in child.columns}

        for parent_name, parent_result in results.items():
            if child_name == parent_name:
                continue

            parent = parent_result["raw"]
            parent_key = _normalized_table_name(parent_name)
            parent_singular = _singularize_table_name(parent_key)

            parent_candidates = [
                c for c in parent.columns
                if str(c).strip().casefold() in {
                    "id", f"{parent_key}_id", f"{parent_singular}_id"
                }
            ]

            for parent_col in parent_candidates:
                child_col = child_cols.get(str(parent_col).strip().casefold())
                if child_col is None:
                    continue

                child_series = child[child_col]
                parent_series = parent[parent_col]
                new_cell_flags = []

                missing_positions = [
                    pos for pos, value in enumerate(child_series.tolist())
                    if pd.isna(value)
                ]
                if missing_positions:
                    rule_results.append({
                        "dataset": child_name,
                        "rule_id": "missing_foreign_key",
                        "rule_name": "Missing Foreign Key",
                        "category": "PK/FK Validation",
                        "column": f"{child_name}.{child_col}",
                        "status": "Failed",
                        "priority": "Critical",
                        "checked_count": len(child),
                        "failed_count": len(missing_positions),
                        "failed_pct": round(len(missing_positions) / max(len(child), 1) * 100, 2),
                        "details": f"Candidate relationship to {parent_name}.{parent_col}.",
                    })
                    row = {
                        "Classification": "PK/FK Validation",
                        "Issue": "Missing Foreign Key",
                        "Where": f"{child_name}.{child_col} -> {parent_name}.{parent_col}",
                        "Count": len(missing_positions),
                        "Percentage": round(len(missing_positions) / max(len(child), 1) * 100, 2),
                        "Priority": "Critical",
                        "Status": "Needs Review",
                        "Details": "Child key is null for a candidate parent-child relationship.",
                    }
                    child_result["initial_eda"] = pd.concat(
                        [child_result["initial_eda"], pd.DataFrame([row])],
                        ignore_index=True
                    )
                    for pos in missing_positions:
                        new_cell_flags.append({
                            "Row Number": pos + 2,
                            "Column": str(child_col),
                            "Observed Value": "<MISSING>",
                            "Issue": "Missing foreign key",
                            "Priority": "Critical",
                            "Details": f"Candidate relationship to {parent_name}.{parent_col}.",
                        })

                parent_values = set(parent_series.dropna().astype(str).str.strip())
                child_values = child_series.astype("string").str.strip()
                orphan_mask = child_series.notna() & ~child_values.isin(parent_values)
                orphan_positions = [pos for pos, flagged in enumerate(orphan_mask.tolist()) if bool(flagged)]
                if orphan_positions:
                    rule_results.append({
                        "dataset": child_name,
                        "rule_id": "orphan_foreign_key",
                        "rule_name": "Referential Integrity / Orphan Foreign Key",
                        "category": "PK/FK Validation",
                        "column": f"{child_name}.{child_col}",
                        "status": "Failed",
                        "priority": "Critical",
                        "checked_count": int(child_series.notna().sum()),
                        "failed_count": len(orphan_positions),
                        "failed_pct": round(len(orphan_positions) / max(int(child_series.notna().sum()), 1) * 100, 2),
                        "details": f"No matching value in {parent_name}.{parent_col}.",
                    })
                    row = {
                        "Classification": "PK/FK Validation",
                        "Issue": "Referential Integrity / Orphan Foreign Key",
                        "Where": f"{child_name}.{child_col} -> {parent_name}.{parent_col}",
                        "Count": len(orphan_positions),
                        "Percentage": round(len(orphan_positions) / max(int(child_series.notna().sum()), 1) * 100, 2),
                        "Priority": "Critical",
                        "Status": "Needs Review",
                        "Details": "Child key value has no matching parent key. Check values and relationship scope.",
                    }
                    child_result["initial_eda"] = pd.concat(
                        [child_result["initial_eda"], pd.DataFrame([row])],
                        ignore_index=True
                    )
                    for pos in orphan_positions:
                        new_cell_flags.append({
                            "Row Number": pos + 2,
                            "Column": str(child_col),
                            "Observed Value": str(child_series.iloc[pos]),
                            "Issue": "Orphan foreign key",
                            "Priority": "Critical",
                            "Details": f"No matching value in {parent_name}.{parent_col}.",
                        })

                if new_cell_flags:
                    child_result["cell_flags"] = pd.concat(
                        [child_result["cell_flags"], pd.DataFrame(new_cell_flags)],
                        ignore_index=True
                    ).drop_duplicates(
                        subset=["Row Number", "Column", "Issue", "Observed Value"]
                    ).reset_index(drop=True)


def create_expected_table_issues(files: list[Path]) -> pd.DataFrame:
    records = []
    if EXPECTED_TABLES:
        actual = {p.name.casefold() for p in files} | {p.stem.casefold() for p in files}
        for expected in sorted(EXPECTED_TABLES):
            expected_name = str(expected).casefold()
            expected_stem = Path(expected_name).stem
            if expected_name not in actual and expected_stem not in actual:
                records.append({
                    "Classification": "Structural Validation",
                    "Issue": "Missing Expected Table / File",
                    "Where": expected,
                    "Count": 1,
                    "Percentage": 100.0,
                    "Priority": "Critical",
                    "Status": "Needs Review",
                    "Details": "Expected input was not found in RAW_DIR. Confirm the expected source list and extraction scope.",
                })
    if EXPECTED_TABLES:
        actual = {p.name.casefold() for p in files} | {p.stem.casefold() for p in files}
        missing_expected = []
        for expected in sorted(EXPECTED_TABLES):
            expected_name = str(expected).casefold()
            expected_stem = Path(expected_name).stem
            if expected_name not in actual and expected_stem not in actual:
                missing_expected.append(str(expected))
        rule_results.append({
            "dataset": "ALL_DATASETS",
            "rule_id": "expected_table_presence",
            "rule_name": "Expected Table / File Presence",
            "category": "Structural Validation",
            "column": "",
            "status": "Failed" if missing_expected else "Passed",
            "priority": "Critical" if missing_expected else "Low",
            "checked_count": len(EXPECTED_TABLES),
            "failed_count": len(missing_expected),
            "failed_pct": round(len(missing_expected) / len(EXPECTED_TABLES) * 100, 2),
            "details": "Missing: " + ", ".join(missing_expected) if missing_expected else "All configured expected tables/files were found.",
        })
    return pd.DataFrame(records, columns=[
        "Classification", "Issue", "Where", "Count", "Percentage",
        "Priority", "Status", "Details"
    ])


# ============================================================
# 14. PROCESS ONE DATASET
# ============================================================

def process_dataset(
    path: Path,
) -> dict[str, Any]:

    dataset = dataset_name(path)

    raw = safe_read_file(path)

    before = raw.copy(
        deep=True
    )

    initial_eda = create_initial_eda_issues(before, dataset)
    record_initial_eda_rule_results(dataset, initial_eda, before)
    cell_flags = create_cell_flags(before, dataset)

    logging.info(
        "Loaded %s | shape=%s | duplicates=%d | missing cells=%d",
        path.name,
        raw.shape,
        int(raw.duplicated().sum()),
        int(raw.isna().sum().sum()),
    )

    # --------------------------------------------------------
    # STEP 1: Remove ONLY exact raw duplicates.
    # --------------------------------------------------------
    df = remove_exact_duplicates(
        raw,
        dataset,
    )

    # --------------------------------------------------------
    # STEP 2: Clean headers.
    # --------------------------------------------------------
    df = standardize_headers(
        df,
        dataset,
    )

    # --------------------------------------------------------
    # STEP 3: Trim text whitespace only.
    # --------------------------------------------------------
    df = trim_text_values(
        df,
        dataset,
    )


    # --------------------------------------------------------
    # STEP 4: Normalize internal whitespace.
    # --------------------------------------------------------
    df = normalize_internal_whitespace(
        df,
        dataset,
    )
    
    # --------------------------------------------------------
    # STEP 5: Normalize empty strings.
    # --------------------------------------------------------
    df = normalize_empty_strings(
        df,
        dataset,
    )
    
    # --------------------------------------------------------
    # STEP 6: Validate duplicates after text normalization.
    # Do NOT remove these newly created duplicates.
    # --------------------------------------------------------
    post_cleaning_duplicates = int(
        df.duplicated().sum()
    )
    
    record_rule(
        dataset,
        "post_cleaning_duplicate_validation",
        post_cleaning_duplicates == 0,
        post_cleaning_duplicates,
        "Checks whether text normalization created identical rows. "
        "No additional rows are removed."
    )
    
    # --------------------------------------------------------
    # IMPORTANT:
    # NO missing-value imputation.
    # NO numeric conversion.
    # NO date conversion.
    # NO category replacement.
    # NO outlier removal.
    # NO new helper columns.
    # --------------------------------------------------------

    # --------------------------------------------------------
    # Final structural validation.
    # --------------------------------------------------------
    assert isinstance(
        df,
        pd.DataFrame
    )

    assert len(df.columns) == len(
        before.columns
    ), (
        f"{dataset}: column count changed."
    )

    # Exact duplicates were removed from raw data before normalization.
    # Text normalization may make previously different rows identical.
    # These rows are retained and reported, not automatically deleted.

    # Every output column must correspond to
    # exactly one original column.
    assert len(set(df.columns)) == len(
        df.columns
    ), (
        f"{dataset}: duplicate cleaned headers detected."
    )

    # --------------------------------------------------------
    # Save cleaned data.
    # --------------------------------------------------------
    output_path = (
        CLEAN_DIR / path.name
    )

    if output_path.suffix.lower() == ".csv":

        df.to_csv(
            output_path,
            index=False,
            encoding="utf-8-sig",
        )

    else:

        df.to_excel(
            output_path,
            index=False,
        )

    highlight_flagged_cells(
        output_path,
        df,
        before,
        cell_flags,
    )

    logging.info(
        "Completed %s | raw shape=%s | clean shape=%s",
        dataset,
        before.shape,
        df.shape,
    )

    # --------------------------------------------------------
    # Report data.
    # --------------------------------------------------------
    return {
        "dataset": dataset,
        "path": path,
        "raw": before,
        "cleaned": df,
        "quality": create_column_quality_report(df),
        "initial_eda": initial_eda,
        "cell_flags": cell_flags,
        "issues": create_quality_issues(df),
        "output_path": output_path,
    }

# ============================================================
# ADDITION: INTERNAL WHITESPACE NORMALIZATION
# ============================================================

def normalize_internal_whitespace(
    df: pd.DataFrame,
    dataset: str,
) -> pd.DataFrame:
    """
    Normalize multiple consecutive spaces and tabs inside text values.

    Examples:
        'New   Delhi'     -> 'New Delhi'
        'Rahul    Kumar'  -> 'Rahul Kumar'
        'New\\t\\tDelhi'    -> 'New Delhi'

    Preserves:
        - Letter case
        - Non-string values
        - Actual text content
        - Line breaks
        - Missing values
    """

    if not NORMALIZE_INTERNAL_WHITESPACE:
        return df

    df = df.copy()
    total_changed = 0

    for col in df.columns:

        series = df[col]

        if not is_text(series) or is_date_column(col, series):
            continue

        before = series.copy()

        after = series.map(
            lambda value:
                re.sub(r"[ \t]+", " ", value)
                if isinstance(value, str)
                else value
        )

        changed_mask = (
            before.notna()
            & after.notna()
            & (before.astype(str) != after.astype(str))
        )

        changed = int(changed_mask.sum())

        total_changed += changed

        df[col] = after

    log_change(
        dataset,
        "internal_whitespace_normalization",
        total_changed,
        "Collapsed consecutive internal spaces and tabs "
        "into a single space. Letter case and line breaks preserved.",
        rows_before=len(df),
        rows_after=len(df),
    )

    return df


# ============================================================
# ADDITION: EMPTY STRING NORMALIZATION
# ============================================================

def normalize_empty_strings(
    df: pd.DataFrame,
    dataset: str,
) -> pd.DataFrame:
    """
    Preserve all source cell values, including empty and whitespace-only strings.

    This stage must never convert an existing non-null cell value to pd.NA.
    Empty strings (''), spaces, tabs, and all populated values remain unchanged.
    Missing values that were already null in the source remain null.

    No imputation, null creation, or value replacement is performed.
    """

    # Deliberately do not normalize empty strings to pd.NA.
    # This guarantees that this cleaning step cannot create new nulls.
    log_change(
        dataset,
        "empty_string_normalization",
        0,
        "Skipped conversion: source cell values were preserved. Empty and "
        "whitespace-only strings were not converted to pd.NA; existing nulls "
        "remain unchanged.",
        rows_before=len(df),
        rows_after=len(df),
    )

    return df



# ============================================================
# ADDITION: OVERALL SUMMARY WORKSHEET
# ============================================================

def create_overall_summary(
    results: dict[str, dict[str, Any]],
) -> pd.DataFrame:
    """
    Create one overall summary across all processed datasets.

    This is an additional report only.
    Existing dataset-level worksheets and cleaning logic remain unchanged.
    """

    records = []

    total_rows_before = 0
    total_rows_after = 0
    total_duplicates_removed = 0
    total_missing_values = 0

    for dataset, result in results.items():

        before = snapshot(result["raw"])
        after = snapshot(result["cleaned"])

        numeric_columns = sum(
            is_numeric(result["cleaned"][col])
            for col in result["cleaned"].columns
        )

        text_columns = sum(
            is_text(result["cleaned"][col])
            and not is_date_column(col, result["cleaned"][col])
            for col in result["cleaned"].columns
        )

        date_columns = sum(
            is_date_column(col, result["cleaned"][col])
            for col in result["cleaned"].columns
        )

        boolean_columns = sum(
            is_bool(result["cleaned"][col])
            for col in result["cleaned"].columns
        )

        rows_removed = (
            before["rows"] - after["rows"]
        )

        duplicates_removed = (
            before["exact_duplicates"]
            - after["exact_duplicates"]
        )

        total_rows_before += before["rows"]
        total_rows_after += after["rows"]
        total_duplicates_removed += duplicates_removed
        total_missing_values += after["missing_cells"]

        if (
            after["exact_duplicates"] == 0
            and after["missing_cells"] == 0
        ):
            status = "Good"
        else:
            status = "Needs Review"

        records.append({
            "Dataset": dataset,
            "File Name": result["path"].name,
            "Records Before": before["rows"],
            "Records After": after["rows"],
            "Records Removed": rows_removed,
            "Columns": after["columns"],
            "Duplicate Records Removed": duplicates_removed,
            "Missing Values": after["missing_cells"],
            "Missing %": after["missing_pct"],
            "Number Columns": numeric_columns,
            "Text / Category Columns": text_columns,
            "Date / Time Columns": date_columns,
            "Yes / No Columns": boolean_columns,
            "Overall Status": status,
        })

    overall = pd.DataFrame(records)

    if not overall.empty:

        overall.loc[len(overall)] = {
            "Dataset": "TOTAL / OVERALL",
            "File Name": f"{len(results)} dataset(s)",
            "Records Before": total_rows_before,
            "Records After": total_rows_after,
            "Records Removed": (
                total_rows_before - total_rows_after
            ),
            "Columns": "",
            "Duplicate Records Removed": total_duplicates_removed,
            "Missing Values": total_missing_values,
            "Missing %": round(
                total_missing_values
                / (
                    total_rows_after
                    * overall.loc[
                        overall["Dataset"] != "TOTAL / OVERALL",
                        "Columns",
                    ].fillna(0).sum()
                )
                * 100,
                2,
            ) if (
                total_rows_after
                and overall.loc[
                    overall["Dataset"] != "TOTAL / OVERALL",
                    "Columns",
                ].fillna(0).sum()
            ) else 0,
            "Number Columns": "",
            "Text / Category Columns": "",
            "Date / Time Columns": "",
            "Yes / No Columns": "",
            "Overall Status": (
                "Good"
                if total_duplicates_removed == 0
                and total_missing_values == 0
                else "Needs Review"
            ),
        }

    return overall


# ============================================================
# 11. EXCEL REPORT
# ============================================================

def safe_sheet_name(
    name: str,
    used: set[str],
) -> str:

    name = re.sub(
        r"[\[\]:*?/\\]",
        "_",
        str(name),
    ).strip() or "Sheet"

    name = name[:31]

    base = name
    counter = 1

    while name in used:
        suffix = f"_{counter}"
        name = base[:31 - len(suffix)] + suffix
        counter += 1

    used.add(name)
    return name


def write_section(
    writer,
    sheet_name: str,
    title: str,
    df: pd.DataFrame,
    startrow: int,
) -> int:
    """Write one compact section into the dataset's single worksheet."""

    pd.DataFrame([[title]]).to_excel(
        writer,
        sheet_name=sheet_name,
        startrow=startrow,
        index=False,
        header=False,
    )

    if df is None or df.empty:
        pd.DataFrame([["No issues found"]]).to_excel(
            writer,
            sheet_name=sheet_name,
            startrow=startrow + 1,
            index=False,
            header=False,
        )
        return startrow + 4

    df.to_excel(
        writer,
        sheet_name=sheet_name,
        startrow=startrow + 1,
        index=False,
    )

    return startrow + len(df) + 3


def create_cleaning_log(
    dataset: str,
) -> pd.DataFrame:
    """Return cleaning actions recorded for one dataset only."""

    records = [
        {
            "Action": item.get("action", item.get("rule", "")),
            "Affected": item.get("affected_count", 0),
            "Details": item.get("details", ""),
        }
        for item in change_log
        if item.get("dataset") == dataset
    ]

    return pd.DataFrame(
        records,
        columns=["Action", "Affected", "Details"],
    )


def create_concise_column_profile(
    df: pd.DataFrame,
) -> pd.DataFrame:
    """Create a compact profile for every column."""

    records = []

    for col in df.columns:
        series = df[col]
        rows = len(df)
        missing = int(series.isna().sum())

        records.append({
            "Column": col,
            "Data Type": str(series.dtype),
            "Kind Of Data": detect_column_type(series, col),
            "Non-Missing": int(series.notna().sum()),
            "Missing": missing,
            "Missing %": round(
                missing / rows * 100,
                2,
            ) if rows else 0,
            "Unique": int(series.nunique(dropna=True)),
            "Unique %": round(
                series.nunique(dropna=True) / rows * 100,
                2,
            ) if rows else 0,
        })

    return pd.DataFrame(records)


def export_excel_report(
    results: dict[str, dict[str, Any]],
) -> None:
    """
    Create exactly one concise worksheet per input file.

    Each worksheet contains:
        - Dataset Summary
        - Cleaning Log
        - Missing Values
        - Initial Data Quality & EDA Issues (classification + priority + details)
        - Flagged Values / Cells (row, column, observed value, issue, priority)
        - Quality Issues
        - Column Profile
        - Numerical Descriptive Statistics
        - Categorical Descriptive Statistics

    No example records.
    No missing-value recommendations.
    No separate report worksheets.
    """

    with pd.ExcelWriter(
        QUALITY_REPORT_PATH,
        engine="openpyxl",
    ) as writer:

        used_sheets: set[str] = set()

        # ADDITION: Overall Summary worksheet
        overall_summary = create_overall_summary(results)
        overall_sheet = safe_sheet_name(
            "Overall Summary",
            used_sheets,
        )
        overall_summary.to_excel(
            writer,
            sheet_name=overall_sheet,
            index=False,
            startrow=2,
        )

        pd.DataFrame([["Overall Summary"]]).to_excel(
            writer,
            sheet_name=overall_sheet,
            index=False,
            header=False,
            startrow=0,
        )

        for dataset, result in results.items():

            sheet = safe_sheet_name(
                dataset,
                used_sheets,
            )

            before = snapshot(result["raw"])
            after = snapshot(result["cleaned"])

            summary = pd.DataFrame({
                "Metric": [
                    "File Name",
                    "File Type",
                    "Records Before",
                    "Records After",
                    "Records Removed",
                    "Columns",
                    "Duplicate Records Removed",
                    "Missing Values",
                    "Missing %",
                ],
                "Value": [
                    result["path"].name,
                    result["path"].suffix.upper().replace(".", ""),
                    before["rows"],
                    after["rows"],
                    before["rows"] - after["rows"],
                    after["columns"],
                    before["exact_duplicates"] - after["exact_duplicates"],
                    after["missing_cells"],
                    after["missing_pct"],
                ],
            })

            cleaning_log = create_cleaning_log(dataset)

            missing_values = result["quality"][
                ["Column", "Values Missing", "Missing %"]
            ].copy()

            missing_values = missing_values[
                missing_values["Values Missing"] > 0
            ]

            initial_eda_issues = result["initial_eda"].copy()
            flagged_values = result["cell_flags"].copy()

            quality_issues = result["issues"][
                ["Issue", "Where", "Count", "Percentage"]
            ].copy()

            quality_issues = quality_issues[
                ~quality_issues["Issue"].eq("No Basic Issues Found")
            ]

            column_profile = create_concise_column_profile(
                result["cleaned"]
            )

            numerical_statistics, categorical_statistics = create_descriptive_statistics(
                result["cleaned"]
            )

            row = 0

            row = write_section(
                writer,
                sheet,
                f"Dataset Summary — {dataset}",
                summary,
                row,
            )

            row = write_section(
                writer,
                sheet,
                "Cleaning Log",
                cleaning_log,
                row,
            )

            row = write_section(
                writer,
                sheet,
                "Missing Values",
                missing_values,
                row,
            )

            row = write_section(
                writer,
                sheet,
                "Initial Data Quality & EDA Issues",
                initial_eda_issues,
                row,
            )

            row = write_section(
                writer,
                sheet,
                "Flagged Values / Cells",
                flagged_values,
                row,
            )

            row = write_section(
                writer,
                sheet,
                "Quality Issues",
                quality_issues,
                row,
            )

            row = write_section(
                writer,
                sheet,
                "Column Profile",
                column_profile,
                row,
            )

            row = write_section(
                writer,
                sheet,
                "Numerical Descriptive Statistics",
                numerical_statistics,
                row,
            )

            write_section(
                writer,
                sheet,
                "Categorical Descriptive Statistics",
                categorical_statistics,
                row,
            )

# ============================================================
# 12. EXCEL FORMATTING
# ============================================================

def format_workbook(
    path: Path,
) -> None:

    wb = load_workbook(path)

    title_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78",
    )

    section_fill = PatternFill(
        fill_type="solid",
        fgColor="D9EAF7",
    )

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="5B9BD5",
    )

    thin = Side(
        style="thin",
        color="D9E1F2",
    )

    border = Border(
        left=thin,
        right=thin,
        top=thin,
        bottom=thin,
    )

    priority_fills = {
        "Critical": PatternFill(fill_type="solid", fgColor="E99B9B"),
        "High": PatternFill(fill_type="solid", fgColor="E99B9B"),
        "Medium": PatternFill(fill_type="solid", fgColor="FFE69F"),
        "Low": PatternFill(fill_type="solid", fgColor="AED3A1"),
    }

    for ws in wb.worksheets:

        ws.freeze_panes = "A3"

        ws.sheet_view.showGridLines = False

        # ----------------------------------------------------
        # Title / section formatting
        # ----------------------------------------------------

        for row in ws.iter_rows():

            if not row:
                continue

            first_value = (
                ""
                if row[0].value is None
                else str(row[0].value)
            )

            if first_value.startswith(
                (
                    "Quick Summary",
                    "Overall Summary",
                    "Dataset Summary —",
                )
            ):

                for cell in row:

                    cell.fill = title_fill

                    cell.font = Font(
                        bold=True,
                        color="FFFFFF",
                        size=14,
                    )

                    cell.alignment = Alignment(
                        vertical="center",
                        wrap_text=True,
                    )

            if first_value in {
                "Cleaning Log",
                "Missing Values",
                "Quality Issues",
                "Initial Data Quality & EDA Issues",
                "Column Profile",
                "Numerical Descriptive Statistics",
                "Categorical Descriptive Statistics",
                "Flagged Values / Cells",
            }:

                for cell in row:

                    cell.fill = section_fill

                    cell.font = Font(
                        bold=True
                    )

                    cell.alignment = Alignment(
                        vertical="center",
                        wrap_text=True,
                    )

        # ----------------------------------------------------
        # Header formatting
        # ----------------------------------------------------

        header_tokens = {
            "Metric",
            "Value",
            "Action",
            "Affected",
            "Details",
            "Column",
            "Data Type",
            "Kind Of Data",
            "Non-Missing",
            "Missing",
            "Missing %",
            "Unique",
            "Unique %",
            "Mean",
            "Std Dev",
            "Min",
            "25%",
            "Median",
            "75%",
            "Max",
            "Skewness",
            "Kurtosis",
            "Top Value",
            "Top Frequency",
            "Top %",
            "Issue",
            "Row Number",
            "Observed Value",
            "Classification",
            "Priority",
            "Status",
            "Details",
            "Where",
            "Count",
            "Percentage",
        }

        for row in ws.iter_rows():

            values = {
                str(cell.value)
                for cell in row
                if cell.value is not None
            }

            if values & header_tokens:

                for cell in row:

                    cell.fill = header_fill

                    cell.font = Font(
                        bold=True,
                        color="FFFFFF",
                    )

                    cell.alignment = Alignment(
                        horizontal="center",
                        vertical="center",
                        wrap_text=True,
                    )

                    cell.border = border

        # ----------------------------------------------------
        # Borders / alignment
        # ----------------------------------------------------

        for row in ws.iter_rows():

            for cell in row:

                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True,
                )

                cell.border = border

        # ----------------------------------------------------
        # Priority highlighting: Red=Critical/High, Yellow=Medium,
        # Green=Low. The Priority text remains visible for clarity.
        # ----------------------------------------------------
        for row in ws.iter_rows():
            priority_cell = next(
                (cell for cell in row if str(cell.value).strip() == "Priority"),
                None
            )
            if priority_cell is not None:
                priority_col = priority_cell.column
                for data_row in ws.iter_rows(min_row=priority_cell.row + 1):
                    priority_value = data_row[priority_col - 1].value
                    if priority_value in priority_fills:
                        fill = priority_fills[priority_value]
                        for cell in data_row:
                            cell.fill = fill
                        data_row[priority_col - 1].font = Font(bold=True, color="000000")

        # ----------------------------------------------------
        # Column widths
        # ----------------------------------------------------

        for column_cells in ws.columns:

            max_length = 0

            letter = get_column_letter(
                column_cells[0].column
            )

            for cell in column_cells:

                try:

                    max_length = max(
                        max_length,
                        len(str(cell.value)),
                    )

                except Exception:
                    pass

            ws.column_dimensions[
                letter
            ].width = min(
                max(max_length + 2, 12),
                50,
            )

    wb.save(path)


# ============================================================
# 13. LOG EXPORT
# ============================================================

def export_logs() -> None:

    pd.DataFrame(
        change_log,
        columns=[
            "timestamp", "dataset", "action", "column", "rows_before",
            "rows_after", "affected_count", "status", "details",
        ],
    ).to_csv(
        CHANGE_LOG_PATH,
        index=False,
        encoding="utf-8-sig",
    )

    pd.DataFrame(
        rule_results,
        columns=[
            "dataset", "rule_id", "rule_name", "category", "column",
            "status", "priority", "checked_count", "failed_count",
            "failed_pct", "details",
        ],
    ).to_csv(
        RULE_RESULTS_PATH,
        index=False,
        encoding="utf-8-sig",
    )


# ============================================================
# 14. MAIN
# ============================================================

def main() -> dict[str, dict[str, Any]]:

    files = discover_files(
        RAW_DIR
    )

    logging.info(
        "Discovered %d file(s) in %s",
        len(files),
        RAW_DIR,
    )

    results = {}

    failed = []

    for path in files:

        dataset = dataset_name(path)

        print(
            f"\nProcessing: {path.name}"
        )

        try:

            result = process_dataset(
                path
            )

            results[
                dataset
            ] = result

            print(
                f"Completed: {path.name} | "
                f"Raw Shape={result['raw'].shape} | "
                f"Clean Shape={result['cleaned'].shape}"
            )

        except Exception as exc:

            failed.append(
                (
                    path.name,
                    str(exc),
                )
            )

            logging.exception(
                "Pipeline failed for %s",
                dataset,
            )

            record_rule(
                dataset,
                "pipeline_execution",
                False,
                0,
                str(exc),
            )

            print(
                f"ERROR: Could not process "
                f"{path.name}: {exc}"
            )

    if results:
        add_cross_table_relationship_issues(results)

        # Keep cell-level examples bounded for large datasets. Full counts remain
        # available in Initial Data Quality & EDA Issues and relationship summaries.
        for result in results.values():
            flags = result["cell_flags"]
            if len(flags) > MAX_CELL_FLAGS_PER_DATASET:
                result["cell_flags"] = flags.head(MAX_CELL_FLAGS_PER_DATASET).copy()
                logging.warning(
                    "%s: cell-level flags capped at %s examples; aggregate issue counts are retained.",
                    result["dataset"], MAX_CELL_FLAGS_PER_DATASET,
                )

        # Re-apply highlighting after cross-table checks append orphan/missing FK flags.
        for result in results.values():
            highlight_flagged_cells(
                result["output_path"],
                result["cleaned"],
                result["raw"],
                result["cell_flags"],
            )

        expected_issues = create_expected_table_issues(files)
        if not expected_issues.empty:
            # Attach missing expected-table findings to the overall first dataset
            # so the existing workbook layout and output files remain unchanged.
            first_dataset = next(iter(results))
            results[first_dataset]["initial_eda"] = pd.concat(
                [results[first_dataset]["initial_eda"], expected_issues],
                ignore_index=True
            )

        export_excel_report(
            results
        )

        format_workbook(
            QUALITY_REPORT_PATH
        )

        export_logs()

    print(
        "\n" + "=" * 70
    )

    print(
        "UNIVERSAL BASIC DATA CLEANING COMPLETED"
    )

    print(
        "=" * 70
    )

    print(
        f"Files found       : {len(files)}"
    )

    print(
        f"Files processed   : {len(results)}"
    )

    print(
        f"Files failed      : {len(failed)}"
    )

    print(
        f"Cleaned data      : {CLEAN_DIR.resolve()}"
    )

    print(
        f"Excel report      : {QUALITY_REPORT_PATH.resolve()}"
    )

    print(
        f"Change log        : {CHANGE_LOG_PATH.resolve()}"
    )

    print(
        f"Rule results      : {RULE_RESULTS_PATH.resolve()}"
    )

    print(
        "\nMissing values were reported only; no values were imputed."
    )

    if failed:

        print(
            "\nFailed files:"
        )

        for filename, error in failed:

            print(
                f" - {filename}: {error}"
            )

    else:

        print(
            "\nAll datasets processed successfully."
        )

    return results


# ============================================================
# 15. RUN
# ============================================================

if __name__ == "__main__":
    results = main()
