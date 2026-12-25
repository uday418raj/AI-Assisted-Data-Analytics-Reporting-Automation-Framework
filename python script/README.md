# Python Scripts – End-to-End Data Analysis Automation

This folder contains 10 standalone Python scripts that automate selected data preparation, analysis, database, Power BI, and documentation tasks.

## Script inventory

| # | Script | Main purpose |
|---|---|---|
| 01 | `01_basic_data_cleaning_and_initial_eda_summary.py` | Reads CSV/XLSX/XLS files, applies configured basic cleaning, and creates initial EDA and data-quality reports. |
| 02 | `02_convert_transformed_excel_to_csv.py` | Converts each worksheet in an Excel workbook into a separate CSV file. |
| 03 | `03_final_eda_data_profiling.py` | Profiles final transformed datasets, validates data quality, creates distributions/charts, and reports candidate keys/relationships. |
| 04 | `04_mysql_data_preparation.py` | Prepares MySQL-compatible data types, schema/load SQL, and key/relationship validation outputs. |
| 05 | `05_sql_analysis_and_result_reporting.py` | Runs permitted read-only SQL statements and exports query results and execution logs. |
| 06 | `06_power_bulk_dax_measure.py` | Imports DAX measure definitions from Excel into a copy of a PBIP project. |
| 07 | `07_final_powerBI_dashboard_generator.py` | Generates Power BI report visuals from a dashboard design JSON and approved field mappings. |
| 08 | `08_md_to_pdf_converter.py` | Converts Markdown files to PDF through a supported browser workflow. |
| 09 | `09_large_csv_splitter.py` | Splits large CSV files in chunks to reduce memory usage. |
| 10 | `10_mysql_csv_uploader.py` | Uploads CSV rows in batches to an existing MySQL table. |

## Recommended execution order

For the main workflow, use:

```text
01 Basic Cleaning
      ↓
02 Excel-to-CSV (only when the transformation output is an Excel workbook)
      ↓
03 Final EDA
      ↓
04 MySQL Data Preparation
      ↓
05 SQL Analysis and Result Reporting
      ↓
06 Bulk DAX Measure Import
      ↓
07 Power BI Dashboard Generation
```

Scripts `08`, `09`, and `10` are supporting utilities. They can be run independently when their specific task is needed. The exact sequence and prerequisites depend on the project and available files.

## Inputs, outputs, and configuration

Each script contains a header describing its **PURPOSE**, **INPUT**, **OUTPUT**, **HOW TO USE**, and **IMPORTANT NOTES**. Read that header before execution.

- Scripts 01–05 and 09 include editable path or database settings. Search for `EDIT:` near the configuration section.
- Script 06 uses file dialogs to select the PBIP ZIP, DAX workbook, and output folder.
- Script 07 uses file dialogs to select the PBIP ZIP, dashboard design JSON, and output folder. It also requires review and approval of the generated field-mapping workbook.
- Script 08 uses GUI dialogs to select Markdown input and output folders. Browser paths can be configured in `BROWSER_PATHS`.
- Script 10 asks for the CSV path and MySQL connection/table details at runtime. The target database and table must already exist.

For the detailed purpose, inputs, outputs, and usage notes, see `README_Purpose_Inputs_Outputs_Usage.md`.

## Installation

Install only the dependencies required by the script you plan to use. Common dependencies include:

```bash
pip install pandas numpy openpyxl matplotlib mysql-connector-python markdown
```

Additional requirements may apply:

- Excel `.xlsx` processing: `openpyxl`
- MySQL connectivity: MySQL Server and `mysql-connector-python`
- Power BI automation: compatible Windows environment, Power BI Desktop, and PBIP project files
- Markdown-to-PDF: a supported browser (Microsoft Edge or Google Chrome) and the packages used by the script's rendering workflow

Check the script header and imports for the exact requirements. The command above is a common starting set, not a guarantee that every script is covered.

## Before running

1. Make a backup of source files and PBIP projects.
2. Update project paths and configuration values.
3. Confirm the input files and expected columns exist.
4. Confirm MySQL database/table names, schema, and permissions where applicable.
5. Run on a small sample first and inspect generated reports/logs.
6. Never commit passwords, API keys, private connection strings, or confidential data to GitHub.

## Important limitations

- The scripts are standalone utilities, not a single installed package or one-click application.
- Candidate keys and relationships from EDA require human validation.
- Script 05 is intended for read-only SQL analysis; review queries and database permissions before execution.
- Script 10 appends rows to the selected existing table. It does not perform automatic deduplication or upsert.
- Script 06 and 07 depend on the structure and compatibility of the supplied PBIP project.
- File paths and dependencies are environment-specific and may need adjustment.

## Validation status

The accompanying script documentation states that all 10 scripts passed Python syntax compilation (`py_compile`). This verifies Python syntax only. It does not guarantee successful execution with your local files, installed packages, MySQL server, Power BI project, or browser configuration.

## Related documentation

- `README_Purpose_Inputs_Outputs_Usage.md` – per-script purpose, input, output, and usage reference.
- `../prompt/README.md` – describes the prompt workflow that complements these scripts.
- `../README.md` – combined repository overview.
