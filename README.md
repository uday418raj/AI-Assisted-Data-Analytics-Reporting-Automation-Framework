# End-to-End Data Analysis Toolkit

An AI-assisted, Python-driven workflow for taking a data project from raw files through data preparation, MySQL analysis, Power BI dashboard generation, and final documentation.

This repository contains two connected components:

1. **Prompt** – a structured prompt series that guides the analysis workflow, defines inputs and outputs, and applies consistent data-governance rules.
2. **Python Scripts** – reusable automation scripts for data cleaning, EDA, MySQL preparation and analysis, Power BI automation, and supporting utilities.

The prompt and scripts are maintained in one repository because they support the same end-to-end workflow. The prompt defines the analytical process; the scripts automate selected technical tasks within that process.

## Repository structure

```text
End-to-End-Data-Analysis-Toolkit/
│
├── README.md
│
├── prompt/
│   ├── README.md
│   ├── Complete Data Analysis Prompt.docx
│   └── Complete Data Analysis Prompt.pdf
│
├── python script/
│   ├── README.md
│   ├── 01_basic_data_cleaning_and_initial_eda_summary.py
│   ├── 02_convert_transformed_excel_to_csv.py
│   ├── 03_final_eda_data_profiling.py
│   ├── 04_mysql_data_preparation.py
│   ├── 05_sql_analysis_and_result_reporting.py
│   ├── 06_power_bulk_dax_measure.py
│   ├── 07_final_powerBI_dashboard_generator.py
│   ├── 08_md_to_pdf_converter.py
│   ├── 09_large_csv_splitter.py
│   ├── 10_mysql_csv_uploader.py
│   └── README_Purpose_Inputs_Outputs_Usage.md
│
└── project_structure/
    ├── 01_data/
    │   ├── raw/
    │   ├── cleaned/
    │   ├── transformed/
    │   └── power_query_transformation.xlsx
    ├── 02_python/
    ├── 03_mysql/
    ├── 04_power_bi/
    │   ├── dashboard.pbix
    │   └── project/
    ├── 05_excel/
    │   ├── charts/
    │   ├── logs/
    │   └── reports/
    ├── 06_presentation/
    └── 07_documentation/
```

> `project_structure/` is a sample project workspace layout. The folders are intended to hold project-specific inputs and outputs. Do not upload confidential, licensed, or oversized raw/clean datasets to a public repository.

## Workflow overview

### Prompt workflow

The prompt document defines a sequence of analytical stages, including data readiness, business questions, SQL query engineering, insight development, Power BI semantic modelling and DAX, dashboard design, storytelling, presentation, and project handover. Follow the exact step sequence and required-input instructions in the prompt document.

The prompt uses a project context block so project-specific details can be changed without rewriting the full prompt series. It also establishes rules for using supplied data, validating relationships, documenting assumptions, and not claiming that queries or results were verified unless execution evidence is available.

### Python automation workflow

| Script | Purpose |
|---|---|
| `01_basic_data_cleaning_and_initial_eda_summary.py` | Basic file cleaning, initial profiling, data-quality report, and change/rule logs. |
| `02_convert_transformed_excel_to_csv.py` | Exports each worksheet in an Excel workbook as a separate CSV. |
| `03_final_eda_data_profiling.py` | Final EDA, quality validation, distributions, charts, and candidate key/relationship evidence. |
| `04_mysql_data_preparation.py` | Prepares MySQL data types, schema/load SQL, key and relationship checks, and load-mode instructions. |
| `05_sql_analysis_and_result_reporting.py` | Executes permitted read-only SQL analysis and exports query results and execution logs. |
| `06_power_bulk_dax_measure.py` | Imports DAX measures into a copied PBIP project. |
| `07_final_powerBI_dashboard_generator.py` | Generates a Power BI report layout from a dashboard design JSON and approved field mappings. |
| `08_md_to_pdf_converter.py` | Converts Markdown files to PDF using a browser-based print workflow. |
| `09_large_csv_splitter.py` | Splits large CSV files in chunks to limit memory usage. |
| `10_mysql_csv_uploader.py` | Appends CSV rows to an existing MySQL table in batches. |

Recommended core sequence: **01 → 02 (when Excel-to-CSV conversion is needed) → 03 → 04 → 05 → 06 → 07**. Scripts 08–10 are supporting utilities and can be used when required. Check the individual script documentation for prerequisites and exact inputs/outputs.

## Requirements

Requirements vary by script. Common packages include:

- Python 3
- `pandas`
- `numpy`
- `openpyxl`
- `matplotlib`
- `mysql-connector-python`
- `markdown`

Some workflows also require MySQL 8.0, Power BI Desktop/PBIP files, a supported browser such as Microsoft Edge or Google Chrome, and Windows-specific file-dialog or Power BI project support. Install only the dependencies required by the script you intend to run.

## Getting started

1. Clone or download this repository.
2. Read `prompt/README.md` to understand the prompt workflow.
3. Read `python script/README.md` before running any automation script.
4. Copy the `project_structure/` layout for a new project, or create an equivalent workspace.
5. Update the `EDIT:` configuration paths and project-specific settings inside the relevant scripts.
6. Install the required dependencies and confirm that the required services/files are available.
7. Test with a small, non-production sample before processing full datasets.

## Important limitations and safe use

- The scripts are configurable tools, not a zero-configuration application. Review paths, database settings, file formats, and dependencies before running.
- Candidate primary keys and relationships generated during profiling are evidence for review, not automatically approved database constraints.
- SQL execution is intended for read-only analysis in Script 05. Review every query and database permission before use.
- Script 10 appends rows to an existing table. It does not automatically deduplicate rows or perform an upsert.
- Power BI automation depends on compatible PBIP/PBIR project structures and correctly approved field mappings.
- Syntax validation alone does not guarantee successful execution in every local environment.

## Data and credentials

Do not commit database passwords, API keys, private connection strings, customer information, or confidential business data. Use environment variables or secure runtime prompts for credentials. Keep large datasets outside GitHub when they exceed repository limits or should not be public; publish a small synthetic/sample dataset or a data dictionary instead.

## Validation status

The accompanying Python script documentation reports that the 10 scripts passed Python syntax compilation (`py_compile`). This confirms syntax only. It is not an end-to-end execution test and does not verify local paths, package availability, database connectivity, Power BI compatibility, browser setup, or results on a particular dataset.

## License

No license is currently specified. Unless a license is added, others do not automatically receive permission to reuse, modify, or distribute this code. Add a suitable license before inviting public reuse.

## Author

Add your name, GitHub profile, and contact/portfolio links here.
