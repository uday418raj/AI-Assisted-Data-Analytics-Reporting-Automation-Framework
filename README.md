# AI-Assisted Data Analytics \& Reporting Automation Framework

A reusable, AI-assisted data analysis workflow combining a prompt framework with Python/Jupyter automation for data preparation, profiling, MySQL analysis, Power BI modelling and dashboard generation.

## Repository structure

```text
AI-Assisted Data Analytics \& Reporting Automation Framework/
├── prompts/
│   ├── complete data analysis prompt.docx
│   └── complete data analysis prompt.pdf
├── python-scripts/
│   ├── 01\_basic\_data\_cleaning\_and\_initial\_eda\_summary.ipynb
│   ├── 02\_convert\_transformed\_excel\_to\_csv.ipynb
│   ├── 03\_final\_eda\_data\_profiling.ipynb
│   ├── 04\_mysql\_data\_preparation.ipynb
│   ├── 05\_sql\_analysis\_and\_result\_reporting.ipynb
│   ├── 06\_power\_bulk\_dax\_measure.ipynb
│   ├── 07\_final\_powerBI\_dashboard\_generator.ipynb
│   ├── 08\_md\_to\_pdf\_converter.ipynb
│   ├── Large CSV Splitter.ipynb
│   ├── mysql\_csv\_uploader.ipynb
│   └── python\_cleaning.ipynb
├── README.md
└── .gitignore
```

## Workflow overview

1. **Prompt framework:** use the project context block and the Step 0–8 prompts in sequence. The framework defines required inputs, outputs, IDs, validation rules and hand-offs between stages.
2. **Initial cleaning and EDA:** inspect raw CSV/Excel data, standardize headers and create an initial quality/EDA summary.
3. **Excel-to-CSV conversion:** export workbook sheets as individual CSV files.
4. **Final EDA and profiling:** validate prepared data and generate profiling outputs.
5. **MySQL preparation and loading:** prepare table structures/data types and load CSV data in batches.
6. **SQL analysis:** execute approved SQL analysis and report query results.
7. **Power BI automation:** generate/bulk insert DAX measures and build a dashboard project from the supplied design inputs.
8. **Utilities:** split large CSVs and convert Markdown reports to PDF.

See the README files inside `prompts/` and `python-scripts/` for details.

## Requirements

* Python 3.10+ (check individual notebooks for library/API compatibility)
* Jupyter Notebook or JupyterLab
* Common libraries used across notebooks may include `pandas`, `numpy`, `openpyxl`, `mysql-connector-python`, `markdown` and other notebook-specific dependencies.
* MySQL 8.0+ for database workflows.
* Power BI Desktop for Power BI/PBIP workflows. Some automation steps may require additional local Power BI/.NET components.

Install only the dependencies required by the notebook you intend to run. The notebooks do not share one guaranteed, tested environment.

## Before running

* Open each notebook and update its input/output folder paths for your machine.
* The current notebooks contain example paths such as `D:/Projects/quick\_commerce` and `D:/Projects/zara`; these are not portable paths.
* Confirm database name, table names, data types and connection settings before loading data.
* Run on a copy of your data first. Keep raw data unchanged.
* Do not commit datasets, database passwords, API keys, personal information, or generated files containing confidential records.

## Important limitations

* This repository contains Jupyter notebooks (`.ipynb`), not a packaged Python application or a tested pip-installable library.
* The notebooks are provided as a toolkit/reference workflow. They have not been represented as fully tested end-to-end on every dataset or machine.
* `python\_cleaning.ipynb` currently contains project-specific customer/transaction file paths and should be adapted before reuse.
* Prompt-generated analysis must be validated against actual data and query results. Never treat an AI-generated query or insight as verified until executed and checked.

## Suggested use

Start with the prompt framework to define the project context and required outputs. Then use the relevant notebooks for data preparation and automation. You do not need to run every notebook for every project.

## License

No license has been added. Unless you add a license, others do not automatically receive permission to reuse, modify or distribute this repository.

