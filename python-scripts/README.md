# Python Scripts (Jupyter Notebooks)

This folder contains notebook-based utilities for the data analysis workflow.

| Notebook | Purpose |
|---|---|
| `01_basic_data_cleaning_and_initial_eda_summary.ipynb` | Initial cleaning and EDA summary for CSV/Excel inputs |
| `02_convert_transformed_excel_to_csv.ipynb` | Convert workbook worksheets into separate CSV files |
| `03_final_eda_data_profiling.ipynb` | Final data-quality validation and EDA profiling |
| `04_mysql_data_preparation.ipynb` | Prepare relationship and data types for MySQL |
| `05_sql_analysis_and_result_reporting.ipynb` | Run SQL analysis and produce result reports |
| `06_power_bulk_dax_measure.ipynb` | Bulk DAX measure automation |
| `07_final_powerBI_dashboard_generator.ipynb` | Generate a Power BI dashboard project from design inputs |
| `08_md_to_pdf_converter.ipynb` | Convert Markdown documents to PDF |
| `Large CSV Splitter.ipynb` | Split a large CSV into smaller CSV files |
| `mysql_csv_uploader.ipynb` | Upload CSV rows to an existing MySQL table in batches |
| `python_cleaning.ipynb` | Customer/transaction cleaning example; currently project-specific |

## How to use

1. Install Jupyter and the libraries required by the selected notebook.
2. Download or clone this repository.
3. Open the required `.ipynb` file in Jupyter.
4. Update all input/output paths and database settings.
5. Run cells in order and validate the generated outputs.

## Notes

- These are notebooks, not standalone `.py` command-line scripts.
- Some notebooks contain local Windows paths such as `D:/Projects/quick_commerce` or `D:/Projects/zara`. Replace them before execution.
- The Power BI automation notebooks may depend on Power BI Desktop and local components.
- Test on sample data or copies before processing production data.
- No raw datasets or generated reports are included here.
