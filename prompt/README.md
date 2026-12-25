# Prompt – End-to-End Data Analysis Workflow

This folder contains the complete prompt document for guiding an AI-assisted data analysis project through a defined sequence of stages.

## Files

- `Complete Data Analysis Prompt.docx` – editable version of the prompt series.
- `Complete Data Analysis Prompt.pdf` – reading and reference version.

## What the prompt is designed to do

The prompt series provides a structured process for analysing a project using the files and evidence supplied by the user. It covers the stages described in the source document, including:

- Data readiness review
- Business questions and KPI feasibility
- SQL query engineering
- Business insights and decision intelligence
- Power BI semantic model and DAX measures
- Dashboard architecture and JSON design
- Data storytelling and business narrative
- Executive presentation
- Project handover and portfolio preparation

Use the exact stage names, step order, required/optional inputs, output filenames, and restrictions defined in `Complete Data Analysis Prompt`. The prompt document is the source of truth for the detailed workflow.

## How to use

1. Open the DOCX or PDF prompt.
2. At the beginning of a new project, complete the `PROJECT CONTEXT` fields, such as project name, domain, audience, currency, language, SQL dialect, fiscal-year start, and any design notes.
3. Provide the AI with the required project files for the relevant step.
4. Follow each step's `Required`, `Optional`, and `Do not read` instructions.
5. Complete the stated human approval checkpoints and execute SQL where the prompt requires actual query results.
6. Keep generated output filenames and IDs consistent across the workflow.

## Important operating rules

- Supply the actual project files needed by each step; do not expect the prompt to infer missing data.
- Treat inferred keys and relationships as candidates until validated.
- Do not accept invented metrics, table names, columns, benchmarks, causes, or query results.
- Review assumptions and open decisions before moving to dependent steps.
- A prompt response is not proof that SQL ran or that a dashboard was successfully generated. Verify execution outputs separately.

## Relationship to the Python scripts

The prompt defines the analytical workflow and expected deliverables. The Python scripts in the sibling `python script/` folder automate selected tasks such as cleaning, EDA, MySQL preparation, SQL result reporting, DAX import, and dashboard generation. The prompt and scripts are complementary; they are not interchangeable, and not every prompt stage is automated by a Python script.

For script prerequisites and exact input/output details, see `../python script/README.md` and `README_Purpose_Inputs_Outputs_Usage.md` in the Python folder.
