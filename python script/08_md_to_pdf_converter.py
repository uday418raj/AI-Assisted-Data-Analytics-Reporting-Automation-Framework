# ============================================================
# MARKDOWN TO PDF CONVERTER
# ============================================================
# PURPOSE
# - Find Markdown (.md) files in a selected input folder.
# - Convert each Markdown file into a formatted PDF using the configured Markdown rendering and browser print-to-PDF workflow.
# - Apply configurable body, heading and code font sizes.
#
# INPUT
# - Selected at runtime through GUI: Markdown input folder and output parent folder.
# - Font sizes are configured near the top of the script: BODY_FONT_SIZE, HEADING_1_SIZE, HEADING_2_SIZE, HEADING_3_SIZE and CODE_FONT_SIZE.
#
# OUTPUT
# - Creates a Markdown_to_PDF_Output folder under the selected output parent folder.
# - One PDF is generated for each .md file in the selected input folder.
#
# HOW TO USE
# 1. Install markdown and confirm that a supported browser (Microsoft Edge or Google Chrome) is installed at one of the configured BROWSER_PATHS.
# 2. Run the script, select the Markdown input folder and output parent folder.
# 3. Review the generated PDFs and adjust font-size settings if required.
#
# IMPORTANT NOTES
# - Input/output paths are selected through GUI dialogs, not edited as fixed path variables.
# - If the browser is installed in a custom location, update BROWSER_PATHS in the script.
# ============================================================

from pathlib import Path
import markdown
import subprocess
import tempfile
import shutil
import tkinter as tk
from tkinter import filedialog

# ==========================================
# CONFIGURATION
# ==========================================

# Input/output folders are selected through GUI dialogs at runtime.
INPUT_FOLDER = None
OUTPUT_FOLDER = None

BODY_FONT_SIZE = 10
HEADING_1_SIZE = 16
HEADING_2_SIZE = 13
HEADING_3_SIZE = 12
CODE_FONT_SIZE = 9

# ==========================================
# SELECT INPUT AND OUTPUT FOLDERS
# ==========================================

def choose_folders():
    """Select the Markdown input folder and output parent folder."""

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    try:
        print("\nSelect the Markdown Input Folder...")
        input_folder = filedialog.askdirectory(
            title="Select Markdown Input Folder",
            mustexist=True
        )

        if not input_folder:
            raise RuntimeError("No Markdown input folder selected.")

        print("Select the Output Parent Folder...")
        output_parent = filedialog.askdirectory(
            title="Select Output Parent Folder",
            mustexist=True
        )

        if not output_parent:
            raise RuntimeError("No output parent folder selected.")

        return (
            Path(input_folder).expanduser().resolve(),
            Path(output_parent).expanduser().resolve()
        )

    finally:
        root.destroy()


def configure_output_folder(output_parent):
    """Create the dedicated PDF output folder under the selected parent."""

    output_folder = output_parent / "Markdown_to_PDF_Output"
    output_folder.mkdir(parents=True, exist_ok=True)
    return output_folder

# ==========================================
# DETECT BROWSER
# ==========================================

BROWSER_PATHS = [
    shutil.which("msedge"),
    shutil.which("chrome"),
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
]

BROWSER = next(
    (p for p in BROWSER_PATHS if p and Path(p).exists()),
    None
)

# ==========================================
# PROFESSIONAL REPORT CSS
# ==========================================

CSS = f"""
@page {{
    size: A4;
    margin: 12mm 14mm 15mm 14mm;

    @bottom-center {{
        content: "Page " counter(page) " of " counter(pages);
        font-size: 8pt;
        color: #777;
        font-family: Arial, sans-serif;
    }}
}}

* {{
    box-sizing: border-box;
}}

body {{
    font-family: Arial, Helvetica, sans-serif;
    font-size: {BODY_FONT_SIZE}pt;
    line-height: 1.4;
    color: #252525;
    margin: 0;
    padding: 0;
    overflow-wrap: break-word;
}}

p {{
    font-size: {BODY_FONT_SIZE}pt;
    line-height: 1.4;
    margin: 0 0 8pt 0;
    text-align: justify;
}}

h1 {{
    font-size: {HEADING_1_SIZE}pt;
    font-weight: bold;
    color: #17365D;
    margin: 0 0 14pt 0;
    padding-bottom: 6pt;
    border-bottom: 1.5px solid #4472C4;
    page-break-after: avoid;
}}

h2 {{
    font-size: {HEADING_2_SIZE}pt;
    font-weight: bold;
    color: #1F4E79;
    margin: 16pt 0 7pt 0;
    page-break-after: avoid;
}}

h3, h4 {{
    font-size: {HEADING_3_SIZE}pt;
    font-weight: bold;
    color: #333F50;
    margin: 12pt 0 6pt 0;
    page-break-after: avoid;
}}

h5, h6 {{
    font-size: 11pt;
    font-weight: bold;
    margin: 10pt 0 5pt 0;
    page-break-after: avoid;
}}

ul, ol {{
    font-size: {BODY_FONT_SIZE}pt;
    line-height: 1.4;
    padding-left: 20pt;
    margin: 4pt 0 9pt 0;
}}

li {{
    margin-bottom: 3pt;
    font-size: {BODY_FONT_SIZE}pt;
}}

table {{
    width: 100%;
    border-collapse: collapse;
    margin: 10pt 0 12pt 0;
    font-size: {BODY_FONT_SIZE}pt;
    page-break-inside: auto;
}}

thead {{
    display: table-header-group;
}}

tr {{
    page-break-inside: avoid;
    page-break-after: auto;
}}

th {{
    background-color: #D9EAF7;
    color: #17365D;
    font-weight: bold;
    text-align: left;
}}

th, td {{
    border: 0.5pt solid #B7C9D6;
    padding: 5pt 6pt;
    font-size: {BODY_FONT_SIZE}pt;
    vertical-align: top;
}}

pre {{
    font-family: Consolas, monospace;
    font-size: {CODE_FONT_SIZE}pt;
    line-height: 1.35;
    background: #F3F5F7;
    border: 0.5pt solid #D9DEE5;
    border-radius: 3pt;
    padding: 8pt;
    margin: 8pt 0 10pt 0;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
    page-break-inside: avoid;
}}

code {{
    font-family: Consolas, monospace;
    font-size: {CODE_FONT_SIZE}pt;
    background: #F1F3F5;
}}

pre code {{
    background: transparent;
    font-size: inherit;
}}

blockquote {{
    border-left: 3pt solid #4472C4;
    margin: 10pt 0;
    padding: 5pt 10pt;
    color: #555;
    background: #F7F9FC;
}}

img {{
    max-width: 100%;
    max-height: 230mm;
    height: auto;
    object-fit: contain;
}}

a {{
    color: #0563C1;
    text-decoration: none;
    overflow-wrap: anywhere;
}}

hr {{
    border: none;
    border-top: 1px solid #D9DEE5;
    margin: 12pt 0;
}}

strong {{
    font-weight: bold;
}}

em {{
    font-style: italic;
}}

"""

# ==========================================
# CONVERT MARKDOWN TO PDF
# ==========================================

def convert_md_to_pdf(md_file):

    try:

        if not BROWSER:
            raise FileNotFoundError(
                "Microsoft Edge or Google Chrome not found."
            )

        # Read Markdown
        md_content = md_file.read_text(encoding="utf-8")

        # Convert Markdown to HTML
        html_content = markdown.markdown(
            md_content,
            extensions=[
                "tables",
                "fenced_code",
                "codehilite",
                "sane_lists",
                "toc",
                "attr_list"
            ]
        )

        # Complete HTML
        html_document = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <style>
                {CSS}
            </style>
        </head>

        <body>
            {html_content}
        </body>
        </html>
        """

        pdf_file = OUTPUT_FOLDER / f"{md_file.stem}.pdf"

        # Temporary directory
        with tempfile.TemporaryDirectory() as temp_dir:

            temp_dir = Path(temp_dir)

            html_file = temp_dir / "document.html"
            profile_dir = temp_dir / "browser_profile"

            html_file.write_text(
                html_document,
                encoding="utf-8"
            )

            # Browser command
            command = [
                BROWSER,
                "--headless",
                "--disable-gpu",
                "--no-first-run",
                "--no-pdf-header-footer",
                f"--user-data-dir={profile_dir}",
                f"--print-to-pdf={pdf_file.resolve()}",
                html_file.resolve().as_uri()
            ]

            subprocess.run(
                command,
                check=True,
                capture_output=True,
                text=True,
                timeout=180
            )

        if not pdf_file.exists():
            raise RuntimeError("PDF generation failed.")

        print(
            f"SUCCESS: {md_file.name} -> {pdf_file.name}"
        )

    except Exception as e:

        print(f"ERROR: {md_file.name}: {e}")


# ==========================================
# MAIN EXECUTION
# ==========================================

def main():

    global INPUT_FOLDER
    global OUTPUT_FOLDER

    INPUT_FOLDER, output_parent = choose_folders()
    OUTPUT_FOLDER = configure_output_folder(output_parent)

    md_files = sorted(INPUT_FOLDER.glob("*.md"))

    if not md_files:
        print("No Markdown files found.")
        return

    if not BROWSER:
        print("ERROR: Chrome or Edge not installed.")
        return

    print(f"\nSelected Input Folder : {INPUT_FOLDER}")
    print(f"Selected Output Parent: {output_parent}")
    print(f"Generated Output Folder: {OUTPUT_FOLDER}")
    print(f"Total Markdown files: {len(md_files)}")
    print("Starting PDF conversion...\n")

    success = 0
    failed = 0

    for md_file in md_files:

        convert_md_to_pdf(md_file)

        pdf_file = OUTPUT_FOLDER / f"{md_file.stem}.pdf"

        if pdf_file.exists():
            success += 1
        else:
            failed += 1

    print("\n" + "=" * 45)
    print("PDF CONVERSION SUMMARY")
    print("=" * 45)
    print(f"Total Files : {len(md_files)}")
    print(f"Successful  : {success}")
    print(f"Failed      : {failed}")
    print(f"Output      : {OUTPUT_FOLDER}")
    print("=" * 45)


# ==========================================
# RUN
# ==========================================

if __name__ == "__main__":
    main()
