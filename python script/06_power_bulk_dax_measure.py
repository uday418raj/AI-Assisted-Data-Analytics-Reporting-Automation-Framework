
# ============================================================
# POWER BI BULK DAX MEASURE CREATOR
# ============================================================
# PURPOSE
# - Import DAX measure definitions from an Excel workbook into a copied PBIP project.
# - Detect the worksheet/header row and common aliases for Measure Name, DAX Formula and source table mappings.
# - Create or use a dedicated DAX Measures table and validate mapped source tables where configured.
# - Keep the source PBIP ZIP unchanged and create a separate output project.
#
# INPUT
# - Selected at runtime through file dialogs: existing PBIP project ZIP, DAX Measures Excel workbook and output parent folder.
# - Excel workbook must contain separate Measure Name and DAX Formula/DAX Expression columns; source table mapping is recommended.
#
# OUTPUT
# - A new PBIP project under the selected output parent folder: PBIP_DAX_Automation_Output.
# - The script's generated logs/reports and updated model files are written within its output structure.
#
# HOW TO USE
# 1. Install pandas and openpyxl; use a Windows environment with Power BI Desktop/PBIP project files available.
# 2. Run the script and select the PBIP ZIP, DAX measures workbook and output parent folder when prompted.
# 3. Review MIGRATE_EXISTING_MEASURES and REQUIRE_MAPPED_TABLES_TO_EXIST before running.
# 4. Open and validate the generated PBIP project in Power BI Desktop.
#
# IMPORTANT NOTES
# - No hard-coded input file paths are required; file dialogs collect the paths at runtime.
# - MIGRATE_EXISTING_MEASURES defaults to True. Moving measures can affect existing report references, so back up and validate the model.
# ============================================================
import json
import os
import re
import sys
import time
import subprocess
import socket
import tempfile
import shutil
import zipfile
from pathlib import Path
import tkinter as tk
from tkinter import filedialog

import pandas as pd

# ============================================================
# UNIVERSAL POWER BI BULK DAX MEASURE CREATOR
# - Select an existing PBIP project ZIP and DAX Measures workbook
# - Detect worksheet, header row and common column aliases
# - Create/use one dedicated measures table (default: Measures)
# - Store every imported measure in that table
# - Keep original table mapping for source-table validation
# - Extracts a safe project copy; original ZIP remains unchanged
# - Does not require Tabular Editor
# ============================================================

# -------------------------- SETTINGS -------------------------

MEASURES_TABLE_NAME = "DAX Measures"

# Move existing same-named measures from their old Home Tables into
# the dedicated Measures table. This is needed if an earlier script already
# created them in fact/dimension tables. Back up the PBIX before enabling.
# Moving measures can affect report visuals or model references.
MIGRATE_EXISTING_MEASURES = True

# If True, every table listed in the Excel mapping column must exist.
# If no mapping column is found, the script will still import measures,
# but it cannot perform this source-table existence check.
REQUIRE_MAPPED_TABLES_TO_EXIST = True

# ---------------------- FILE PICKERS -------------------------

def choose_files():
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    print("\nSelect the existing PBIP project ZIP...")
    pbip_zip = filedialog.askopenfilename(
        title="Select Existing PBIP Project ZIP",
        filetypes=[("ZIP files", "*.zip"), ("All files", "*.*")]
    )
    if not pbip_zip:
        raise RuntimeError("No PBIP project ZIP selected.")

    print("Select the DAX Measures Excel workbook...")
    excel_path = filedialog.askopenfilename(
        title="Select DAX Measures Excel workbook",
        filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")]
    )
    if not excel_path:
        raise RuntimeError("No Excel workbook selected.")

    print("Select an output parent folder...")
    output_parent = filedialog.askdirectory(
        title="Select Output Parent Folder",
        mustexist=True
    )
    if not output_parent:
        raise RuntimeError("No output folder selected.")

    root.destroy()
    return (
        Path(pbip_zip).expanduser().resolve(),
        Path(excel_path).expanduser().resolve(),
        Path(output_parent).expanduser().resolve()
    )


def extract_and_copy_pbip_project(zip_path: Path, output_parent: Path):
    """
    Validate a PBIP ZIP, extract it into a temporary directory, and copy the
    project into a new output folder. The source ZIP is never modified.
    """
    output_root = output_parent / "PBIP_DAX_Automation_Output"
    if output_root.exists():
        raise FileExistsError(
            f"Output folder already exists:\n{output_root}\n"
            "Rename/move it or choose another parent folder. "
            "The script will not overwrite an existing output."
        )

    temp_extract = Path(tempfile.mkdtemp(prefix="PBIP_DAX_Extract_"))
    try:
        with zipfile.ZipFile(zip_path, "r") as zf:
            bad_member = zf.testzip()
            if bad_member:
                raise RuntimeError(f"ZIP integrity check failed at: {bad_member}")
            zf.extractall(temp_extract)

        pbip_files = list(temp_extract.rglob("*.pbip"))
        if len(pbip_files) != 1:
            raise RuntimeError(
                f"Expected exactly one .pbip file inside the ZIP; found {len(pbip_files)}."
            )

        source_pbip = pbip_files[0]
        source_root = source_pbip.parent
        report_dirs = list(source_root.glob("*.Report"))
        model_dirs = list(source_root.glob("*.SemanticModel"))

        if len(report_dirs) != 1 or len(model_dirs) != 1:
            raise RuntimeError(
                "The PBIP project must contain exactly one .Report and one "
                ".SemanticModel directory beside the .pbip file."
            )

        output_root.mkdir(parents=True)
        copied_project = output_root / source_root.name
        shutil.copytree(source_root, copied_project)

        copied_pbip = copied_project / source_pbip.name
        copied_model_dirs = list(copied_project.glob("*.SemanticModel"))
        if len(copied_model_dirs) != 1 or not copied_pbip.is_file():
            raise RuntimeError("Copied PBIP project validation failed.")

        return output_root, copied_project, copied_pbip
    except Exception:
        shutil.rmtree(output_root, ignore_errors=True)
        raise
    finally:
        shutil.rmtree(temp_extract, ignore_errors=True)


# ------------------ EXCEL HEADER DETECTION -------------------

def normalize_header(value):
    value = str(value).strip().lower()
    value = re.sub(r"[\s_\-]+", " ", value)
    value = re.sub(r"[^a-z0-9 ]", "", value)
    return re.sub(r"\s+", " ", value).strip()


ALIASES = {
    "measure_name": {
        "measure name", "measure", "name"
    },
    "formula": {
        "dax formula", "dax expression", "measure formula",
        "expression", "formula", "dax"
    },
    "tables": {
        "original table names", "original table name",
        "source table s", "source tables", "source table",
        "table names", "table name", "related tables", "tables"
    },
}


def detect_columns(row_values):
    normalized = [normalize_header(v) for v in row_values]
    found = {}

    for field, aliases in ALIASES.items():
        for idx, header in enumerate(normalized):
            if header in aliases:
                found[field] = idx
                break

    # A formula column is mandatory. A separate measure-name column is
    # preferred and is required for the workbook's normal tabular structure.
    if "formula" in found:
        return found

    return None


def load_measures_from_workbook(excel_path):
    workbook = pd.ExcelFile(excel_path)
    candidates = []

    for sheet_name in workbook.sheet_names:
        raw = pd.read_excel(
            excel_path,
            sheet_name=sheet_name,
            header=None,
            dtype=object
        )

        # Search the first 40 rows for a header row.
        scan_limit = min(len(raw), 40)
        for row_idx in range(scan_limit):
            mapping = detect_columns(raw.iloc[row_idx].tolist())
            if mapping:
                candidates.append((sheet_name, row_idx, mapping, raw))
                break

    if not candidates:
        raise ValueError(
            "Could not detect the required columns. The workbook must contain "
            "a Measure Name column and a DAX Formula/DAX Expression column. "
            "A source-table mapping column is recommended but optional."
        )

    # Prefer a worksheet explicitly named DAX Measures, then first valid sheet.
    selected = next(
        (c for c in candidates if normalize_header(c[0]) == "dax measures"),
        candidates[0]
    )

    sheet_name, header_idx, mapping, raw = selected

    if "measure_name" not in mapping:
        raise ValueError(
            f"Worksheet '{sheet_name}' contains a DAX formula column but no "
            "'Measure Name' column. Add a separate Measure Name column; "
            "do not combine the measure name and DAX expression."
        )

    records = []

    for row_idx in range(header_idx + 1, len(raw)):
        row = raw.iloc[row_idx]

        # Read measure name and DAX expression from their own Excel columns.
        raw_measure_name = row.iloc[mapping["measure_name"]]
        raw_dax_expression = row.iloc[mapping["formula"]]

        if pd.isna(raw_measure_name) or pd.isna(raw_dax_expression):
            continue

        measure_name = str(raw_measure_name).strip()
        formula = str(raw_dax_expression).strip()

        if not measure_name or not formula:
            continue

        # Ignore repeated header rows and obvious non-measure rows.
        if normalize_header(measure_name) in {
            "measure name", "measure", "name"
        }:
            continue

        original_tables = ""
        if "tables" in mapping:
            value = row.iloc[mapping["tables"]]
            if not pd.isna(value):
                original_tables = str(value).strip()

        # Accept common separators for multiple mapped tables.
        table_names = [
            x.strip().strip("'").strip('"')
            for x in re.split(r"[,;\n|]+", original_tables)
            if x.strip()
        ]

        records.append({
            "Measure Name": measure_name,
            "DAX Formula": formula,
            "Original Table Names": original_tables,
            "Mapped Tables": table_names,
            "Excel Sheet": sheet_name,
            "Excel Row": row_idx + 1,
        })

    if not records:
        raise ValueError("No valid measure rows found in the detected worksheet.")

    # Case-insensitive duplicate check on the actual Measure Name column.
    name_counts = {}
    for record in records:
        key = record["Measure Name"].strip().casefold()
        name_counts.setdefault(key, []).append(record["Excel Row"])

    duplicates = {
        name: rows for name, rows in name_counts.items() if len(rows) > 1
    }

    if duplicates:
        details = "; ".join(
            f"{name!r} (Excel rows: {', '.join(map(str, rows))})"
            for name, rows in sorted(duplicates.items())
        )
        raise ValueError(
            "Duplicate measure names found in the Excel workbook: " + details
        )

    print(f"Detected worksheet : {sheet_name}")
    print(f"Detected header row: {header_idx + 1}")
    print(f"Detected columns   : {mapping}")
    print(f"Measures found     : {len(records)}")
    if "tables" not in mapping:
        print("WARNING: No source-table mapping column found; table checks will be skipped.")

    return records


# ----------------------- LOCAL PORT ---------------------------

def read_port_file(port_file):
    """Read msmdsrv.port.txt across UTF-8 and UTF-16 Power BI variants."""
    raw = port_file.read_bytes()

    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw.decode("utf-16").strip()
    elif b"\x00" in raw:
        # Power BI Store App may write UTF-16 LE without a BOM.
        text = raw.decode("utf-16-le").strip()
    else:
        text = raw.decode("utf-8-sig").strip()

    # Remove any stray nulls/whitespace before integer conversion.
    text = text.replace("\x00", "").strip()
    return int(text)


def is_port_reachable(port, timeout=3):
    """Check loopback addresses because Windows may resolve localhost differently."""
    for host in ("127.0.0.1", "localhost", "::1"):
        try:
            with socket.create_connection((host, port), timeout=timeout):
                return host
        except OSError:
            continue
    return None


def find_powerbi_port(timeout=240):
    """Find the active Power BI Desktop local Analysis Services port.

    Supports Store App and MSI installations, and both UTF-8 and UTF-16
    msmdsrv.port.txt files. Only returns a port after a successful TCP check.
    """
    user_profile = Path.home()
    local_app_data = Path(
        os.environ.get("LOCALAPPDATA", str(user_profile / "AppData" / "Local"))
    )

    workspace_roots = [
        user_profile / "Microsoft" / "Power BI Desktop Store App" / "AnalysisServicesWorkspaces",
        local_app_data / "Microsoft" / "Power BI Desktop" / "AnalysisServicesWorkspaces",
        local_app_data / "Microsoft" / "Power BI Desktop Store App" / "AnalysisServicesWorkspaces",
        local_app_data / "Packages" / "Microsoft.MicrosoftPowerBIDesktop_8wekyb3d8bbwe"
        / "LocalState" / "AnalysisServicesWorkspaces",
        local_app_data / "Packages" / "Microsoft.MicrosoftPowerBIDesktop_8wekyb3d8bbwe"
        / "LocalCache" / "Microsoft" / "Power BI Desktop" / "AnalysisServicesWorkspaces",
    ]

    start = time.time()
    last_diagnostics = []

    while time.time() - start < timeout:
        port_files = []
        for root in workspace_roots:
            if root.exists():
                try:
                    port_files.extend(
                        root.glob("AnalysisServicesWorkspace_*/Data/msmdsrv.port.txt")
                    )
                except OSError:
                    pass

        port_files = [p for p in port_files if p.is_file()]
        port_files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
        last_diagnostics = []

        for port_file in port_files:
            try:
                port = read_port_file(port_file)
                if not 1 <= port <= 65535:
                    last_diagnostics.append(f"Invalid port in {port_file}: {port}")
                    continue

                reachable_host = is_port_reachable(port)
                if reachable_host:
                    print(f"Detected workspace: {port_file}")
                    print(f"Detected Power BI local port: {port}")
                    print(f"TCP connection verified through: {reachable_host}")
                    return port

                last_diagnostics.append(
                    f"Port {port} from {port_file} was not reachable on loopback."
                )
            except (OSError, UnicodeError, ValueError) as exc:
                last_diagnostics.append(f"Could not read {port_file}: {exc}")

        time.sleep(2)

    searched = "\n".join(str(p) for p in workspace_roots)
    details = "\n".join(last_diagnostics[-10:]) or "No port files were found."
    raise TimeoutError(
        "Power BI local Analysis Services port was not reachable. "
        "Keep the copied PBIP project fully loaded in Power BI Desktop and retry.\n\n"
        "Searched workspace roots:\n" + searched +
        "\n\nLast diagnostics:\n" + details
    )

# --------------------- POWERSHELL / TOM ------------------------

def write_tom_executor(output_dir):
    ps_path = output_dir / "tom_executor.ps1"

    ps_code = r'''
param(
    [Parameter(Mandatory=$true)][string]$Port,
    [Parameter(Mandatory=$true)][string]$InputJson,
    [Parameter(Mandatory=$true)][string]$MeasuresTableName,
    [Parameter(Mandatory=$true)][string]$MigrateExisting,
    [Parameter(Mandatory=$true)][string]$RequireMappedTablesToExist
)

# Python passes command-line values as strings. Parse them explicitly instead
# of asking PowerShell's parameter binder to coerce "true"/"false" to Boolean.
$MigrateExisting = [System.Convert]::ToBoolean($MigrateExisting)
$RequireMappedTablesToExist = [System.Convert]::ToBoolean($RequireMappedTablesToExist)

$ErrorActionPreference = "Stop"
$ErrorView = "NormalView"

# Print the real PowerShell/TOM exception, including inner exception and stack.
trap {
    Write-Host ""
    Write-Host "========== POWERSHELL / TOM ERROR DETAILS ==========" -ForegroundColor Red
    Write-Host ("Message: " + $_.Exception.Message) -ForegroundColor Red
    if ($_.Exception.InnerException) {
        Write-Host ("Inner exception: " + $_.Exception.InnerException.Message) -ForegroundColor Red
    }
    Write-Host ("Category: " + $_.CategoryInfo.ToString())
    Write-Host ("Position: " + $_.InvocationInfo.PositionMessage)
    Write-Host ("Script stack: " + $_.ScriptStackTrace)
    Write-Host "===================================================="
    exit 1
}

# Load official Microsoft AMO/TOM client assemblies installed through NuGet.
# Do not load the Power BI Store App's internal Server.* engine assemblies.
$tomRoot = Join-Path $env:LOCALAPPDATA "PowerBI_TOM"
if (!(Test-Path $tomRoot)) {
    throw "NuGet TOM folder not found: $tomRoot. Install Microsoft.AnalysisServices first."
}

$net472Dirs = @(
    Get-ChildItem -Path $tomRoot -Directory -ErrorAction Stop |
    ForEach-Object {
        $candidate = Join-Path $_.FullName "lib\net472"
        if (Test-Path $candidate) { $candidate }
    }
)

if ($net472Dirs.Count -eq 0) {
    throw "No NuGet package lib\\net472 folders found under: $tomRoot"
}

$foundCore = Get-ChildItem -Path $net472Dirs -Filter "Microsoft.AnalysisServices.Core.dll" -File -Recurse |
    Select-Object -First 1
$foundTabular = Get-ChildItem -Path $net472Dirs -Filter "Microsoft.AnalysisServices.Tabular.dll" -File -Recurse |
    Select-Object -First 1
$foundJson = Get-ChildItem -Path $net472Dirs -Filter "Microsoft.AnalysisServices.Tabular.Json.dll" -File -Recurse |
    Select-Object -First 1

if (!$foundCore -or !$foundTabular -or !$foundJson) {
    throw "One or more required TOM client DLLs are missing under NuGet net472 folders. Core=$($null -ne $foundCore); Tabular=$($null -ne $foundTabular); Json=$($null -ne $foundJson)"
}

Write-Host "TOM Core assembly   :" $foundCore.FullName
Write-Host "TOM Tabular assembly:" $foundTabular.FullName
Write-Host "TOM JSON assembly   :" $foundJson.FullName

# Resolve dependent NuGet assemblies from their net472 package folders.
# This is important in Windows PowerShell 5.1, which does not automatically
# probe sibling NuGet package directories.
$script:TomNet472Dirs = $net472Dirs
$script:TomAssemblyResolver = [System.ResolveEventHandler]{
    param($sender, $eventArgs)

    $simpleName = ($eventArgs.Name -split ',')[0] + ".dll"
    foreach ($directory in $script:TomNet472Dirs) {
        $candidate = Join-Path $directory $simpleName
        if (Test-Path $candidate) {
            try {
                return [System.Reflection.Assembly]::LoadFrom($candidate)
            }
            catch {
                # Continue probing other package directories.
            }
        }
    }
    return $null
}
[AppDomain]::CurrentDomain.add_AssemblyResolve($script:TomAssemblyResolver)

# Load the TOM client assemblies from the same NuGet package version.
[System.Reflection.Assembly]::LoadFrom($foundCore.FullName) | Out-Null
[System.Reflection.Assembly]::LoadFrom($foundJson.FullName) | Out-Null
[System.Reflection.Assembly]::LoadFrom($foundTabular.FullName) | Out-Null

$server = New-Object Microsoft.AnalysisServices.Tabular.Server
$server.Connect("localhost:$Port")

try {
    if ($server.Databases.Count -ne 1) {
        throw "Expected exactly one local Power BI model database, found $($server.Databases.Count). Close other PBIX windows and retry."
    }

    $db = $server.Databases[0]
    $model = $db.Model

    Write-Host "Connected model:" $db.Name

    # Create a dedicated calculated measures table if it does not exist.
    $measureTable = $model.Tables.Find($MeasuresTableName)

    if ($null -eq $measureTable) {
        Write-Host "Creating dedicated measures table:" $MeasuresTableName

        $measureTable = New-Object Microsoft.AnalysisServices.Tabular.Table
        $measureTable.Name = $MeasuresTableName

        $partition = New-Object Microsoft.AnalysisServices.Tabular.Partition
        $partition.Name = $MeasuresTableName

        $partitionSource = New-Object Microsoft.AnalysisServices.Tabular.CalculatedPartitionSource
        $partitionSource.Expression = 'ROW("__MeasureTablePlaceholder", BLANK())'
        $partition.Source = $partitionSource

        $measureTable.Partitions.Add($partition)
        $model.Tables.Add($measureTable)
        $model.SaveChanges()

        # Materialize the calculated table so TOM can expose its column.
        $model.RequestRefresh(
            [Microsoft.AnalysisServices.Tabular.RefreshType]::Calculate
        )
        $model.SaveChanges()

        $measureTable = $model.Tables.Find($MeasuresTableName)
        $placeholder = $measureTable.Columns.Find("__MeasureTablePlaceholder")
        if ($null -ne $placeholder) {
            $placeholder.IsHidden = $true
            $model.SaveChanges()
        }
    }
    else {
        Write-Host "Using existing table:" $MeasuresTableName
    }

    # Re-fetch after model changes.
    $measureTable = $model.Tables.Find($MeasuresTableName)
    if ($null -eq $measureTable) {
        throw "Dedicated measures table could not be created or found."
    }

    $items = Get-Content -LiteralPath $InputJson -Raw -Encoding UTF8 | ConvertFrom-Json
    $results = New-Object System.Collections.Generic.List[object]

    foreach ($item in $items) {
        $measureName = [string]$item."Measure Name"
        $expression = [string]$item."DAX Formula"
        $originalTables = [string]$item."Original Table Names"
        $mappedTables = @($item."Mapped Tables")

        $status = "FAILED"
        $message = ""
        $sourceCheck = "NOT PROVIDED"

        try {
            # Check the Excel table mapping against actual model tables.
            if ($mappedTables.Count -gt 0) {
                $missingTables = @()
                foreach ($mappedTable in $mappedTables) {
                    $mappedTableName = [string]$mappedTable
                    if ($mappedTableName -and $null -eq $model.Tables.Find($mappedTableName)) {
                        $missingTables += $mappedTableName
                    }
                }

                if ($missingTables.Count -gt 0) {
                    $sourceCheck = "MISSING: " + ($missingTables -join "; ")
                    if ($RequireMappedTablesToExist) {
                        throw "Mapped source table(s) not found: $($missingTables -join ', ')"
                    }
                }
                else {
                    $sourceCheck = "OK"
                }
            }

            # Find an existing measure with this name anywhere in the model.
            # Measure names are model-wide, so an old measure in another table
            # must be migrated rather than duplicated.
            $existingInMeasureTable = $measureTable.Measures.Find($measureName)
            $oldMeasure = $null
            $oldMeasureTable = $null

            if ($null -eq $existingInMeasureTable) {
                foreach ($otherTable in $model.Tables) {
                    if ($otherTable.Name -ne $MeasuresTableName) {
                        $candidate = $otherTable.Measures.Find($measureName)
                        if ($null -ne $candidate) {
                            $oldMeasure = $candidate
                            $oldMeasureTable = $otherTable
                            break
                        }
                    }
                }
            }

            if ($null -ne $existingInMeasureTable) {
                $existingInMeasureTable.Expression = $expression
                $status = "UPDATED"
                $message = "Updated in dedicated table '$MeasuresTableName'."
                $model.SaveChanges()
            }
            elseif ($null -ne $oldMeasure) {
                if (!$MigrateExisting) {
                    throw "Measure already exists in '$($oldMeasureTable.Name)'. Set MIGRATE_EXISTING_MEASURES=True to move it to '$MeasuresTableName'."
                }

                # Preserve common metadata and lineage tag when moving.
                $newMeasure = New-Object Microsoft.AnalysisServices.Tabular.Measure
                $newMeasure.Name = $measureName
                $newMeasure.Expression = $expression

                if ($oldMeasure.LineageTag) {
                    $newMeasure.LineageTag = $oldMeasure.LineageTag
                }
                if ($oldMeasure.Description) {
                    $newMeasure.Description = $oldMeasure.Description
                }
                if ($oldMeasure.FormatString) {
                    $newMeasure.FormatString = $oldMeasure.FormatString
                }
                if ($oldMeasure.DisplayFolder) {
                    $newMeasure.DisplayFolder = $oldMeasure.DisplayFolder
                }
                $newMeasure.IsHidden = $oldMeasure.IsHidden

                # Remove old object and add replacement in one TOM save.
                $oldMeasureTable.Measures.Remove($oldMeasure)
                $measureTable.Measures.Add($newMeasure)
                $model.SaveChanges()

                $status = "MOVED"
                $message = "Moved from '$($oldMeasureTable.Name)' to '$MeasuresTableName'. Review report visuals and dependent measures."
            }
            else {
                $newMeasure = New-Object Microsoft.AnalysisServices.Tabular.Measure
                $newMeasure.Name = $measureName
                $newMeasure.Expression = $expression
                $measureTable.Measures.Add($newMeasure)
                $model.SaveChanges()

                $status = "CREATED"
                $message = "Created in dedicated table '$MeasuresTableName'."
            }

            Write-Host "$status : $measureName -> $MeasuresTableName"
        }
        catch {
            $status = "FAILED"
            $message = $_.Exception.Message
            Write-Host "FAILED : $measureName : $message"
        }

        $results.Add([PSCustomObject]@{
            MeasureName = $measureName
            MeasuresTable = $MeasuresTableName
            OriginalTableNames = $originalTables
            SourceTableCheck = $sourceCheck
            Status = $status
            Message = $message
        })
    }

    $created = @($results | Where-Object { $_.Status -eq "CREATED" }).Count
    $updated = @($results | Where-Object { $_.Status -eq "UPDATED" }).Count
    $moved = @($results | Where-Object { $_.Status -eq "MOVED" }).Count
    $failed = @($results | Where-Object { $_.Status -eq "FAILED" }).Count

    Write-Host ""
    Write-Host "Bulk measure operation completed."
    Write-Host "Dedicated table:" $MeasuresTableName
    Write-Host "Total:" $results.Count
    Write-Host "Created:" $created
    Write-Host "Updated:" $updated
    Write-Host "Moved  :" $moved
    Write-Host "Failed:" $failed
}
finally {
    if ($server.Connected) { $server.Disconnect() }
}
'''
    ps_path.write_text(ps_code, encoding="utf-8")
    return ps_path


# -------------------------- MAIN ------------------------------

def main():
    if MEASURES_TABLE_NAME.strip().casefold() == "measures":
        raise ValueError(
            "Power BI TOM rejects the exact table name 'Measures' as reserved. "
            "Use a distinct name such as 'DAX Measures' or '_Measures'."
        )

    print("=" * 76)
    print("UNIVERSAL POWER BI PBIP ZIP DAX MEASURE AUTOMATION")
    print("=" * 76)
    print("INPUT                 : Existing PBIP Project ZIP")
    print("DAX SOURCE            : Excel workbook")
    print("OUTPUT                : Separate copied PBIP project")
    print("MEASURES TABLE        :", MEASURES_TABLE_NAME)
    print("ORIGINAL ZIP          : READ-ONLY / UNCHANGED")
    print("=" * 76)

    zip_path, excel_path, output_parent = choose_files()

    print("\nSelected PBIP ZIP :", zip_path)
    print("Selected Excel    :", excel_path)
    print("Output parent     :", output_parent)

    for path in (zip_path, excel_path):
        if not path.is_file():
            raise FileNotFoundError(path)

    print("\n[1/6] Reading DAX Measures workbook...")
    records = load_measures_from_workbook(excel_path)

    print("\n[2/6] Extracting and validating PBIP project ZIP...")
    output_root, copied_project, copied_pbip = extract_and_copy_pbip_project(
        zip_path, output_parent
    )
    print("Copied PBIP project :", copied_project)
    print("Copied PBIP file    :", copied_pbip)
    print("Original ZIP        : Unchanged")

    # Keep all intermediate automation files temporary. Only the copied PBIP
    # project is retained in the selected output folder.
    try:
        with tempfile.TemporaryDirectory(
            prefix="PowerBI_PBIP_DAX_Measure_Automation_"
        ) as temp_dir:
            temp_dir = Path(temp_dir)
            input_json = temp_dir / "measures_input.json"

            input_json.write_text(
                json.dumps(records, ensure_ascii=False, indent=2),
                encoding="utf-8"
            )

            print("\n[3/6] Opening the copied PBIP project...")
            print("The original ZIP is not opened or modified.")
            try:
                os.startfile(str(copied_pbip))
                print("Power BI Desktop launch requested for the copied PBIP project.")
            except OSError as exc:
                print("Automatic launch was not available:", exc)
                print("Open this copied PBIP file manually:")
                print(copied_pbip)

            input(
                "\nWait until the COPIED PBIP project is fully loaded in Power BI "
                "Desktop. Close other Power BI Desktop windows, then press ENTER..."
            )

            print("\n[4/6] Detecting the active Power BI local Analysis Services port...")
            port = find_powerbi_port()

            ps_path = write_tom_executor(temp_dir)

            command = [
                "powershell.exe",
                "-NoProfile",
                "-ExecutionPolicy", "Bypass",
                "-File", str(ps_path),
                "-Port", str(port),
                "-InputJson", str(input_json),
                "-MeasuresTableName", MEASURES_TABLE_NAME,
                "-MigrateExisting", str(MIGRATE_EXISTING_MEASURES).lower(),
                "-RequireMappedTablesToExist", str(REQUIRE_MAPPED_TABLES_TO_EXIST).lower(),
            ]

            print("\n[5/6] Starting TOM DAX measure automation...")
            print(f"Verified Analysis Services port: {port}")
            print("Target measures table:", MEASURES_TABLE_NAME)
            print("Migrate existing measures:", MIGRATE_EXISTING_MEASURES)
            print("Mapped source tables required:", REQUIRE_MAPPED_TABLES_TO_EXIST)
            print("\nIMPORTANT: Keep a backup of the original PBIP ZIP.")

            result = subprocess.run(
                command,
                text=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                errors="replace"
            )

            if result.stdout:
                print(result.stdout)
            if result.stderr:
                print("\nPOWERSHELL STDERR:\n")
                print(result.stderr)

            if result.returncode != 0:
                raise RuntimeError(
                    "PowerShell/TOM operation failed. Review the error details above. "
                    "The copied PBIP project has been retained for inspection."
                )

        print("\n[6/6] BUILD SUMMARY")
        print("-" * 76)
        print("PBIP ZIP input       :", zip_path)
        print("DAX Excel input      :", excel_path)
        print("Copied PBIP project  :", copied_project)
        print("Copied PBIP file     :", copied_pbip)
        print("Measures requested   :", len(records))
        print("Original ZIP changed : NO")
        print("\nSUCCESS: DAX measure automation completed on the copied PBIP project.")
        print("In Power BI Desktop, press Ctrl+S to save the copied PBIP project.")
        print("Do not save changes into the original project.")

    except Exception:
        print("\nThe copied PBIP project has been retained at:")
        print(output_root)
        raise


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("\nERROR:", exc)
        sys.exit(1)
