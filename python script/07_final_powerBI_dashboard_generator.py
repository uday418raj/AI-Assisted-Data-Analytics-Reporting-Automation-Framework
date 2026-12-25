# ============================================================
# UNIVERSAL PBIP / PBIR DASHBOARD GENERATOR
# ============================================================
# PURPOSE
# - Build a Power BI report from a source PBIP project ZIP and dashboard design JSON.
# - Preserve the semantic model byte-for-byte while generating PBIR visual containers from supported JSON page/component definitions.
# - Create a field-mapping review workbook; bind visuals only when required model references are explicitly mapped and approved.
# - Generate dashboard build reports, layout issue reports, a manifest and execution log.
#
# INPUT
# - Selected at runtime through file dialogs: original PBIP project ZIP, dashboard design JSON and output parent folder.
# - Generated mapping review workbook: approve exact model references and set Approval to APPROVED; save and close it before returning to the waiting console.
#
# OUTPUT
# - A new Final_PowerBI_Dashboard folder under the selected output parent (timestamped alternative if needed).
# - Dashboard_Field_Mapping_Review.xlsx, Dashboard_Generation_Report.xlsx, layout issue reports, Dashboard_Generation_Manifest.json, source specification metadata and Dashboard_Generation.log.
# - Generated .pbip report pages use 1920x1080 (16:9) canvas sizing.
#
# HOW TO USE
# 1. Install openpyxl and run in Windows with the source PBIP project closed in Power BI Desktop.
# 2. Select the original PBIP ZIP, dashboard design JSON and output parent folder.
# 3. Review the generated mapping workbook, fill Approved Model Reference and set Approval to APPROVED only after checking the semantic model.
# 4. Save and close the workbook, return to the script console and press ENTER.
# 5. Open the generated PBIP in Power BI Desktop and validate visuals, fields and layout.
#
# IMPORTANT NOTES
# - No fixed input/output paths are hard-coded; file dialogs collect them at runtime.
# - The script does not perform runtime DAX validation. Visual binding depends on approved mappings, and PBIR compatibility should be checked in Power BI Desktop.
# ============================================================

import csv
import hashlib
import json
import logging
import os
import re
import shutil
import sys
import tkinter as tk
import zipfile
from collections import defaultdict
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from tkinter import filedialog

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


APP_NAME = "UNIVERSAL PBIP DASHBOARD GENERATOR V3.3 | PORTFOLIO JSON ADAPTER"
VERSION = "3.3.0-portfolio-json-adapter"
DEFAULT_OUTPUT_NAME = "Final_PowerBI_Dashboard"
VISUAL_SCHEMA_FALLBACK = (
    "https://developer.microsoft.com/json-schemas/fabric/item/report/"
    "definition/visualContainer/2.9.0/schema.json"
)
PAGE_SCHEMA_FALLBACK = (
    "https://developer.microsoft.com/json-schemas/fabric/item/report/"
    "definition/page/2.1.0/schema.json"
)
PAGES_SCHEMA_FALLBACK = (
    "https://developer.microsoft.com/json-schemas/fabric/item/report/"
    "definition/pagesMetadata/1.1.0/schema.json"
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)
log = logging.getLogger("final_pbip_dashboard")


# ----------------------------- UTILITIES -----------------------------

def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def tree_hashes(folder: Path) -> dict[str, str]:
    return {
        str(p.relative_to(folder)): sha256_file(p)
        for p in folder.rglob("*") if p.is_file()
    }


def norm(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").casefold())


def safe_id(value: str) -> str:
    """
    Return a deterministic, Power BI-compatible visual name.

    PBIR visualContainer.name has a maximum length of 50 characters.
    Keep a readable prefix and append a 6-character hash so that long
    component/slicer IDs remain unique after truncation.
    """
    original = str(value or "visual")
    sanitized = re.sub(r"[^A-Za-z0-9_-]+", "_", original).strip("_")
    if not sanitized:
        sanitized = "visual"

    suffix = hashlib.sha1(original.encode("utf-8")).hexdigest()[:6]
    max_prefix_length = 50 - 1 - len(suffix)
    prefix = sanitized[:max_prefix_length].rstrip("_-") or "visual"
    return f"{prefix}_{suffix}"



def read_json(path: Path) -> dict:
    """Read UTF-8 JSON and report useful line/column diagnostics."""
    try:
        with path.open("r", encoding="utf-8-sig") as handle:
            payload = json.load(handle)
    except json.JSONDecodeError as exc:
        raise ValueError(
            f"Invalid JSON in '{path.name}' at line {exc.lineno}, "
            f"column {exc.colno}: {exc.msg}"
        ) from exc
    except UnicodeDecodeError as exc:
        raise ValueError(f"JSON file '{path.name}' is not valid UTF-8: {exc}") from exc

    if not isinstance(payload, dict):
        raise ValueError("Dashboard design JSON root must be a JSON object.")
    return payload


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8"
    )


def literal(value: str) -> dict:
    return {"expr": {"Literal": {"Value": value}}}


def source_ref(table: str) -> dict:
    return {"Expression": {"SourceRef": {"Entity": table}}}


def column_field(table: str, column: str) -> dict:
    return {"Column": {"Expression": source_ref(table), "Property": column}}


def measure_field(table: str, measure: str) -> dict:
    return {"Measure": {"Expression": source_ref(table), "Property": measure}}


def make_projection(field: dict, query_ref: str, native_ref: str) -> dict:
    return {
        "field": field,
        "queryRef": query_ref,
        "nativeQueryRef": native_ref
    }


def solid_color(hex_color: str) -> dict:
    """Return a safe Power BI solid-color expression."""
    color = str(hex_color or "#0A2038").strip()
    if not re.fullmatch(r"#[0-9A-Fa-f]{6}", color):
        color = "#0A2038"
    return {"solid": {"color": literal("'" + color + "'")}}


def font_size_literal(size_px: object) -> dict:
    """Convert CSS-style pixels from the design JSON to Power BI point values."""
    try:
        points = max(4.5, float(size_px) * 0.75)
    except (TypeError, ValueError):
        points = 9.0
    return literal(f"{points:g}D")


def title_container_objects(title: str, style: dict) -> dict:
    colors = style.get("colors", {})
    typography = style.get("typography", {})
    title_style = typography.get("visual_title", {})

    return {
        "title": [{
            "properties": {
                "show": literal("true"),
                "text": literal("'" + title.replace("'", "''") + "'"),
                "fontColor": solid_color(
                    title_style.get("color", "#F7FAFF")
                ),
                "fontSize": font_size_literal(title_style.get("size_px", 10)),
                "fontFamily": literal(
                    "'" + style.get("font_family", "Segoe UI") + "'"
                ),
                "bold": literal("true"),
                "alignment": literal("'left'")
            },
            "selector": {"id": "default"}
        }],
        "background": [{
            "properties": {
                "show": literal("true"),
                "color": solid_color(
                    colors.get("navy_surface", "#0A2038")
                ),
                "transparency": literal("0D")
            }
        }],
        "border": [{
            "properties": {
                "show": literal("true"),
                "color": solid_color(
                    style.get("borders", {}).get(
                        "card_color", "#25415D"
                    )
                ),
                "radius": literal(
                    f"{style.get('borders', {}).get('card_radius_px', 9)}D"
                )
            }
        }]
    }


def build_visual_format_objects(kind: str, style: dict, palette_index: int = 0) -> dict:
    typography = style.get("typography", {})
    palette = style.get("chart_palette", []) or []
    objects = {}

    if kind == "cardVisual":
        value_style = typography.get("kpi_value", {})
        label_style = typography.get("kpi_label", {})
        objects["calloutValue"] = [{
            "properties": {
                "fontSize": font_size_literal(value_style.get("size_px", 26)),
                "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
                "color": solid_color(value_style.get("color", "#E8EEF7")),
                "bold": literal("true")
            }
        }]
        objects["categoryLabels"] = [{
            "properties": {
                "fontSize": font_size_literal(label_style.get("size_px", 7)),
                "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
                "color": solid_color(label_style.get("color", "#8C9AAF"))
            }
        }]

    chart_kinds = {
        "lineChart", "clusteredBarChart", "barChart",
        "clusteredColumnChart", "columnChart", "donutChart",
        "pieChart", "lineClusteredColumnComboChart", "areaChart",
        "hundredPercentStackedBarChart", "hundredPercentStackedColumnChart",
        "scatterChart", "waterfallChart", "funnel", "ribbonChart", "treemap", "gauge", "map"
    }
    if kind in chart_kinds and palette:
        color = palette[palette_index % len(palette)]
        objects["dataPoint"] = [{
            "properties": {"showAllDataPoints": literal("true"),
                           "fill": solid_color(color)}
        }]

    axis = typography.get("chart_axis", {})
    data_label = typography.get("data_label", {})
    table_header = typography.get("table_header", {})
    table_body = typography.get("table_body", {})
    legend_style = typography.get("legend", {})
    slicer_value_style = typography.get("slicer_value", {})
    axis_kinds = {
        "lineChart", "clusteredBarChart", "barChart", "clusteredColumnChart",
        "columnChart", "lineClusteredColumnComboChart", "areaChart",
        "hundredPercentStackedBarChart", "hundredPercentStackedColumnChart",
        "scatterChart", "waterfallChart",
    }
    label_kinds = chart_kinds - {"map", "gauge"}
    if kind in chart_kinds:
        axis_size = axis.get("size_px")
        if axis_size and kind in axis_kinds:
            for axis_name in ("categoryAxis", "valueAxis"):
                objects[axis_name] = [{"properties": {
                    "fontSize": font_size_literal(axis_size),
                    "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
                    "labelColor": solid_color(axis.get("color", "#66758A")),
                }}]
        if legend_style.get("size_px"):
            objects["legend"] = [{"properties": {
                "fontSize": font_size_literal(legend_style["size_px"]),
                "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
                "labelColor": solid_color(legend_style.get("color", "#24364B")),
            }}]
        label_size = data_label.get("size_px")
        if label_size and kind in label_kinds:
            objects["dataLabels"] = [{"properties": {
                "fontSize": font_size_literal(label_size),
                "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
                "color": solid_color(data_label.get("color", "#24364B")),
            }}]

    if kind in {"tableEx", "pivotTable"}:
        if table_header.get("size_px"):
            objects["columnHeaders"] = [{"properties": {
                "fontSize": font_size_literal(table_header["size_px"]),
                "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
                "fontColor": solid_color(table_header.get("color", "#24364B")),
            }}]
        if table_body.get("size_px"):
            objects["values"] = [{"properties": {
                "fontSize": font_size_literal(table_body["size_px"]),
                "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
                "fontColor": solid_color(table_body.get("color", "#24364B")),
            }}]

    if kind == "slicer":
        body_size = slicer_value_style.get("size_px", typography.get("body", {}).get("size_px"))
        if body_size:
            objects["items"] = [{"properties": {
                "textSize": font_size_literal(body_size),
                "fontFamily": literal("'" + style.get("font_family", "Segoe UI") + "'"),
            }}]
    return objects






def _as_dict(value):
    """Return a dictionary for optional JSON sections without assuming their shape."""
    return value if isinstance(value, dict) else {}


def _theme_tokens_dict(value):
    """
    Normalize theme_tokens supplied as either:
      - object: {"canvas": "#FFFFFF", ...}
      - list: [{"key": "canvas", "value": "#FFFFFF"}, ...]
      - workbook-like list: [{"element": "Background", "specification": "#FFFFFF"}, ...]
    Unknown entries are ignored rather than causing a build failure.
    """
    if isinstance(value, dict):
        return value
    result = {}
    if not isinstance(value, list):
        return result

    aliases = {
        "background": "canvas",
        "page background": "canvas",
        "canvas background": "canvas",
        "panel background": "panel",
        "primary navy": "primary",
        "navy": "primary",
        "accent teal": "accent",
        "accent colour": "accent",
        "accent color": "accent",
        "warning color": "warning",
        "warning colour": "warning",
        "panel border": "panel_border",
        "muted text": "muted_text",
        "warning surface": "warning_surface",
        "warning border": "warning_border",
        "warning text": "warning_text",
    }
    for item in value:
        if not isinstance(item, dict):
            continue
        key = (
            item.get("key") or item.get("token") or item.get("name")
            or item.get("element") or item.get("property")
            or item.get("label")
        )
        val = (
            item.get("value") if item.get("value") is not None else
            item.get("hex") if item.get("hex") is not None else
            item.get("color") if item.get("color") is not None else
            item.get("specification")
        )
        if key is None or val is None:
            continue
        key_text = str(key).strip()
        canonical = aliases.get(key_text.casefold(), key_text.casefold().replace(" ", "_"))
        result[canonical] = val
    return result


def _first_valid_color(*values, default=None):
    for value in values:
        if isinstance(value, dict):
            value = value.get("hex") or value.get("value") or value.get("color")
        if isinstance(value, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", value.strip()):
            return value.strip()
    return default


def _geometry_from_component(item, page, root_design):
    """Resolve geometry without blindly scaling page-local coordinates."""
    existing = item.get("target_geometry")
    if isinstance(existing, dict) and all(existing.get(k) is not None for k in ("x", "y", "width", "height")):
        try:
            return {k: int(round(float(existing[k]))) for k in ("x", "y", "width", "height")}
        except (TypeError, ValueError):
            pass
    candidates = [item.get("estimated_geometry"), item.get("geometry"), item.get("bounds"),
                  item.get("position"), item.get("layout"), item.get("source_geometry")]
    geom = next((x for x in candidates if isinstance(x, dict)), {})
    bounds = geom.get("bounds") if isinstance(geom.get("bounds"), dict) else geom
    if not all(bounds.get(k) is not None for k in ("x", "y", "width", "height")):
        aliases = {"x": bounds.get("left", bounds.get("x_px")),
                   "y": bounds.get("top", bounds.get("y_px")),
                   "width": bounds.get("w", bounds.get("width_px")),
                   "height": bounds.get("h", bounds.get("height_px"))}
        if all(v is not None for v in aliases.values()):
            bounds = aliases
    if not all(bounds.get(k) is not None for k in ("x", "y", "width", "height")):
        direct = {k: item.get(k) for k in ("x", "y", "width", "height")}
        if all(v is not None for v in direct.values()):
            bounds = direct
        else:
            return None
    try:
        x, y, w, h = (float(bounds[k]) for k in ("x", "y", "width", "height"))
    except (TypeError, ValueError):
        return None
    canvas = _as_dict(page.get("canvas"))
    page_w = float(canvas.get("width_px") or canvas.get("width") or 1920)
    page_h = float(canvas.get("height_px") or canvas.get("height") or 1080)
    global_canvas = _as_dict(_as_dict(root_design.get("global_observed")).get("page_dimensions_px"))
    page_w = float(global_canvas.get("width") or page_w)
    page_h = float(global_canvas.get("height") or page_h)
    ref = geom.get("reference_canvas") or geom.get("canvas") or page.get("reference_canvas")
    ref = _as_dict(ref)
    ref_w = float(ref.get("width") or ref.get("width_px") or page_w)
    ref_h = float(ref.get("height") or ref.get("height_px") or page_h)
    coord = str(geom.get("coordinate_space") or geom.get("coordinate_system") or
                item.get("coordinate_space") or item.get("coordinate_system") or "").casefold()
    if "normalized_100" in coord or "percent" in coord or "0-100" in coord:
        x, w, y, h = x * page_w / 100, w * page_w / 100, y * page_h / 100, h * page_h / 100
    elif "normalized" in coord or max(abs(x), abs(y), abs(w), abs(h)) <= 1:
        x, w, y, h = x * page_w, w * page_w, y * page_h, h * page_h
    else:
        # Page-local pixels are already in the target canvas when dimensions match.
        x, w = x * page_w / ref_w, w * page_w / ref_w
        y, h = y * page_h / ref_h, h * page_h / ref_h
    return {"x": int(round(x)), "y": int(round(y)),
            "width": int(round(w)), "height": int(round(h))}



def _infer_missing_geometry(component_type, component_id, index, counts, order_map):
    """
    Deterministic Full-HD fallback for design JSONs that identify components
    but omit pixel geometry. This is a layout fallback, not source-observed geometry.
    """
    cid = str(component_id or "").upper()
    ctype = str(component_type or "").casefold()
    page_w, page_h = 1920, 1080
    margin, gap = 50, 18

    if ctype in {"background", "page_background", "canvas"} or cid.endswith("-BG") or cid == "BG":
        return {"x": 0, "y": 0, "width": page_w, "height": page_h}
    if "nav" in cid or ctype in {"navigation_item", "navigation", "navigation_bar"}:
        return {"x": 50, "y": 24, "width": 1820, "height": 54}
    if "SUBTITLE" in cid or ctype in {"subtitle", "decision_subtitle"}:
        return {"x": 50, "y": 154, "width": 1450, "height": 34}
    if "TITLE" in cid or ctype in {"header", "page_title", "title"}:
        return {"x": 50, "y": 96, "width": 1250, "height": 54}
    if "PAGE-BADGE" in cid or "PAGE_BADGE" in cid:
        return {"x": 1650, "y": 100, "width": 220, "height": 42}
    if "FILTER-BAR" in cid:
        # Section heading above the slicers, not a full-width panel behind them.
        return {"x": 50, "y": 190, "width": 1820, "height": 24}
    if ctype in {"slicer", "filter_chip"} or re.search(r"(?:^|-)F\d+$", cid):
        n = max(1, counts.get("filters", 1))
        i = order_map.get("filter", 0)
        width = min(300, int((1820 - gap * (n - 1)) / n))
        x = margin + i * (width + gap)
        return {"x": x, "y": 222, "width": width, "height": 44}
    if "KPI-SECTION" in cid or "KPI_SECTION" in cid:
        return {"x": 50, "y": 298, "width": 1820, "height": 34}
    if "KPI-PLACEHOLDER" in cid:
        return {"x": 50, "y": 334, "width": 1820, "height": 24}
    if ctype in {"kpi", "kpi_card", "card"} or re.search(r"(?:^|-)K\d+$", cid):
        n = max(1, counts.get("kpis", 1))
        i = order_map.get("kpi", 0)
        width = min(430, int((1820 - gap * (n - 1)) / n))
        return {"x": margin + i * (width + gap), "y": 365, "width": width, "height": 132}
    if "DECISION-SECTION" in cid or "DECISION_SECTION" in cid:
        return {"x": 50, "y": 520, "width": 1820, "height": 34}
    if ctype in {"visual_panel_placeholder", "chart_panel", "chart", "visual_container"} or re.search(r"(?:^|-)V\d+$", cid):
        n = max(1, counts.get("visuals", 1))
        i = order_map.get("visual", 0)
        cols = 2 if n <= 4 else 3
        rows = (n + cols - 1) // cols
        area_y, area_h = 565, 420
        cell_w = int((1820 - gap * (cols - 1)) / cols)
        cell_h = int((area_h - gap * (rows - 1)) / rows)
        row, col = divmod(i, cols)
        return {
            "x": margin + col * (cell_w + gap),
            "y": area_y + row * (cell_h + gap),
            "width": cell_w, "height": cell_h
        }
    if "BOTTOM-NOTE" in cid or "BOTTOM_NOTE" in cid:
        return {"x": 50, "y": 1000, "width": 1820, "height": 26}
    if "FOOTER" in cid:
        return {"x": 50, "y": 1040, "width": 1820, "height": 22}
    return None


def extract_design_style(design: dict) -> dict:
    """Read theme tokens from dictionary or list schemas, with safe defaults."""
    ds = _as_dict(design.get("design_system"))
    observed = _as_dict(design.get("global_observed"))
    raw_colors = dict(_as_dict(ds.get("colors")))
    raw_colors.update(_as_dict(observed.get("colors")))
    palette_estimates = _as_dict(observed.get("palette_visual_estimates"))
    palette_aliases = {
        "page_background_visual_estimate": "background",
        "navigation_rail_visual_estimate": "primary_navy",
        "card_and_panel_surface_visual_estimate": "panel",
        "primary_accent_visual_estimate": "accent_teal",
        "secondary_accent_visual_estimate": "accent_blue",
        "primary_text_visual_estimate": "text_primary",
        "secondary_text_visual_estimate": "text_secondary",
        "border_visual_estimate": "border",
        "warning_strip_visual_estimate": "warning_background",
        "warning_text_visual_estimate": "warning",
        "success_strip_visual_estimate": "positive",
        "success_text_visual_estimate": "positive",
    }
    for source_key, target_key in palette_aliases.items():
        color = _first_valid_color(palette_estimates.get(source_key))
        if color:
            raw_colors[target_key] = color

    source_tokens = _theme_tokens_dict(design.get("theme_tokens"))
    source_color_aliases = {
        "canvas": "background",
        "panel": "panel",
        "primary": "primary_navy",
        "accent": "accent_teal",
        "warning": "warning",
    }
    for source_key, target_key in source_color_aliases.items():
        value = source_tokens.get(source_key)
        color = _first_valid_color(value)
        if color:
            raw_colors[target_key] = color

    observed_details = _as_dict(source_tokens.get("observed_render_details"))
    for source_key, target_key in {
        "panel_border": "border",
        "muted_text": "text_secondary",
        "warning_surface": "warning_background",
        "warning_border": "warning_border",
        "warning_text": "warning_text",
    }.items():
        color = _first_valid_color(observed_details.get(source_key), source_tokens.get(source_key))
        if color:
            raw_colors[target_key] = color

    token_map = {
        "Background": "background",
        "Primary navy": "primary_navy",
        "Accent blue": "accent_blue",
        "Accent teal": "accent_teal",
        "Panel": "panel",
        "Text primary": "text_primary",
        "Text secondary": "text_secondary",
        "Warning": "warning",
    }
    workbook_tokens = design.get("workbook_theme_tokens") or []
    if isinstance(workbook_tokens, list):
        for token in workbook_tokens:
            if not isinstance(token, dict):
                continue
            key = token_map.get(str(token.get("element") or "").strip())
            value = str(token.get("specification") or "").strip()
            if key and re.fullmatch(r"#[0-9A-Fa-f]{6}", value):
                raw_colors[key] = value

    # Also accept theme-token lists directly under theme_tokens.
    for key, value in source_tokens.items():
        color = _first_valid_color(value)
        if color:
            raw_colors.setdefault(str(key).casefold().replace(" ", "_"), color)

    colors = {}
    for key, value in raw_colors.items():
        color = _first_valid_color(value)
        if color:
            colors[str(key).casefold().replace(" ", "_")] = color

    aliases = {
        "navy_background": ("background", "page_background", "canvas"),
        "navy_surface": ("panel", "surface", "surface_primary"),
        "sidebar_background": ("primary_navy", "primary", "background"),
        "card_background": ("panel", "surface", "surface_primary"),
        "text_primary": ("text_primary", "primary_text", "primary_navy"),
        "text_secondary": ("text_secondary", "secondary_text", "muted_text"),
        "border": ("border", "panel_border"),
    }
    defaults = {
        "navy_background": "#F3F6FA",
        "navy_surface": "#FFFFFF",
        "sidebar_background": "#172B45",
        "card_background": "#FFFFFF",
        "text_primary": "#24364B",
        "text_secondary": "#66758A",
        "border": "#D9E1EA",
    }
    for target, candidates in aliases.items():
        if target not in colors:
            colors[target] = next((colors[k] for k in candidates if colors.get(k)), defaults[target])

    colors.setdefault("warning", colors.get("warning_text", "#805B20"))
    colors.setdefault("positive", colors.get("accent_teal", "#149A98"))
    colors.setdefault("negative", "#C65353")
    colors.setdefault("info", colors.get("accent_blue", "#2F6BCE"))

    typography_raw = _as_dict(ds.get("typography"))
    family = typography_raw.get("family", "Aptos")
    if isinstance(family, dict):
        family = family.get("value", "Aptos")
    family = str(family or "Aptos").replace(" (estimated)", "").strip()
    if not family or family.casefold() in {"sans-serif", "sans serif"} or "/" in family:
        family = "Aptos"

    hierarchy = _as_dict(typography_raw.get("hierarchy"))
    estimated = _as_dict(typography_raw.get("font_sizes_px_estimated"))

    def typ(key, size_key, fallback_size, fallback_color, fallback_weight):
        item = _as_dict(hierarchy.get(key))
        size = item.get("size_px", estimated.get(size_key, fallback_size))
        try:
            size = int(float(size))
        except (TypeError, ValueError):
            size = fallback_size
        color = _first_valid_color(item.get("color"), fallback_color, default=fallback_color)
        weight = item.get("weight", fallback_weight)
        try:
            weight = int(weight)
        except (TypeError, ValueError):
            weight = 700 if str(weight).casefold() in {"bold", "semibold"} else fallback_weight
        return {"size_px": max(6, size), "color": color, "weight": weight}

    typography = {
        "page_title": typ("dashboard_title", "page_title", 32, colors["text_primary"], 700),
        "visual_title": typ("section_heading", "section_heading", 18, colors["text_primary"], 700),
        "body": typ("body", "body", 12, colors["text_secondary"], 400),
        "kpi_label": typ("micro_label", "footnote", 10, colors["text_secondary"], 600),
        "kpi_value": typ("kpi_value", "kpi_value", 31, colors["text_primary"], 700),
        "subtitle": typ("body", "body", 12, colors["text_secondary"], 400),
    }
    # Optional granular typography tokens. Existing schemas continue to use the
    # hierarchy above; Step-4 theme.fonts tokens override only their matching role.
    granular = _as_dict(typography_raw.get("tokens"))
    for key, token in granular.items():
        if not isinstance(token, dict):
            continue
        base = dict(typography.get(str(key), {}))
        try:
            base["size_px"] = max(6, int(float(token.get("size_px", base.get("size_px", 12)))))
        except (TypeError, ValueError):
            pass
        if token.get("color"):
            base["color"] = _first_valid_color(token.get("color"), base.get("color"))
        if token.get("weight") is not None:
            try:
                base["weight"] = int(token["weight"])
            except (TypeError, ValueError):
                pass
        if base:
            typography[str(key)] = base

    raw_borders = _as_dict(ds.get("borders"))
    try:
        radius = int(float(raw_borders.get("radius_px", raw_borders.get("radius", 12)) or 12))
    except (TypeError, ValueError):
        radius = 12
    try:
        border_width = int(float(raw_borders.get("width_px", 1) or 1))
    except (TypeError, ValueError):
        border_width = 1
    borders = {
        **raw_borders,
        "card_color": raw_borders.get("default_color") or raw_borders.get("color") or colors["border"],
        "card_radius_px": radius,
        "card_width_px": border_width,
    }
    palette = [colors[key] for key in ("accent_blue", "accent_teal", "warning") if colors.get(key)]
    if not palette:
        palette = [colors.get("accent_teal", "#168C8C"), "#3977B8", "#D88A2D"]

    return {
        "colors": colors,
        "typography": typography,
        "font_family": family,
        "chart_palette": palette,
        "borders": borders,
        "spacing": _as_dict(ds.get("spacing")),
        "shadows": _as_dict(ds.get("shadows")),
    }



def choose_inputs():
    """Select the original PBIP ZIP, design JSON and output folder."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        print("\n[INPUT 1/3] Select the ORIGINAL PBIP project ZIP")
        pbip_zip = filedialog.askopenfilename(
            title="Select Original PBIP Project ZIP",
            filetypes=[("ZIP files", "*.zip"), ("All files", "*.*")]
        )
        if not pbip_zip:
            raise RuntimeError("Original PBIP project ZIP was not selected.")

        print("[INPUT 2/3] Select dashboard_design.json")
        design_json = filedialog.askopenfilename(
            title="Select Dashboard Design JSON",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        if not design_json:
            raise RuntimeError("Dashboard design JSON was not selected.")

        print("[INPUT 3/3] Select output parent folder")
        output_parent = filedialog.askdirectory(
            title="Select Output Parent Folder", mustexist=True
        )
        if not output_parent:
            raise RuntimeError("Output parent folder was not selected.")

        return tuple(Path(x).expanduser().resolve()
                     for x in (pbip_zip, design_json, output_parent))
    finally:
        root.destroy()


# ----------------------------- PROJECT / MODEL -----------------------------

def extract_safe_project(zip_path: Path, work_dir: Path):
    """Safely extract one original PBIP project; reject ZIP path traversal."""
    work_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path) as archive:
        bad = archive.testzip()
        if bad:
            raise RuntimeError(f"ZIP integrity check failed: {bad}")
        base = work_dir.resolve()
        for member in archive.infolist():
            target = (work_dir / member.filename).resolve()
            if target != base and base not in target.parents:
                raise RuntimeError(f"Unsafe ZIP entry path detected: {member.filename}")
        archive.extractall(work_dir)

    pbip_files = list(work_dir.rglob("*.pbip"))
    if len(pbip_files) != 1:
        raise RuntimeError(f"Expected exactly one .pbip file, found {len(pbip_files)}")

    pbip = pbip_files[0]
    project_root = pbip.parent
    report_dirs = list(project_root.glob("*.Report"))
    model_dirs = list(project_root.glob("*.SemanticModel"))
    if len(report_dirs) != 1 or len(model_dirs) != 1:
        raise RuntimeError(
            "Expected exactly one .Report and one .SemanticModel directory beside .pbip"
        )
    return project_root, pbip, report_dirs[0], model_dirs[0]



def unquote_tmdl(value: str) -> str:
    value = value.strip()
    if len(value) >= 2 and value[0] == "'" and value[-1] == "'":
        return value[1:-1].replace("''", "'")
    return value



def load_model_inventory(semantic_dir: Path) -> dict:
    tables = {}
    columns = defaultdict(dict)
    column_types = defaultdict(dict)
    measures = {}

    table_dir = semantic_dir / "definition" / "tables"
    if not table_dir.exists():
        raise FileNotFoundError(f"TMDL tables folder missing: {table_dir}")

    for tmdl in table_dir.glob("*.tmdl"):
        raw = tmdl.read_text(encoding="utf-8-sig", errors="replace")
        table_match = re.search(r"(?m)^table\s+(.+?)\s*$", raw)
        if not table_match:
            continue
        table_name = unquote_tmdl(table_match.group(1))
        tables[table_name.casefold()] = table_name

        # Read each column block so numeric metadata can help classify JSON fields.
        col_matches = list(re.finditer(
            r"(?m)^\s*column\s+(.+?)\s*$", raw
        ))
        for idx, match in enumerate(col_matches):
            col_name = unquote_tmdl(match.group(1).split("=")[0].strip())
            columns[table_name.casefold()][col_name.casefold()] = col_name
            block_end = col_matches[idx + 1].start() if idx + 1 < len(col_matches) else len(raw)
            block = raw[match.end():block_end]
            dtype = re.search(r"(?m)^\s*dataType:\s*([A-Za-z0-9_]+)", block)
            if dtype:
                column_types[table_name.casefold()][col_name.casefold()] = dtype.group(1).casefold()

        for line in raw.splitlines():
            measure_match = re.match(r"^\s*measure\s+(.+?)\s*=", line)
            if measure_match:
                measure_name = unquote_tmdl(measure_match.group(1))
                measures[measure_name.casefold()] = {
                    "name": measure_name,
                    "table": table_name
                }

    return {
        "tables": tables,
        "columns": columns,
        "column_types": column_types,
        "measures": measures
    }



def validate_model_reference(reference: str, role: str, inventory: dict):
    """
    Accepted explicit forms:
      category/slicer: table[column]
      measure/KPI:     [Measure Name]
    """
    ref = str(reference or "").strip()
    if not ref:
        return None, "EMPTY_REFERENCE"

    if role.casefold() in {"category", "column", "slicer", "field", "axis", "legend"}:
        match = re.fullmatch(r"\s*(.+?)\s*\[\s*(.+?)\s*\]\s*", ref)
        if not match:
            return None, "CATEGORY_MUST_BE_table[column]"
        table_raw, column_raw = match.group(1).strip(), match.group(2).strip()
        table = inventory["tables"].get(table_raw.casefold())
        if not table:
            return None, "TABLE_NOT_FOUND"
        column = inventory["columns"].get(table.casefold(), {}).get(column_raw.casefold())
        if not column:
            return None, "COLUMN_NOT_FOUND"
        return {"kind": "column", "table": table, "name": column}, "VALID"

    match = re.fullmatch(r"\s*\[\s*(.+?)\s*\]\s*", ref)
    if not match:
        return None, "MEASURE_MUST_BE_[Measure Name]"
    item = inventory["measures"].get(match.group(1).casefold())
    if not item:
        return None, "MEASURE_NOT_FOUND"
    return {"kind": "measure", "table": item["table"], "name": item["name"]}, "VALID"


def parse_refs(value: object) -> list[str]:
    return [x.strip() for x in str(value or "").split(";") if x.strip()]


def ref_to_projection(ref_info: dict) -> dict:
    if ref_info["kind"] == "column":
        table, name = ref_info["table"], ref_info["name"]
        return make_projection(column_field(table, name), f"{table}.{name}", name)
    table, name = ref_info["table"], ref_info["name"]
    return make_projection(measure_field(table, name), f"{table}.{name}", name)




# ----------------------------- MAPPING REVIEW -----------------------------



def get_field_placeholder(requirement: dict | str) -> str:
    """Return a stable mapping key from legacy or v3 field requirement objects."""
    if isinstance(requirement, str):
        return requirement.strip()
    if not isinstance(requirement, dict):
        return ""
    table = str(requirement.get("table") or "").strip()
    column = str(requirement.get("column") or "").strip()
    if table and column:
        return f"{table}[{column}]"
    for key in (
        "field_placeholder", "field", "placeholder", "field_name",
        "column_name", "label", "name"
    ):
        value = requirement.get(key)
        if value is not None and str(value).strip():
            return str(value).strip()
    return ""



def _first_present(mapping: dict, keys, default=None):
    for key in keys:
        value = mapping.get(key)
        if value not in (None, "", [], {}):
            return value
    return default


def _split_field_refs(value):
    """Parse one or many table[column] references, including abbreviated repeated table names."""
    if isinstance(value, list):
        parts = []
        for item in value:
            if isinstance(item, dict):
                candidate = _first_present(item, ("field", "column_reference", "field_reference", "column", "name", "label"))
                if candidate: parts.append(str(candidate))
            elif item: parts.append(str(item))
    else:
        parts = [p.strip() for p in re.split(r"[;\n]+", str(value or "")) if p.strip()]
        # Commas are delimiters only when followed by a new table/column reference.
        expanded = []
        for p in parts:
            expanded.extend(x.strip() for x in re.split(r",\s*(?=[A-Za-z_][\w ]*\s*\[|\[)", p) if x.strip())
        parts = expanded
    out, last_table = [], ""
    for part in parts:
        m = re.match(r"^\s*([^\[]+?)\s*\[\s*([^\]]+)\s*\]\s*$", part)
        if m:
            last_table = m.group(1).strip()
            out.append(f"{last_table}[{m.group(2).strip()}]")
        elif part.startswith("[") and last_table:
            out.append(f"{last_table}{part}")
        else:
            out.append(part)
    return out


def _component_kind(raw_type: str, cid: str, title: str) -> str:
    v = re.sub(r"[_-]+", " ", str(raw_type or "").casefold()).strip()
    c = str(cid or "").upper()
    if v in {"page background", "background", "canvas"} or c.endswith("-BG"): return "background"
    if v in {"navigation rail", "sidebar", "navigation bar"}: return "navigation_rail"
    if v == "navigation": return "navigation"
    if v in {"navigation item", "navigation button"}: return "navigation_item"
    if v in {"filter container", "filter bar", "slicer container"}: return "filter_container"
    if v in {"filter control", "filter", "slicer", "filter chip"}: return "slicer"
    if v in {"kpi card", "kpi", "card"} or re.search(r"(?:^|-)K\d+$", c): return "kpi_card"
    if v in {"page title", "title", "header"}: return "header"
    if v in {"subtitle", "decision subtitle"}: return "text"
    if v in {"section heading", "section label", "annotation", "footer", "badge", "page identifier badge"}:
        return "badge" if "badge" in v else ("footer" if v == "footer" else ("annotation" if v == "annotation" else "text"))
    if visual_type(raw_type) and visual_type(raw_type) not in {"cardVisual", "slicer", "textbox"}: return "chart_panel"
    if re.search(r"(?:^|-)V\d+$", c): return "chart_panel"
    if "logo" in v or "image" in v: return "logo"
    return "text"



def adapt_apollo_architecture_json(design: dict) -> dict:
    """Adapt the page-local dashboard specification JSON schema without dropping source metadata."""
    if not isinstance(design, dict):
        raise ValueError("Dashboard design JSON root must be a JSON object.")
    # Snapshot the exact incoming JSON before normalization so no source key is lost.
    source_snapshot = json.loads(json.dumps(design, ensure_ascii=False))
    pages = design.get("pages")
    if not isinstance(pages, list):
        return design

    theme = _as_dict(design.get("theme"))
    measure_catalog = design.get("measure_catalog", [])
    measure_index = {
        str(m.get("measure_id")): m for m in measure_catalog
        if isinstance(m, dict) and m.get("measure_id")
    }
    page_ids = [str(p.get("page_id")) for p in pages if isinstance(p, dict) and p.get("page_id")]
    if not page_ids:
        raise ValueError("JSON pages[] contains no page_id values.")

    def measure_label(mid, fallback=""):
        m = measure_index.get(str(mid))
        if not m:
            return str(fallback or mid or "")
        return str(m.get("measure_name") or fallback or mid or "")

    def bounds(item):
        b = _as_dict(item.get("bounds"))
        return {"x": b.get("x", 0), "y": b.get("y", 0),
                "width": b.get("width", b.get("w", 0)),
                "height": b.get("height", b.get("h", 0))}

    colors = _as_dict(theme.get("colors"))
    typography = _as_dict(theme.get("typography"))
    spacing = _as_dict(theme.get("spacing"))
    status_colors = _as_dict(theme.get("status_colors"))

    # Convert the declared token dictionary to the legacy builder's style schema.
    design["design_system"] = {
        "colors": {
            "page_background": colors.get("background", "#0B1220"),
            "background": colors.get("background", "#0B1220"),
            "panel": colors.get("surface", "#111C2E"),
            "surface_alt": colors.get("surface_alt", "#16243A"),
            "border": colors.get("border", "#26364D"),
            "primary_navy": colors.get("background", "#0B1220"),
            "accent_blue": colors.get("accent", "#39B6E8"),
            "accent_teal": colors.get("positive", "#2FBF8F"),
            "text_primary": colors.get("text_primary", "#F3F6FC"),
            "text_secondary": colors.get("text_secondary", "#A9B7CA"),
            "warning": colors.get("warning", "#E6A23C"),
            "negative": colors.get("critical", "#E46C75"),
        },
        "typography": {
            "family": typography.get("font_family", "Segoe UI"),
            "hierarchy": {
                "dashboard_title": {"size_px": typography.get("page_title_px", 30), "weight": 700, "color": colors.get("text_primary", "#F3F6FC")},
                "section_heading": {"size_px": typography.get("section_title_px", 18), "weight": 600, "color": colors.get("text_primary", "#F3F6FC")},
                "kpi_value": {"size_px": typography.get("kpi_value_px", 30), "weight": 700, "color": colors.get("text_primary", "#F3F6FC")},
                "body": {"size_px": typography.get("body_px", 13), "weight": 400, "color": colors.get("text_secondary", "#A9B7CA")},
                "micro_label": {"size_px": typography.get("caption_px", 11), "weight": 600, "color": colors.get("text_secondary", "#A9B7CA")},
            }
        },
        "spacing": spacing,
        "borders": {"radius_px": spacing.get("radius", 10), "width_px": 1, "color": colors.get("border", "#26364D")},
    }
    design["theme_tokens"] = {
        "canvas": colors.get("background", "#0B1220"),
        "panel": colors.get("surface", "#111C2E"),
        "primary": colors.get("background", "#0B1220"),
        "accent": colors.get("accent", "#39B6E8"),
        "warning": colors.get("warning", "#E6A23C"),
        "status_colors": status_colors,
    }

    global_nav = _as_dict(design.get("navigation"))
    nav_bounds = bounds({"bounds": global_nav.get("bounds", {})})
    nav_items = global_nav.get("items", []) if isinstance(global_nav.get("items"), list) else []
    normalized_pages = []
    for p in pages:
        if not isinstance(p, dict):
            continue
        page = dict(p)
        pid = str(page.get("page_id") or "")
        canvas = _as_dict(page.get("canvas") or design.get("canvas"))
        page["canvas"] = {
            **canvas,
            "width": canvas.get("width", _as_dict(design.get("canvas")).get("width", 1920)),
            "height": canvas.get("height", _as_dict(design.get("canvas")).get("height", 1080)),
            "background": colors.get("background", "#0B1220"),
        }
        adapted = []
        visuals = []
        for idx, raw in enumerate(page.get("components", []) or [], 1):
            if not isinstance(raw, dict):
                continue
            item = dict(raw)
            raw_type = str(item.get("type") or "").casefold()
            role = str(item.get("role") or "").casefold()
            cid = str(item.get("component_id") or f"{pid}_COMP_{idx}")
            label = str(item.get("label") or item.get("title") or item.get("text") or cid)
            geom = bounds(item)
            common = {
                **item, "component_id": cid, "name": label, "label": label,
                "text": str(item.get("text") or item.get("label") or item.get("title") or ""),
                "visible_text": str(item.get("text") or item.get("label") or item.get("title") or ""),
                "target_geometry": geom, "geometry": geom,
                "z_order": idx, "source_component_type": raw_type,
                "source_role": role, "source_json_component": item,
                "bq_ids": item.get("bq_ids", []),
                "style": {"background": colors.get("surface"), "foreground": colors.get("text_primary"),
                          "border_color": colors.get("border"), "corner_radius_px": spacing.get("radius", 10)},
                "typography": {"family": typography.get("font_family", "Segoe UI"),
                               "color": colors.get("text_primary"), "size_px": typography.get("body_px", 13), "weight": 400},
                "status_gate": item.get("status_gate", ""),
                "model_gate_note": item.get("model_gate_note", ""),
                "filter_behavior": item.get("filter_behavior", ""),
                "drill_path": item.get("drill_path", ""),
                "grain": item.get("grain", ""),
            }
            if raw_type == "text" or role in {"page_title", "subtitle", "footer", "caption", "section_heading", "annotation"}:
                common["component_type"] = "header" if role == "page_title" else ("footer" if role == "footer" else "text")
                token = str(item.get("style_token") or role or "body")
                token_sizes = {"page_title": typography.get("page_title_px", 30), "subtitle": typography.get("body_px", 13), "caption": typography.get("caption_px", 11)}
                common["typography"].update({"size_px": token_sizes.get(token, typography.get("body_px", 13)),
                                             "weight": 700 if token == "page_title" else 400})
                common["style_token"] = token
            elif raw_type == "kpi_card":
                common["component_type"] = "kpi_card"
                mids = item.get("measure_ids", []) or []
                names = item.get("measure_names", []) or []
                refs = []
                for mi, mid in enumerate(mids):
                    name = measure_label(mid, names[mi] if mi < len(names) else "")
                    refs.append({"measure_id": str(mid), "measure_name": name,
                                 "mapping_placeholder": f"[{name}]" if name else str(mid),
                                 "catalog_entry": measure_index.get(str(mid), {})})
                common.update({"measure_references": refs,
                               "measure_id": str(mids[0]) if mids else "",
                               "measure_name": refs[0]["measure_name"] if refs else "",
                               "mapping_placeholder": refs[0]["mapping_placeholder"] if refs else label,
                               "workbook_mapped": {"measure_name": refs[0]["mapping_placeholder"] if refs else ""}})
            elif raw_type == "slicer":
                common["component_type"] = "slicer"
                field = str(item.get("field_reference") or "").strip()
                common.update({"mapping_placeholder": field or label,
                               "workbook_mapped": {"field_reference": field} if field else {}})
            elif raw_type in {"line_chart", "bar_chart", "column_chart", "donut_chart", "pie_chart", "area_chart", "scatter_chart", "combo_chart", "table", "matrix", "waterfall_chart", "funnel_chart", "map", "treemap", "ribbon_chart", "gauge", "chart"}:
                common["component_type"] = "chart_panel"
                mids = item.get("measure_ids", []) or []
                names = item.get("measure_names", []) or []
                reqs = []
                for mi, mid in enumerate(mids):
                    name = measure_label(mid, names[mi] if mi < len(names) else "")
                    reqs.append({"field_placeholder": f"[{name}]" if name else str(mid), "role": "measure", "measure_id": str(mid), "measure_catalog_entry": measure_index.get(str(mid), {})})
                dimension = str(item.get("dimension") or "").strip()
                if dimension:
                    reqs.insert(0, {"field_placeholder": dimension, "role": "category"})
                legend = item.get("legend") or item.get("legend_field")
                if legend:
                    reqs.append({"field_placeholder": str(legend), "role": "legend"})
                visual_id = cid
                chart_type = raw_type
                visuals.append({
                    "visual_id": visual_id, "title": str(item.get("title") or label),
                    "visual_type": chart_type, "source_visual_type": raw_type,
                    "target_geometry": geom, "field_requirements": reqs,
                    "configuration": {"background": colors.get("surface"), "border": colors.get("border"), "data_bounds": item.get("data_bounds"), "styling": item.get("styling")},
                    "z_order": idx, "status_or_gate": item.get("status_gate", ""),
                    "grain": item.get("grain", ""), "source_bq_ids": item.get("bq_ids", []),
                    "filter_behavior": item.get("filter_behavior", ""),
                    "interaction_rule": item.get("drill_path", ""),
                    "model_gate_note": item.get("model_gate_note", ""),
                    "measure_ids": mids, "dimension": dimension,
                    "source_json_component": item,
                })
                common.update({"visual_id": visual_id, "visual_title": str(item.get("title") or label),
                               "visual_type": chart_type, "field_requirements": reqs,
                               "measure_ids": mids, "dimension": dimension,
                               "workbook_mapped": {"measure_or_kpi": "; ".join(f"[{measure_label(mid)}]" for mid in mids),
                                                    "dimensions_or_fields": [dimension] if dimension else [],
                                                    "chart_type": chart_type}})
            else:
                # Unsupported component types are retained as visible text placeholders and in source metadata.
                common["component_type"] = "text"
                common["text"] = str(item.get("text") or item.get("label") or item.get("title") or item.get("description") or label)
                common["visible_text"] = common["text"]
                common["unsupported_source_type"] = raw_type
            adapted.append(common)

        # Root navigation is represented on every page so the builder renders the full navigation rail.
        if nav_items:
            active_page_nav = []
            for nav in nav_items:
                if not isinstance(nav, dict):
                    continue
                target = str(nav.get("target_page_id") or "")
                active_page_nav.append({"label": nav.get("label") or target,
                                        "target_page_id": target,
                                        "state": "active" if target == pid else "inactive"})
            adapted.insert(0, {
                "component_id": f"NAV_{pid}", "component_type": "navigation_rail",
                "type": "navigation_rail", "name": "Navigation", "label": "Navigation",
                "text": "", "visible_text": "", "target_geometry": nav_bounds,
                "geometry": nav_bounds, "z_order": 0, "navigation_items": active_page_nav,
                "workbook_mapped": {"navigation_items": active_page_nav},
                "style": {"background": colors.get("background", "#0B1220")},
                "source_json_component": {"navigation": global_nav},
            })
        page["components"] = adapted
        page["visuals"] = visuals
        page["filters"] = []
        normalized_pages.append(page)

    design["pages"] = normalized_pages
    # Keep every non-rendered specification object accessible to the audit/report layer.
    design["source_specification_metadata"] = {
        "specification_id": design.get("specification_id"),
        "specification_version": design.get("specification_version"),
        "source_artifacts": design.get("source_artifacts", []),
        "design_principles": design.get("design_principles", []),
        "semantic_model": design.get("semantic_model", {}),
        "measure_catalog": measure_catalog,
        "navigation": global_nav,
        "global_warning_rules": design.get("global_warning_rules", []),
        "theme": theme,
        "original_page_count": len(pages),
        "original_component_count": sum(len(p.get("components", []) or []) for p in pages if isinstance(p, dict)),
        "original_specification": source_snapshot,
    }
    return design



def _is_step4_dashboard_schema(design: dict) -> bool:
    """Identify the user's Step-4 page/component JSON schema."""
    return (
        isinstance(design, dict)
        and isinstance(design.get("pages"), list)
        and isinstance(design.get("theme"), dict)
        and isinstance(design.get("canvas"), dict)
        and any(isinstance(p, dict) and p.get("id") and "components" in p
                for p in design.get("pages", []))
    )


def adapt_step4_dashboard_json(design: dict) -> dict:
    """
    Adapt schema_version=1.0 dashboard JSON (id/type/bounds/measure_ids/columns)
    into the generator's canonical page/components/visuals structure.
    Source component metadata is retained on every adapted component.
    """
    design = json.loads(json.dumps(design, ensure_ascii=False))
    source_snapshot = json.loads(json.dumps(design, ensure_ascii=False))
    source_component_count = sum(
        len(p.get("components", []) or []) for p in source_snapshot.get("pages", [])
        if isinstance(p, dict)
    )
    theme = _as_dict(design.get("theme"))
    colors = _as_dict(theme.get("colors"))
    fonts = _as_dict(theme.get("fonts"))
    spacing = _as_dict(theme.get("spacing"))
    canvas = _as_dict(design.get("canvas"))
    canvas_w = int(canvas.get("width") or 1920)
    canvas_h = int(canvas.get("height") or 1080)

    def parse_font(value, fallback_size, fallback_weight=400):
        """Parse strings such as 'Segoe UI Semibold 18px' or 'Aptos, 14px'."""
        raw = str(value or "").strip()
        match = re.search(r"(\d+(?:\.\d+)?)\s*px\b", raw, re.I)
        size = int(float(match.group(1))) if match else int(fallback_size)
        family = re.sub(r",?\s*\d+(?:\.\d+)?\s*px\b", "", raw, flags=re.I).strip(" ,")
        weight = fallback_weight
        if re.search(r"\b(semibold|semi-bold|demibold|demi-bold)\b", family, re.I):
            weight = 600
            family = re.sub(r"\b(semibold|semi-bold|demibold|demi-bold)\b", "", family, flags=re.I).strip()
        elif re.search(r"\bbold\b", family, re.I):
            weight = 700
            family = re.sub(r"\bbold\b", "", family, flags=re.I).strip()
        return {"size_px": max(6, size), "family": family or "Aptos", "weight": weight}

    font_specs = {
        "title": parse_font(fonts.get("title"), 30, 700),
        "body": parse_font(fonts.get("body"), 14, 400),
        "caption": parse_font(fonts.get("caption"), 11, 400),
        "metric": parse_font(fonts.get("metric"), 30, 700),
        "navigation": parse_font(fonts.get("navigation"), 14, 600),
        "kpi_label": parse_font(fonts.get("kpi_label"), 15, 600),
        "chart_title": parse_font(fonts.get("chart_title"), 18, 600),
        "chart_axis": parse_font(fonts.get("chart_axis"), 12, 400),
        "data_label": parse_font(fonts.get("data_label"), 12, 600),
        "table_header": parse_font(fonts.get("table_header"), 13, 600),
        "table_body": parse_font(fonts.get("table_body"), 12, 400),
        "footer": parse_font(fonts.get("footer"), 10, 400),
        "legend": parse_font(fonts.get("legend"), 12, 400),
        "slicer_label": parse_font(fonts.get("slicer_label"), 14, 600),
        "slicer_value": parse_font(fonts.get("slicer_value"), 14, 400),
        "warning_title": parse_font(fonts.get("warning_title"), 16, 600),
        "warning_body": parse_font(fonts.get("warning_body"), 13, 400),
    }
    family = font_specs["body"]["family"]
    text_color = colors.get("text", colors.get("text_primary", "#172B3A"))
    muted_color = colors.get("muted", colors.get("text_secondary", "#607586"))

    design["design_system"] = {
        "colors": {
            "page_background": colors.get("background", "#F4F7FA"),
            "background": colors.get("background", "#F4F7FA"),
            "panel": colors.get("surface", "#FFFFFF"),
            "surface": colors.get("surface", "#FFFFFF"),
            "border": colors.get("border", "#D9E2EC"),
            "primary_navy": colors.get("primary", "#123047"),
            "accent_blue": colors.get("accent", "#00A6A6"),
            "accent_teal": colors.get("accent", "#00A6A6"),
            "text_primary": text_color,
            "text_secondary": muted_color,
            "warning": colors.get("warning", "#B7791F"),
            "negative": colors.get("blocked", "#B42318"),
        },
        "typography": {
            "family": family,
            "hierarchy": {
                "dashboard_title": {**font_specs["title"], "color": text_color},
                "section_heading": {**font_specs["chart_title"], "color": text_color},
                "kpi_value": {**font_specs["metric"], "color": text_color},
                "body": {**font_specs["body"], "color": muted_color},
                "micro_label": {**font_specs["kpi_label"], "color": muted_color},
            },
            "tokens": {
                "navigation": {**font_specs["navigation"], "color": text_color},
                "chart_axis": {**font_specs["chart_axis"], "color": muted_color},
                "data_label": {**font_specs["data_label"], "color": text_color},
                "table_header": {**font_specs["table_header"], "color": text_color},
                "table_body": {**font_specs["table_body"], "color": text_color},
                "footer": {**font_specs["footer"], "color": muted_color},
                "legend": {**font_specs["legend"], "color": text_color},
                "slicer_label": {**font_specs["slicer_label"], "color": text_color},
                "slicer_value": {**font_specs["slicer_value"], "color": text_color},
                "warning_title": {**font_specs["warning_title"], "color": text_color},
                "warning_body": {**font_specs["warning_body"], "color": muted_color},
                "subtitle": {**font_specs["body"], "color": muted_color},
            },
        },
        "spacing": spacing,
        "borders": {
            "radius_px": spacing.get("card_radius", 8),
            "width_px": 1,
            "color": colors.get("border", "#D9E2EC"),
        },
    }
    design["theme_tokens"] = {
        "canvas": colors.get("background", "#F4F7FA"),
        "panel": colors.get("surface", "#FFFFFF"),
        "primary": colors.get("primary", "#123047"),
        "accent": colors.get("accent", "#00A6A6"),
        "warning": colors.get("warning", "#B7791F"),
    }

    def geom(bounds):
        b = _as_dict(bounds)
        return {
            "x": b.get("x", 0), "y": b.get("y", 0),
            "width": b.get("width", b.get("w", 0)),
            "height": b.get("height", b.get("h", 0)),
        }

    normalized_pages = []
    for pidx, raw_page in enumerate(design.get("pages", []), 1):
        if not isinstance(raw_page, dict):
            continue
        page = dict(raw_page)
        page_id = str(page.get("id") or f"PAGE-{pidx:02d}")
        page_title = str(page.get("title") or page_id)
        layout = _as_dict(page.get("layout"))
        page_canvas = _as_dict(layout.get("canvas"))
        page["page_id"] = page_id
        page["page_name"] = page_title
        page["canvas"] = {
            "width": int(page_canvas.get("w") or canvas_w),
            "height": int(page_canvas.get("h") or canvas_h),
            "background": colors.get("background", "#F4F7FA"),
        }

        components = []
        visuals = []
        z = 0

        # Preserve the source page title/purpose in the report header area.
        header_box = geom(layout.get("header"))
        title_box = dict(header_box)
        if title_box["height"] >= 48:
            title_box["height"] = max(32, title_box["height"] // 2 - 2)
        if header_box["width"] and header_box["height"]:
            components.append({
                "component_id": f"{page_id}_HEADER",
                "component_type": "header", "type": "header",
                "name": page_title, "label": page_title,
                "text": page_title, "visible_text": page_title,
                "target_geometry": title_box, "geometry": title_box,
                "z_order": z, "style": {}, "typography": {
                    "family": family, "size_px": font_specs["title"]["size_px"],
                    "weight": 700, "color": colors.get("text", colors.get("text_primary", "#172B3A"))},
                "source_json_component": {"page_title": page_title},
            })
            z += 1

        purpose = str(page.get("purpose") or page.get("decision_question") or "").strip()
        if purpose and header_box["width"] and header_box["height"] >= 48:
            title_height = title_box["height"]
            sub_y = header_box["y"] + title_height + 4
            sub_box = {
                "x": header_box["x"], "y": sub_y,
                "width": header_box["width"],
                "height": max(18, header_box["y"] + header_box["height"] - sub_y),
            }
            components.append({
                "component_id": f"{page_id}_PURPOSE",
                "component_type": "text", "type": "text",
                "name": "Page purpose", "label": "Page purpose",
                "text": purpose, "visible_text": purpose,
                "target_geometry": sub_box, "geometry": sub_box,
                "z_order": z, "style": {}, "typography": {
                    "family": family, "size_px": font_specs["body"]["size_px"],
                    "weight": 400, "color": colors.get("muted", colors.get("text_secondary", "#607586"))},
                "source_json_component": {"purpose": purpose},
            })
            z += 1

        # Use each page's declared navigation bounds and items.
        nav = _as_dict(page.get("navigation"))
        nav_box = geom(layout.get("navigation"))
        if nav_box["width"] and nav_box["height"]:
            nav_items = nav.get("items", [])
            components.append({
                "component_id": f"{page_id}_NAV",
                "component_type": "navigation", "type": "navigation",
                "name": "Page navigation", "label": "Page navigation",
                "text": "Page navigation", "visible_text": "Page navigation",
                "target_geometry": nav_box, "geometry": nav_box,
                "z_order": z, "navigation_items": nav_items,
                "source_json_component": {"navigation": nav},
            })
            z += 1

        for idx, raw in enumerate(page.get("components", []) or [], 1):
            if not isinstance(raw, dict):
                continue
            item = dict(raw)
            cid = str(item.get("id") or f"{page_id}_COMP_{idx:02d}")
            raw_type = str(item.get("type") or "").casefold()
            label = str(item.get("label") or item.get("title") or cid)
            bounds = geom(item.get("bounds"))
            if not bounds["width"] or not bounds["height"]:
                bounds = _geometry_from_component(item, page, design) or bounds
            mids = [str(x).strip() for x in (item.get("measure_ids") or []) if str(x).strip()]
            columns = [str(x).strip() for x in (item.get("columns") or []) if str(x).strip()]
            dimension = str(item.get("dimension") or "").strip()
            if not columns and dimension:
                columns = [x.strip() for x in dimension.split(",") if x.strip()]
            status = str(item.get("status") or "").casefold()
            gate_note = str(item.get("gate_note") or "")
            gate = "blocked" if status in {"blocked", "rejected"} else (
                "conditional" if status in {"conditional", "pending", "review"} else "")
            common = {
                **item,
                "component_id": cid, "name": label, "label": label,
                "target_geometry": bounds, "geometry": bounds,
                "z_order": z, "status_gate": gate,
                "model_gate_note": gate_note,
                "status_or_gate": gate, "grain": item.get("grain", ""),
                "source_json_component": item,
                "style": {
                    "background": colors.get("surface", "#FFFFFF"),
                    "foreground": colors.get("text", colors.get("text_primary", "#172B3A")),
                    "border_color": colors.get("border", "#D9E2EC"),
                    "corner_radius_px": spacing.get("card_radius", 8),
                },
                "typography": {
                    "family": family, "size_px": font_specs["body"]["size_px"],
                    "weight": font_specs["body"]["weight"], "color": text_color,
                },
            }

            if raw_type == "slicer":
                common["typography"] = {
                    "family": family,
                    "size_px": font_specs["slicer_label"]["size_px"],
                    "weight": font_specs["slicer_label"]["weight"],
                    "color": text_color,
                    "slicer_value_size_px": font_specs["slicer_value"]["size_px"],
                }
                field = columns[0] if columns else dimension or label
                common.update({
                    "component_type": "slicer", "type": "slicer",
                    "text": label, "visible_text": label,
                    "mapping_placeholder": field,
                    "field_requirements": [{"field_placeholder": field, "role": "slicer"}],
                })

            elif raw_type == "kpi_card":
                common["typography"] = {
                    "family": family,
                    "size_px": font_specs["metric"]["size_px"],
                    "weight": font_specs["metric"]["weight"],
                    "color": text_color,
                    "kpi_value_size_px": font_specs["metric"]["size_px"],
                    "kpi_label_size_px": font_specs["kpi_label"]["size_px"],
                }
                mid = mids[0] if mids else ""
                placeholder = f"MEASURE_ID:{mid}" if mid else label
                common.update({
                    "component_type": "kpi_card", "type": "kpi_card",
                    "text": label, "visible_text": label,
                    "measure_id": mid, "measure_ids": mids,
                    "mapping_placeholder": placeholder,
                })

            elif raw_type in {
                "line_chart", "bar_chart", "column_chart", "donut_chart",
                "pie_chart", "area_chart", "scatter_chart", "combo_chart",
                "table", "matrix", "waterfall_chart", "funnel_chart",
                "map", "treemap", "ribbon_chart", "gauge", "chart",
            }:
                reqs = []
                for col in columns:
                    reqs.append({"field_placeholder": col, "role": "category"})
                for mid in mids:
                    reqs.append({"field_placeholder": f"MEASURE_ID:{mid}", "role": "measure"})
                visual_type_name = {
                    "line_chart": "lineChart", "bar_chart": "clusteredBarChart",
                    "column_chart": "clusteredColumnChart", "donut_chart": "donutChart",
                    "pie_chart": "pieChart", "area_chart": "areaChart",
                    "scatter_chart": "scatterChart", "combo_chart": "lineClusteredColumnComboChart",
                    "table": "tableEx", "matrix": "pivotTable",
                    "waterfall_chart": "waterfallChart", "funnel_chart": "funnel",
                    "map": "map", "treemap": "treemap", "ribbon_chart": "ribbonChart",
                    "gauge": "gauge", "chart": "clusteredBarChart",
                }.get(raw_type, raw_type)
                common.update({
                    "component_type": "chart_panel", "type": "chart_panel",
                    "text": label, "visible_text": label,
                    "visual_id": cid, "visual_title": label,
                    "visual_type": visual_type_name,
                    "field_requirements": reqs, "measure_ids": mids,
                    "dimension": ", ".join(columns),
                })
                visuals.append({
                    "visual_id": cid, "title": label,
                    "visual_type": visual_type_name,
                    "source_visual_type": raw_type,
                    "target_geometry": bounds,
                    "field_requirements": reqs,
                    "measure_ids": mids,
                    "configuration": {
                        "background": colors.get("surface"),
                        "border": colors.get("border"),
                        "typography": {
                            "visual_title": {"size_px": font_specs["chart_title"]["size_px"],
                                             "weight": font_specs["chart_title"]["weight"],
                                             "color": text_color},
                            "chart_axis": {"size_px": font_specs["chart_axis"]["size_px"],
                                           "weight": font_specs["chart_axis"]["weight"],
                                           "color": muted_color},
                            "data_label": {"size_px": font_specs["data_label"]["size_px"],
                                           "weight": font_specs["data_label"]["weight"],
                                           "color": text_color},
                            "table_header": {"size_px": font_specs["table_header"]["size_px"],
                                             "weight": font_specs["table_header"]["weight"],
                                             "color": text_color},
                            "table_body": {"size_px": font_specs["table_body"]["size_px"],
                                           "weight": font_specs["table_body"]["weight"],
                                           "color": text_color},
                            "legend": {"size_px": font_specs["legend"]["size_px"],
                                       "weight": font_specs["legend"]["weight"],
                                       "color": text_color},
                        },
                    },
                    "z_order": z, "status_or_gate": gate,
                    "model_gate_note": gate_note,
                    "grain": item.get("grain", ""),
                    "source_bq_ids": item.get("bq_ids", []),
                    "dimension": ", ".join(columns),
                })

            elif raw_type == "placeholder":
                common.update({
                    "component_type": "visual_panel_placeholder",
                    "type": "visual_panel_placeholder",
                    "text": label, "visible_text": label,
                    "visual_title": label, "field_requirements": [],
                    "status_or_gate": "blocked" if status == "blocked" else gate,
                    "model_gate_note": gate_note,
                    "workbook_mapped": {},
                })

            elif raw_type == "warning_note":
                note_text = gate_note or str(item.get("text") or item.get("note") or "")
                title_h = max(28, min(48, int(bounds["height"] * 0.24)))
                title_component = {
                    **common,
                    "component_id": f"{cid}_TITLE",
                    "component_type": "text", "type": "text",
                    "name": label, "label": label,
                    "text": label, "visible_text": label,
                    "target_geometry": {**bounds, "height": title_h},
                    "geometry": {**bounds, "height": title_h},
                    "typography": {"family": family,
                                   "size_px": font_specs["warning_title"]["size_px"],
                                   "weight": font_specs["warning_title"]["weight"],
                                   "color": text_color},
                }
                components.append(title_component)
                if note_text:
                    body_bounds = {"x": bounds["x"], "y": bounds["y"] + title_h,
                                   "width": bounds["width"],
                                   "height": max(12, bounds["height"] - title_h)}
                    components.append({
                        **common,
                        "component_id": f"{cid}_BODY",
                        "component_type": "text", "type": "text",
                        "name": f"{label} details", "label": f"{label} details",
                        "text": note_text, "visible_text": note_text,
                        "target_geometry": body_bounds, "geometry": body_bounds,
                        "typography": {"family": family,
                                       "size_px": font_specs["warning_body"]["size_px"],
                                       "weight": font_specs["warning_body"]["weight"],
                                       "color": muted_color},
                    })
                z += 1
                continue

            elif raw_type == "text_note":
                note_text = gate_note or str(item.get("text") or item.get("note") or "")
                display = f"{label}\n\n{note_text}" if note_text else label
                common.update({
                    "component_type": "text", "type": "text",
                    "text": display, "visible_text": display,
                    "typography": {
                        "family": family, "size_px": font_specs["body"]["size_px"],
                        "weight": 400, "color": colors.get("text", colors.get("text_primary", "#172B3A"))},
                })
            else:
                # Unknown source component is preserved as visible audit text.
                fallback_text = str(item.get("text") or item.get("gate_note") or label)
                common.update({
                    "component_type": "text", "type": "text",
                    "text": fallback_text, "visible_text": fallback_text,
                    "unsupported_source_type": raw_type,
                })

            components.append(common)
            z += 1

        page["components"] = components
        page["visuals"] = visuals
        page["filters"] = []
        normalized_pages.append(page)

    if not normalized_pages:
        raise ValueError("Step-4 dashboard JSON contains no valid pages.")
    design["pages"] = normalized_pages
    design["source_specification_metadata"] = {
        "specification_id": design.get("schema_version"),
        "specification_version": design.get("schema_version"),
        "project": design.get("project"),
        "global_warnings": design.get("warnings", []),
        "global_filters": design.get("filters", []),
        "original_page_count": len(normalized_pages),
        "original_component_count": source_component_count,
        "original_specification": source_snapshot,
    }
    return design



def _is_portfolio_analytics_schema(design: dict) -> bool:
    """Detect the Goldman Sachs portfolio JSON schema (design_system + global_filters + page.visuals)."""
    return (
        isinstance(design, dict)
        and isinstance(design.get("pages"), list)
        and isinstance(design.get("design_system"), dict)
        and isinstance(design.get("canvas"), dict)
        and isinstance(design.get("global_filters"), list)
        and any(isinstance(p, dict) and p.get("id") and isinstance(p.get("visuals"), list)
                for p in design.get("pages", []))
    )


def adapt_portfolio_analytics_json(design: dict) -> dict:
    """
    Adapt the supplied portfolio analytics JSON into the generator's canonical structure.
    Preserves source definitions, page geometry, global filters, navigation and gate notes.
    """
    design = json.loads(json.dumps(design, ensure_ascii=False))
    source_snapshot = json.loads(json.dumps(design, ensure_ascii=False))
    canvas = _as_dict(design.get("canvas"))
    width = int(canvas.get("width") or 1920)
    height = int(canvas.get("height") or 1080)
    ds = _as_dict(design.get("design_system"))
    colors = _as_dict(ds.get("colors"))
    typography = _as_dict(ds.get("typography"))
    scale = _as_dict(typography.get("scale_px"))
    family = str(typography.get("family_primary") or "Segoe UI")
    spacing = _as_dict(ds.get("spacing"))
    card_style = _as_dict(ds.get("card_style"))

    # Translate the source design tokens into the style vocabulary used by PBIR builders.
    design["design_system"] = {
        "colors": {
            "background": colors.get("background", "#F3F6FA"),
            "page_background": colors.get("background", "#F3F6FA"),
            "panel": colors.get("surface", "#FFFFFF"),
            "surface": colors.get("surface", "#FFFFFF"),
            "surface_alt": colors.get("surface_alt", "#EAF0F6"),
            "primary_navy": colors.get("primary", "#123B5D"),
            "accent_blue": colors.get("primary_light", "#2F6B8A"),
            "accent_teal": colors.get("accent", "#00A6A0"),
            "text_primary": colors.get("text_primary", "#172B3A"),
            "text_secondary": colors.get("text_secondary", "#526575"),
            "border": colors.get("border", "#D7E0E8"),
            "warning": colors.get("warn", "#B7791F"),
            "negative": colors.get("bad", "#B44B4B"),
            "positive": colors.get("good", "#168A83"),
            "info": colors.get("primary_light", "#2F6B8A"),
        },
        "typography": {
            "family": family,
            "hierarchy": {
                "dashboard_title": {"size_px": scale.get("page_title", 30), "color": colors.get("text_primary", "#172B3A"), "weight": 700},
                "section_heading": {"size_px": scale.get("section_heading", 18), "color": colors.get("text_primary", "#172B3A"), "weight": 600},
                "kpi_value": {"size_px": scale.get("kpi_value", 28), "color": colors.get("text_primary", "#172B3A"), "weight": 700},
                "kpi_label": {"size_px": scale.get("kpi_label", 12), "color": colors.get("text_secondary", "#526575"), "weight": 600},
                "visual_title": {"size_px": scale.get("visual_title", 15), "color": colors.get("text_primary", "#172B3A"), "weight": 600},
                "body": {"size_px": scale.get("body", 13), "color": colors.get("text_secondary", "#526575"), "weight": 400},
                "chart_axis": {"size_px": scale.get("axis", 12), "color": colors.get("text_secondary", "#526575"), "weight": 400},
                "data_label": {"size_px": scale.get("data_label", 12), "color": colors.get("text_primary", "#172B3A"), "weight": 600},
                "table_header": {"size_px": scale.get("body", 13), "color": colors.get("text_primary", "#172B3A"), "weight": 600},
                "table_body": {"size_px": scale.get("body", 13), "color": colors.get("text_primary", "#172B3A"), "weight": 400},
                "legend": {"size_px": scale.get("axis", 12), "color": colors.get("text_secondary", "#526575"), "weight": 400},
                "slicer_label": {"size_px": scale.get("body", 13), "color": colors.get("text_primary", "#172B3A"), "weight": 600},
                "slicer_value": {"size_px": scale.get("body", 13), "color": colors.get("text_primary", "#172B3A"), "weight": 400},
                "micro_label": {"size_px": scale.get("footnote", 12), "color": colors.get("text_secondary", "#526575"), "weight": 400},
            },
        },
        "spacing": spacing,
        "borders": {
            "card_color": card_style.get("border_color", colors.get("border", "#D7E0E8")),
            "card_radius_px": card_style.get("radius_px", 12),
            "width_px": card_style.get("border_px", 1),
        },
    }
    design["theme_tokens"] = {
        "canvas": colors.get("background", "#F3F6FA"),
        "panel": colors.get("surface", "#FFFFFF"),
        "primary": colors.get("primary", "#123B5D"),
        "accent": colors.get("accent", "#00A6A0"),
        "warning": colors.get("warn", "#B7791F"),
        "panel_border": colors.get("border", "#D7E0E8"),
        "muted_text": colors.get("text_secondary", "#526575"),
    }
    design["global_observed"] = {"page_dimensions_px": {"width": width, "height": height}}

    nav_items = _as_dict(design.get("navigation")).get("items", [])
    fixed = _as_dict(canvas.get("fixed_regions"))
    filter_region = _as_dict(fixed.get("filters"))
    filter_x = int(filter_region.get("x", 48))
    filter_y = int(filter_region.get("y", 168))
    filter_w = int(filter_region.get("w", 1824))
    filter_h = int(filter_region.get("h", 72))
    global_filters = design.get("global_filters", []) or []
    gap = 16
    slicer_w = max(180, int((filter_w - gap * max(0, len(global_filters)-1)) / max(1, len(global_filters))))

    def field_ref(raw):
        """Convert Table.Column or Table[Column] to the mapping workbook's canonical form."""
        value = str(raw or "").strip()
        if not value:
            return ""
        m = re.match(r"^([^\[\]]+)\[([^\]]+)\]$", value)
        if m:
            return f"{m.group(1).strip()}[{m.group(2).strip()}]"
        if "." in value:
            table, column = value.split(".", 1)
            return f"{table.strip()}[{column.strip()}]"
        return value

    def geometry(bounds):
        b = _as_dict(bounds)
        return {
            "x": int(round(float(b.get("x", b.get("left", 0)) or 0))),
            "y": int(round(float(b.get("y", b.get("top", 0)) or 0))),
            "width": int(round(float(b.get("w", b.get("width", 0)) or 0))),
            "height": int(round(float(b.get("h", b.get("height", 0)) or 0))),
        }

    normalized_pages = []
    for pidx, raw_page in enumerate(design.get("pages", []), 1):
        if not isinstance(raw_page, dict):
            continue
        page = dict(raw_page)
        page_id = str(page.get("id") or f"PG-{pidx:02d}")
        page_title = str(page.get("title") or page_id)
        page["page_id"] = page_id
        page["page_name"] = page_title
        page["canvas"] = {"width": width, "height": height, "width_px": width,
                          "height_px": height, "background": colors.get("background", "#F3F6FA")}
        components, visuals = [], []
        z = 0

        header_region = _as_dict(fixed.get("header"))
        header_box = geometry(header_region)
        if header_box["width"] and header_box["height"]:
            title_h = min(40, max(28, header_box["height"] - 22))
            components.append({
                "component_id": f"{page_id}_HEADER", "component_type": "header",
                "name": page_title, "label": page_title, "text": page_title,
                "target_geometry": {**header_box, "height": title_h},
                "z_order": z, "typography": {"family": family, "size_px": scale.get("page_title", 30),
                    "weight": 700, "color": colors.get("text_primary", "#172B3A")}
            })
            z += 1
            subtitle = str(page.get("decision_question") or "")
            if subtitle:
                components.append({
                    "component_id": f"{page_id}_SUBTITLE", "component_type": "text",
                    "name": "Decision question", "label": "Decision question", "text": subtitle,
                    "target_geometry": {"x": header_box["x"], "y": header_box["y"] + title_h + 2,
                                        "width": header_box["width"], "height": max(18, header_box["height"]-title_h-2)},
                    "z_order": z, "typography": {"family": family, "size_px": scale.get("body", 13),
                        "weight": 400, "color": colors.get("text_secondary", "#526575")}
                })
                z += 1

        nav_region = _as_dict(fixed.get("navigation"))
        nav_box = geometry(nav_region)
        if nav_box["width"] and nav_box["height"]:
            components.append({
                "component_id": f"{page_id}_NAV", "component_type": "navigation",
                "name": "Page navigation", "label": "Page navigation", "text": "Page navigation",
                "target_geometry": nav_box, "z_order": z,
                "navigation_items": nav_items, "background": colors.get("surface", "#FFFFFF")
            })
            z += 1

        # Add each global filter on every page. Mapping remains explicit and reviewable.
        for fidx, flt in enumerate(global_filters):
            if not isinstance(flt, dict):
                continue
            fid = str(flt.get("id") or f"FLT-{fidx+1:02d}")
            field = field_ref(flt.get("field"))
            label = str(flt.get("label") or field or fid)
            gx = filter_x + fidx * (slicer_w + gap)
            g = {"x": gx, "y": filter_y, "width": slicer_w, "height": filter_h}
            components.append({
                "component_id": f"{page_id}_{fid}", "component_type": "slicer",
                "name": label, "label": label, "text": label,
                "target_geometry": g, "z_order": z,
                "mapping_placeholder": field, "field_requirements": [
                    {"field_placeholder": field, "role": "slicer"}
                ],
                "filter_control": flt.get("control", ""),
                "default": flt.get("default", ""),
                "sync_group": flt.get("sync_group", ""),
                "filter_status": flt.get("status", ""),
                "model_gate_note": flt.get("note", ""),
                "typography": {"family": family, "size_px": scale.get("body", 13),
                    "weight": 600, "color": colors.get("text_primary", "#172B3A"),
                    "slicer_value_size_px": scale.get("body", 13)}
            })
            z += 1

        for vidx, raw_visual in enumerate(page.get("visuals", []) or [], 1):
            if not isinstance(raw_visual, dict):
                continue
            item = dict(raw_visual)
            visual_id = str(item.get("id") or f"{page_id}_VIS-{vidx:02d}")
            title = str(item.get("title") or visual_id)
            kind_raw = str(item.get("type") or "barChart")
            kind = visual_type(kind_raw) or kind_raw
            bounds = geometry(item.get("bounds"))
            fields = _as_dict(item.get("fields"))
            requirements = []
            for role_key in ("axis", "rows", "columns", "legend", "details"):
                raw_value = fields.get(role_key)
                vals = raw_value if isinstance(raw_value, list) else ([raw_value] if raw_value else [])
                for value in vals:
                    ref = field_ref(value)
                    if ref:
                        role = "legend" if role_key == "legend" else "category"
                        requirements.append({"field_placeholder": ref, "role": role})
            raw_values = fields.get("values", [])
            raw_values = raw_values if isinstance(raw_values, list) else ([raw_values] if raw_values else [])
            measure_ids = []
            for value in raw_values:
                text_value = str(value or "").strip()
                m = re.fullmatch(r"measure:(M-[A-Za-z0-9_-]+)", text_value, re.I)
                if m:
                    measure_ids.append(m.group(1))
                elif text_value:
                    requirements.append({"field_placeholder": field_ref(text_value), "role": "measure"})
            for mid in item.get("m_ids", []) or []:
                mid = str(mid).strip()
                if mid and mid not in measure_ids:
                    measure_ids.append(mid)

            # Text notes are authored as text boxes, not fake data visuals.
            if kind in {"textbox", "textBox", "text_box"} or str(item.get("type")).casefold() in {"textbox", "text_box"}:
                note = str(fields.get("text") or item.get("subtitle") or item.get("gate_note") or "")
                components.append({
                    "component_id": visual_id, "component_type": "text",
                    "name": title, "label": title, "text": f"{title}\n{note}" if note else title,
                    "target_geometry": bounds, "z_order": z,
                    "typography": {"family": family, "size_px": scale.get("body", 13),
                        "weight": 400, "color": colors.get("text_secondary", "#526575")}
                })
                z += 1
                continue

            gate_status = str(item.get("status") or "").casefold()
            gate = "blocked" if gate_status in {"blocked", "rejected"} else (
                "conditional" if gate_status in {"conditional", "pending", "review"} else "")
            gate_note = str(item.get("gate_note") or "")
            config = {
                "background": colors.get("surface", "#FFFFFF"),
                "border": colors.get("border", "#D7E0E8"),
                "typography": {
                    "visual_title": {"size_px": scale.get("visual_title", 15), "color": colors.get("text_primary", "#172B3A")},
                    "chart_axis": {"size_px": scale.get("axis", 12), "color": colors.get("text_secondary", "#526575")},
                    "data_label": {"size_px": scale.get("data_label", 12), "color": colors.get("text_primary", "#172B3A")},
                    "table_header": {"size_px": scale.get("body", 13), "color": colors.get("text_primary", "#172B3A")},
                    "table_body": {"size_px": scale.get("body", 13), "color": colors.get("text_primary", "#172B3A")},
                    "legend": {"size_px": scale.get("axis", 12), "color": colors.get("text_secondary", "#526575")},
                }
            }
            visuals.append({
                "visual_id": visual_id, "title": title, "visual_type": kind,
                "source_visual_type": kind_raw, "target_geometry": bounds,
                "field_requirements": requirements, "measure_ids": measure_ids,
                "configuration": config, "z_order": z,
                "status_or_gate": gate, "model_gate_note": gate_note,
                "source_status": item.get("status", ""),
                "source_gate_note": gate_note,
                "grain": item.get("grain", ""),
                "source_bq_ids": item.get("bq_ids", []),
                "source_m_ids": item.get("m_ids", []),
                "source_fields": fields,
                "sort": item.get("sort", ""), "format": item.get("format", ""),
                "subtitle": item.get("subtitle", ""), "alt_text": item.get("alt_text", ""),
                "interactions": item.get("interactions", {}),
                "conditional_format": item.get("conditional_format"),
            })
            z += 1

        footer_region = _as_dict(fixed.get("footer"))
        footer_box = geometry(footer_region)
        footer_text = str(page.get("footer") or "")
        if footer_text and footer_box["width"] and footer_box["height"]:
            components.append({
                "component_id": f"{page_id}_FOOTER", "component_type": "footer",
                "name": "Data caveat / footer", "label": "Data caveat / footer",
                "text": footer_text, "target_geometry": footer_box, "z_order": z,
                "typography": {"family": family, "size_px": scale.get("footnote", 12),
                    "weight": 400, "color": colors.get("text_secondary", "#526575")}
            })

        page["components"] = components
        page["visuals"] = visuals
        page["filters"] = []
        page["canvas"] = {"width": width, "height": height, "background": colors.get("background", "#F3F6FA")}
        normalized_pages.append(page)

    if not normalized_pages:
        raise ValueError("Portfolio analytics JSON contains no valid pages.")
    design["pages"] = normalized_pages
    design["source_specification_metadata"] = {
        "specification_id": design.get("schema_version"),
        "specification_version": design.get("schema_version"),
        "project": design.get("project", {}),
        "global_filters": global_filters,
        "navigation": design.get("navigation", {}),
        "global_warnings": design.get("warnings", []),
        "original_page_count": len(normalized_pages),
        "original_component_count": sum(len(p.get("visuals", [])) for p in source_snapshot.get("pages", []) if isinstance(p, dict)),
        "original_specification": source_snapshot,
        "measure_catalog": [],
    }
    return design


def normalize_design_structure(design: dict) -> dict:
    """Universal, loss-minimizing adapter for common dashboard JSON schema variants."""
    if not isinstance(design, dict):
        raise ValueError("Dashboard design JSON root must be a JSON object.")
    # Dedicated adapter for the supplied portfolio JSON (design_system/global_filters/pages[].visuals).
    if _is_portfolio_analytics_schema(design):
        return adapt_portfolio_analytics_json(design)

    # Handle the Step-4 dashboard JSON schema (schema_version/project/canvas/theme/pages[id]).
    # It must be adapted before Apollo/generic detection because its page keys use id, not page_id.
    if _is_step4_dashboard_schema(design):
        return adapt_step4_dashboard_json(design)

    # First adapt Apollo's root-level components/measures/theme into page-local PBIR inputs.
    design = adapt_apollo_architecture_json(design)
    # Discover page arrays under common names, including one nested metadata wrapper.
    pages = _first_present(design, ("pages", "report_pages", "dashboard_pages", "tabs", "sheets"))
    if not isinstance(pages, list):
        for key in ("dashboard", "report", "design", "metadata", "payload"):
            nested = design.get(key)
            if isinstance(nested, dict):
                pages = _first_present(nested, ("pages", "report_pages", "dashboard_pages", "tabs", "sheets"))
                if isinstance(pages, list): break
    if not isinstance(pages, list) or not pages:
        raise ValueError("Could not locate a non-empty pages array. Accepted keys: pages/report_pages/dashboard_pages/tabs/sheets.")

    normalized_pages = []
    for pidx, raw_page in enumerate(pages, 1):
        if not isinstance(raw_page, dict): continue
        page = dict(raw_page)
        page_id = str(_first_present(page, ("page_id", "id", "name", "key"), f"PAGE-{pidx:02d}"))
        page_name = str(_first_present(page, ("page_name", "display_name", "displayName", "title", "name"), page_id))
        canvas_raw = _as_dict(_first_present(page, ("canvas", "page_size", "dimensions"), {}))
        width = int(canvas_raw.get("width_px") or canvas_raw.get("width") or 1920)
        height = int(canvas_raw.get("height_px") or canvas_raw.get("height") or 1080)
        page["page_id"], page["page_name"] = page_id, page_name
        page["canvas"] = {**canvas_raw, "width": width, "height": height,
                          "width_px": width, "height_px": height, "aspect_ratio": width / height,
                          "reference_width": width, "reference_height": height}
        raw_components = _first_present(page, ("components", "elements", "visuals", "objects", "items", "widgets"), [])
        if isinstance(raw_components, dict):
            raw_components = list(raw_components.values())
        if not isinstance(raw_components, list): raw_components = []
        typed = []
        for idx, raw in enumerate(raw_components, 1):
            if not isinstance(raw, dict): continue
            item = dict(raw)
            observed = _as_dict(item.get("observed"))
            mapped = _as_dict(_first_present(item, ("workbook_mapped", "mapping", "data_mapping", "mapped", "semantic_mapping"), {}))
            raw_type = str(_first_present(item, ("visual_type", "component_type", "type", "element_type", "kind"), ""))
            cid = str(_first_present(item, ("component_id", "visual_id", "id", "key"), f"{page_id}_COMP-{idx:02d}"))
            title = str(_first_present(item, ("title_or_label", "title", "label", "name", "display_name"),
                                       _first_present(observed, ("text_observed", "text", "label_observed", "label"), cid)))
            ctype = _component_kind(raw_type, cid, title)
            typed.append((idx, item, observed, mapped, raw_type, cid, title, ctype))
        counts = {"filters": sum(t[7] == "slicer" for t in typed),
                  "kpis": sum(t[7] == "kpi_card" for t in typed),
                  "visuals": sum(t[7] == "chart_panel" for t in typed)}
        order = {"filter": 0, "kpi": 0, "visual": 0}
        components, visual_defs = [], []
        for idx, item, observed, mapped, raw_type, cid, title, ctype in typed:
            bounds = _geometry_from_component(item, page, design)
            if bounds is None:
                key = "filter" if ctype == "slicer" else "kpi" if ctype == "kpi_card" else "visual" if ctype == "chart_panel" else None
                bounds = _infer_missing_geometry(ctype, cid, idx, counts, order)
                if key: order[key] += 1
                if bounds is None: bounds = {"x": 0, "y": 0, "width": 0, "height": 0}
                log.warning("Geometry inferred or unavailable for %s (%s).", cid, page_name)
            text_value = str(_first_present(observed, ("text_observed", "text", "label_observed", "label"),
                                            _first_present(item, ("text", "visible_text"), title)))
            normalized = {**item, "component_id": cid, "name": title, "label": title,
                          "text": text_value, "visible_text": text_value,
                          "source_visual_type": raw_type, "component_type": ctype,
                          "target_geometry": bounds, "geometry": bounds,
                          "style": _as_dict(observed.get("style") or item.get("style")),
                          "typography": _as_dict(item.get("typography") or observed.get("typography")),
                          "workbook_mapped": mapped, "mapping_status": mapped.get("mapping_status", "unverified")}
            if ctype == "slicer":
                # Source table alone is not a field mapping. Keep a clear manual-review placeholder.
                field_ref = _first_present(mapped, ("field_reference", "column_reference", "field", "column", "source_column"))
                if not field_ref:
                    field_ref = title
                normalized["mapping_placeholder"] = str(field_ref)
            elif ctype == "kpi_card":
                mid = str(_first_present(mapped, ("measure_id", "kpi_id", "metric_id"), item.get("measure_id", "")))
                normalized["measure_id"] = mid
                normalized["mapping_placeholder"] = str(_first_present(item, ("mapping_placeholder",), _first_present(mapped, ("measure_name", "measure", "measure_or_kpi"), f"MEASURE_ID:{mid}" if mid else title)))
                # Attach the authoritative measure-catalog definition to the component.
                catalog = _as_dict(_as_dict(design.get("source_specification_metadata")).get("measure_catalog"))
                if isinstance(design.get("source_specification_metadata", {}).get("measure_catalog"), list):
                    catalog = {str(x.get("measure_id")): x for x in design["source_specification_metadata"]["measure_catalog"] if isinstance(x, dict)}
                measure_meta = catalog.get(mid, {}) if mid else {}
                normalized["measure_catalog_entry"] = measure_meta
                normalized["dax_formula"] = measure_meta.get("dax_formula", "")
                normalized["format_string"] = measure_meta.get("format_string", "")
                normalized["measure_status"] = measure_meta.get("status", "")
                if str(measure_meta.get("status", "")).casefold() == "hold":
                    normalized["status_gate"] = "blocked"
                if measure_meta.get("validation_notes"):
                    normalized["model_gate_note"] = " | ".join(x for x in [str(normalized.get("model_gate_note") or ""), str(measure_meta.get("validation_notes"))] if x)
                normalized["kpi_label"] = title
                normalized["gate_text"] = _first_present(mapped, ("status_gate", "status_or_gate", "status"), "")
            elif ctype == "chart_panel":
                measure_id = _first_present(mapped, ("measure_id_reference", "measure_id", "kpi_id", "metric_id"), "")
                measure_req = str(_first_present(mapped, ("measure_or_kpi", "measure", "y_axis", "measure_reference"), ""))
                dims = _split_field_refs(_first_present(mapped, ("dimension_column_reference", "dimensions_or_fields", "dimensions", "fields", "x_axis"), []))
                reqs = []
                if measure_req:
                    for measure_name in _split_field_refs(measure_req):
                        reqs.append({"field_placeholder": measure_name, "role": "measure"})
                elif measure_id:
                    measure_ids = [x.strip() for x in re.split(r"\s*(?:\+|;|,)\s*", str(measure_id)) if x.strip()]
                    for mid in measure_ids:
                        reqs.append({"field_placeholder": f"MEASURE_ID:{mid}", "role": "measure"})
                for dim in dims: reqs.append({"field_placeholder": dim, "role": "category"})
                legend_refs = _split_field_refs(_first_present(mapped, ("legend_column_reference", "legend", "series"), []))
                for ref in legend_refs: reqs.append({"field_placeholder": ref, "role": "legend"})
                raw_chart = str(_first_present(mapped, ("chart_type", "visual_type", "chart", "type"), raw_type))
                resolved = visual_type(raw_chart)
                visual_id = str(_first_present(mapped, ("visual_id",), cid))
                normalized.update({"visual_id": visual_id, "visual_title": title,
                                   "visual_type_source": raw_chart, "source_chart_type": raw_chart,
                                   "chart_type_identifiable": bool(resolved), "field_requirements": reqs,
                                   "grain": _first_present(mapped, ("output_grain", "grain"), ""),
                                   "status_or_gate": _first_present(mapped, ("status_gate", "status_or_gate", "status"), "")})
                normalized["component_type"] = "chart_panel"
                visual_defs.append({"visual_id": visual_id, "title": title, "visual_type": resolved or raw_chart,
                                    "source_visual_type": raw_type, "target_geometry": bounds,
                                    "field_requirements": reqs, "configuration": _as_dict(mapped.get("configuration")),
                                    "z_order": idx, "status_or_gate": normalized["status_or_gate"],
                                    "grain": normalized["grain"]})
            components.append(normalized)
        page["components"] = components
        page["visuals"] = visual_defs
        page["filters"] = page.get("filters", []) or []
        normalized_pages.append(page)
    if not normalized_pages:
        raise ValueError("Page array was found but contained no valid page objects.")
    design["pages"] = normalized_pages
    return design



def _infer_requirement_role(req: dict, inventory: dict | None = None) -> str:
    explicit = str(req.get("role") or "").strip().casefold()
    if explicit:
        if explicit in {"measure", "value", "y", "values"}:
            return "measure"
        if explicit in {"legend", "series"}:
            return "legend"
        if explicit in {"slicer", "filter"}:
            return "slicer"
        return "category"

    table = str(req.get("table") or "").casefold()
    column = str(req.get("column") or "").casefold()
    dtype = ""
    if inventory and table and column:
        dtype = inventory.get("column_types", {}).get(table, {}).get(column, "")
    numeric_types = {"int64", "int32", "double", "decimal", "decimalnumber", "currency", "number"}
    non_measure_name = re.search(
        r"(^|_)(id|key|flag|code|zip|postal|phone|year|month|day|hour|status|type)$",
        column
    )
    if dtype in numeric_types and not non_measure_name:
        return "measure"
    return "category"


def collect_mapping_requirements(
    design: dict, inventory: dict | None = None
) -> list[dict]:
    """Collect every explicit JSON field requirement for human model mapping."""
    rows = []
    seen = set()

    def add(page_name, object_type, object_id, title, placeholder, role):
        key = (object_type, str(object_id), str(placeholder))
        if not placeholder or key in seen:
            return
        seen.add(key)
        rows.append({
            "Page": page_name, "Object Type": object_type,
            "Object ID": str(object_id), "Object Title": str(title),
            "Field Placeholder": str(placeholder), "Role": role,
            "Approved Model Reference": "", "Approval": "PENDING",
            "Validation": "NOT_CHECKED", "Build Status": "UNBOUND"
        })

    for page in design.get("pages", []):
        page_name = page.get("page_name") or page.get("page_id") or "Page"

        for visual in page.get("visuals", []) or []:
            visual_id = visual.get("visual_id", "")
            title = visual.get("title", "")
            for req in visual.get("field_requirements", []) or []:
                placeholder = get_field_placeholder(req)
                role = _infer_requirement_role(req, inventory)
                add(page_name, "VISUAL", visual_id, title, placeholder, role)

            for measure_id in visual.get("measure_ids", []) or []:
                measure_id = str(measure_id).strip()
                add(page_name, "VISUAL", visual_id, title, f"MEASURE_ID:{measure_id}", "measure")

        for component in page.get("components", []) or []:
            ctype = str(component.get("component_type", component.get("type", ""))).casefold()
            cid = str(component.get("component_id", ""))
            label = component.get("name") or component.get("label") or cid

            if ctype in {"kpi_card", "kpi", "card"}:
                placeholder = str(component.get("mapping_placeholder") or component.get("measure_id") or label)
                add(page_name, "KPI", cid, label, placeholder, "measure")
            elif ctype in {"slicer", "filter_chip"}:
                placeholder = str(component.get("mapping_placeholder") or label)
                add(page_name, "SLICER", cid, label, placeholder, "slicer")
            elif ctype == "visual_panel_placeholder":
                visual_id = str(component.get("visual_id") or cid)
                for req in component.get("field_requirements", []) or []:
                    placeholder = get_field_placeholder(req)
                    role = _infer_requirement_role(req, inventory)
                    add(page_name, "VISUAL", visual_id,
                        component.get("visual_title") or label, placeholder, role)

        for item in page.get("filters", []) or []:
            label = item.get("label", item.get("component_id", ""))
            add(page_name, "SLICER", item.get("component_id", ""),
                label, label, "slicer")
    return rows




def add_mapping_suggestions(rows: list[dict], inventory: dict) -> None:
    """Add exact/fuzzy field candidates for review; never approve or bind them."""
    column_candidates = []
    for table_key, cols in inventory["columns"].items():
        table = inventory["tables"].get(table_key, table_key)
        for col in cols.values():
            column_candidates.append((f"{table}[{col}]", norm(col), norm(f"{table}[{col}]"), "column"))
    measure_candidates = [
        (f'[{item["name"]}]', norm(item["name"]), norm(f'[{item["name"]}]'), "measure")
        for item in inventory["measures"].values()
    ]

    for row in rows:
        placeholder = str(row.get("Field Placeholder") or "").strip()
        role = str(row.get("Role") or "category").casefold()
        candidates = measure_candidates if role == "measure" else column_candidates

        raw_norm = norm(placeholder)
        qualified = [c for c in candidates if c[2] == raw_norm and raw_norm]
        if not qualified:
            qualified = [c for c in candidates if c[1] == raw_norm and raw_norm]
        if len(qualified) == 1:
            row["Suggested Model Reference"] = qualified[0][0]
            row["Match Status"] = "EXACT"
            row["Confidence"] = 1.0
            continue
        if len(qualified) > 1:
            row["Suggested Model Reference"] = "; ".join(c[0] for c in qualified)
            row["Match Status"] = "AMBIGUOUS_EXACT"
            row["Confidence"] = 1.0
            continue

        ranked = sorted(
            ((SequenceMatcher(None, raw_norm, c[1]).ratio(), c) for c in candidates if raw_norm),
            key=lambda item: item[0], reverse=True
        )
        if ranked and ranked[0][0] >= 0.82:
            score, candidate = ranked[0]
            row["Suggested Model Reference"] = candidate[0]
            row["Match Status"] = "SUGGESTION_ONLY"
            row["Confidence"] = round(score, 3)
        else:
            row["Suggested Model Reference"] = ""
            row["Match Status"] = "MISSING"
            row["Confidence"] = 0.0


def read_approved_mapping(path: Path | None, required_rows: list[dict], inventory: dict):
    by_key = {}
    if path is None:
        return by_key, required_rows

    wb = load_workbook(path, data_only=True, read_only=True)
    if "Field Mapping" not in wb.sheetnames:
        wb.close()
        raise ValueError("Mapping workbook must contain a 'Field Mapping' sheet.")
    ws = wb["Field Mapping"]
    headers = [str(v or "").strip() for v in next(
        ws.iter_rows(min_row=1, max_row=1, values_only=True)
    )]
    for values in ws.iter_rows(min_row=2, values_only=True):
        row = dict(zip(headers, values))
        key = (str(row.get("Object Type") or "").strip(),
               str(row.get("Object ID") or "").strip(),
               str(row.get("Field Placeholder") or "").strip())
        if str(row.get("Approval") or "").strip().upper() != "APPROVED":
            continue
        refs = parse_refs(row.get("Approved Model Reference"))
        role = str(row.get("Role") or "category").strip().casefold()
        validated = []
        statuses = []
        for ref in refs:
            info, status = validate_model_reference(ref, role, inventory)
            statuses.append(status)
            if info:
                validated.append(info)
        if refs and len(validated) == len(refs):
            by_key[key] = validated
    wb.close()

    updated = []
    for row in required_rows:
        key = (row["Object Type"], row["Object ID"], row["Field Placeholder"])
        if key in by_key:
            row["Approval"] = "APPROVED"
            row["Validation"] = "VALID"
            row["Build Status"] = "APPROVED"
            # Recreate current values from exact model validation for audit.
            row["Approved Model Reference"] = "; ".join(
                f'[{x["name"]}]' if x["kind"] == "measure"
                else f'{x["table"]}[{x["name"]}]'
                for x in by_key[key]
            )
        else:
            row["Validation"] = "PENDING_OR_INVALID"
            row["Build Status"] = "UNBOUND"
        updated.append(row)
    return by_key, updated


def write_mapping_workbook(path: Path, rows: list[dict], inventory: dict):
    wb = Workbook()
    ws = wb.active
    ws.title = "Field Mapping"
    headers = [
        "Page", "Object Type", "Object ID", "Object Title",
        "Field Placeholder", "Role", "Suggested Model Reference",
        "Match Status", "Confidence", "Approved Model Reference",
        "Approval", "Validation", "Build Status"
    ]
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h, "") for h in headers])

    ws2 = wb.create_sheet("Model Inventory")
    ws2.append(["Object Type", "Table", "Column / Measure"])
    for table in sorted(inventory["tables"].values()):
        for column in sorted(inventory["columns"].get(table.casefold(), {}).values()):
            ws2.append(["COLUMN", table, column])
    for item in sorted(inventory["measures"].values(), key=lambda x: x["name"].casefold()):
        ws2.append(["MEASURE", item["table"], item["name"]])

    ws3 = wb.create_sheet("Instructions")
    notes = [
        ["How to approve mappings"],
        ["1. Review the Model Inventory sheet. Do not guess based on similar names."],
        ["2. For category/slicer fields enter table[column], e.g. orders[order_status]."],
        ["3. For KPI/measure fields enter [Exact Measure Name], e.g. [Total Orders]."],
        ["4. JSON measure IDs are treated as references only; map them to an exact existing measure in the PBIP Model Inventory."],
        ["5. Multiple references may be separated by semicolons."],
        ["6. Change Approval to APPROVED only after confirming business meaning."],
        ["7. Do not map a payment amount to Revenue unless the business definition confirms it."],
        ["8. Do not put screenshot/sample values in the mapping workbook."],
        ["9. Suggested Model Reference is advisory only. Verify its business meaning before approval."],
        ["10. Save and CLOSE this workbook, then return to the generator console and press ENTER."],
        ["11. The current run resumes from the existing extracted project; do not launch the script again."]
    ]
    for row in notes:
        ws3.append(row)

    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions if sheet.max_row > 1 else "A1"
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        sheet.row_dimensions[1].height = 30
        for col in sheet.columns:
            letter = get_column_letter(col[0].column)
            max_len = max((len(str(c.value or "")) for c in col[:150]), default=12)
            sheet.column_dimensions[letter].width = min(max(max_len + 2, 14), 52)
    wb.save(path)


# ----------------------------- PBIR BUILDERS -----------------------------


def visual_type(label: str) -> str:
    """Resolve common human labels, aliases and compound chart labels to PBIR visual types."""
    raw = str(label or "").strip().casefold()
    value = re.sub(r"[_-]+", " ", raw)
    value = re.sub(r"\s+", " ", value).strip()
    canonical = {
        "linechart": "lineChart", "lineclusteredcolumncombochart": "lineClusteredColumnComboChart",
        "areachart": "areaChart", "clusteredbarchart": "clusteredBarChart",
        "barchart": "barChart", "clusteredcolumnchart": "clusteredColumnChart",
        "columnchart": "columnChart", "donutchart": "donutChart", "piechart": "pieChart",
        "hundredpercentstackedbarchart": "hundredPercentStackedBarChart",
        "hundredpercentstackedcolumnchart": "hundredPercentStackedColumnChart",
        "scatterchart": "scatterChart", "treemap": "treemap", "tableex": "tableEx",
        "pivottable": "pivotTable", "map": "map", "filledmap": "filledMap",
        "cardvisual": "cardVisual", "card": "cardVisual", "kpi": "cardVisual",
        "table": "tableEx", "matrix": "pivotTable",
        "slicer": "slicer", "textbox": "textbox", "text box": "textbox"
    }
    if value.replace(" ", "") in canonical:
        return canonical[value.replace(" ", "")]
    aliases = [
        (r"100\s*%\s*stacked\s*bar", "hundredPercentStackedBarChart"),
        (r"100\s*%\s*stacked\s*column", "hundredPercentStackedColumnChart"),
        (r"line.*clustered column|clustered column.*line|combo chart", "lineClusteredColumnComboChart"),
        (r"\b(donut|doughnut)\b", "donutChart"),
        (r"\bpie\b", "pieChart"),
        (r"\bscatter\b", "scatterChart"),
        (r"\bheat ?map\b", "pivotTable"),
        (r"\bmatrix\b", "pivotTable"),
        (r"\b(table|detail table)\b", "tableEx"),
        (r"\btreemap\b", "treemap"),
        (r"\bstacked\s+bar\b", "barChart"),
        (r"\bstacked\s+column\b", "columnChart"),
        (r"\b(horizontal\s+bar|clustered\s+bar|bar)\b", "clusteredBarChart"),
        (r"\b(clustered\s+column|column)\b", "clusteredColumnChart"),
        (r"\b(area)\b", "areaChart"),
        (r"\b(line|trend)\b", "lineChart"),
        (r"\b(histogram)\b", "clusteredColumnChart"),
        (r"\b(card|kpi)\b", "cardVisual"),
        (r"\b(slicer|filter)\b", "slicer"),
        (r"\b(text ?box|textbox)\b", "textbox"),
        (r"\b(map)\b", "map"),
    ]
    # Ambiguous compound labels resolve by explicit priority; source label is retained in audit.
    for pattern, result in aliases:
        if re.search(pattern, value):
            return result
    return ""



def make_visual_json(name: str, title: str, x: float, y: float, w: float, h: float,
                     z: int, kind: str, query_state: dict | None, colors: dict,
                     visual_schema: str, placeholder: bool = False,
                     palette_index: int = 0) -> dict:
    visual = {
        "visualType": kind,
        "drillFilterOtherVisuals": True,
        "objects": {}
    }
    if query_state:
        visual["query"] = {"queryState": query_state}
    if kind != "textbox":
        visual["visualContainerObjects"] = title_container_objects(
            title, colors
        )
    
    visual["objects"].update(
        build_visual_format_objects(kind, colors, palette_index)
    )
    if placeholder:
        visual["objects"]["general"] = [{
            "properties": {"altText": literal("'Mapping pending: " + title.replace("'", "''") + "'")}
        }]
    return {
        "$schema": visual_schema,
        "name": safe_id(name),
        "position": {
            "x": max(0, int(x)), "y": max(0, int(y)), "z": int(z),
            "height": max(40, int(h)), "width": max(80, int(w)),
            "tabOrder": int(z)
        },
        "visual": visual
    }

def make_textbox_visual(
    name: str,
    text: str,
    x: int, y: int, w: int, h: int,
    z: int,
    font_size_px: int,
    font_color: str,
    font_family: str,
    bold: bool,
    visual_schema: str
) -> dict:

    font_size_pt = round(font_size_px * 0.75, 2)

    return {
        "$schema": visual_schema,
        "name": safe_id(name),
        "position": {
            "x": max(0, x),
            "y": max(0, y),
            "z": z,
            "height": max(12, h),
            "width": max(50, w),
            "tabOrder": z
        },
        "visual": {
            "visualType": "textbox",
            "objects": {
                "general": [{
                    "properties": {
                        "paragraphs": [{
                            "textRuns": [{
                                "value": text,
                                "textStyle": {
                                    "fontFamily": font_family,
                                    "fontSize": f"{font_size_pt}pt",
                                    "bold": bold,
                                    "color": font_color
                                }
                            }]
                        }]
                    }
                }]
            },
            "drillFilterOtherVisuals": True
        }
    }


def make_page_navigator_visual(
    name: str,
    x: int, y: int, w: int, h: int,
    z: int,
    surface_color: str,
    visual_schema: str
) -> dict:

    return {
        "$schema": visual_schema,
        "name": safe_id(name),
        "position": {
            "x": max(0, x),
            "y": max(0, y),
            "z": z,
            "height": max(40, h),
            "width": max(80, w),
            "tabOrder": z
        },
        "visual": {
            "visualType": "pageNavigator",
            "objects": {},
            "visualContainerObjects": {
                "background": [{
                    "properties": {
                        "show": literal("true"),
                        "color": {
                            "solid": {
                                "color": literal(
                                    "'" + surface_color + "'"
                                )
                            }
                        },
                        "transparency": literal("0D")
                    }
                }]
            },
            "drillFilterOtherVisuals": True
        }
    }




def page_query_state(refs_by_role: dict, kind: str) -> dict | None:
    category = refs_by_role.get("category", [])
    measures = refs_by_role.get("measure", [])
    legends = refs_by_role.get("legend", [])
    def proj(items): return [ref_to_projection(x) for x in items]
    if kind == "cardVisual":
        if not measures:
            return None
        return {"Data": {"projections": proj(measures)}}
    if kind in {"tableEx", "pivotTable"}:
        if not category and not measures: return None
        result = {}
        if category: result["Rows"] = {"projections": proj(category)}
        if measures: result["Values"] = {"projections": proj(measures)}
        return result
    if kind == "treemap":
        if not category or not measures: return None
        result = {"Group": {"projections": proj(category)},
                  "Values": {"projections": proj(measures)}}
        if legends: result["Details"] = {"projections": proj(legends)}
        return result
    if kind == "scatterChart":
        # First two approved measures are X/Y; category fields become Details.
        if len(measures) < 2: return None
        result = {"X": {"projections": proj(measures[:1])},
                  "Y": {"projections": proj(measures[1:2])}}
        if category: result["Details"] = {"projections": proj(category)}
        if len(measures) > 2: result["Size"] = {"projections": proj(measures[2:3])}
        if legends: result["Legend"] = {"projections": proj(legends)}
        return result
    if kind == "lineClusteredColumnComboChart":
        if not category or not measures: return None
        return {"Category": {"projections": proj(category)},
                "ColumnY": {"projections": proj(measures[:1])},
                **({"LineY": {"projections": proj(measures[1:])}} if len(measures) > 1 else {})}
    if kind in {"donutChart", "pieChart"}:
        if not category or not measures: return None
        return {"Category": {"projections": proj(category)}, "Y": {"projections": proj(measures)}}
    if not category or not measures: return None
    result = {"Category": {"projections": proj(category)}, "Y": {"projections": proj(measures)}}
    if legends: result["Series"] = {"projections": proj(legends)}
    return result




def load_page_map(pages_dir: Path):
    mapping = {}
    for page_dir in pages_dir.iterdir():
        path = page_dir / "page.json"
        if path.exists():
            try:
                obj = read_json(path)
                mapping[obj.get("displayName", "").casefold()] = (page_dir, obj)
            except Exception:
                continue
    return mapping


def create_or_update_page_structure(project_root: Path, design: dict):
    report_dir = next(project_root.glob("*.Report"))
    definition = report_dir / "definition"
    pages_dir = definition / "pages"
    pages_dir.mkdir(parents=True, exist_ok=True)

    old_map = load_page_map(pages_dir)
    page_ids = []
    new_pages = []

    for index, page in enumerate(design.get("pages", [])):
        page_name = page.get("page_name") or page.get("page_id") or f"Page {index+1}"
        old = old_map.get(page_name.casefold())
        page_id = old[0].name if old else hashlib.sha1(
            str(page.get("page_id", page_name)).encode("utf-8")
        ).hexdigest()[:20]
        page_ids.append(page_id)

        canvas = page.get("canvas") or {}
        width, height = 1920, 1080
        page["canvas"] = {**canvas, "width": width, "height": height,
                          "aspect_ratio": 16 / 9}
        page_dir = pages_dir / page_id
        page_dir.mkdir(parents=True, exist_ok=True)
        page_payload = {
            "$schema": PAGE_SCHEMA_FALLBACK,
            "name": page_id,
            "displayName": page_name,
            "displayOption": "FitToPage",
            "height": height,
            "width": width
        }
        # Keep additional settings from the safe page if one already exists.
        if old:
            page_payload.update({k: v for k, v in old[1].items()
                                 if k not in {"name", "displayName", "height", "width"}})

        # --------------------------------------------------
        # APPLY PAGE BACKGROUND FROM DESIGN JSON
        # --------------------------------------------------

        design_system = _as_dict(design.get("design_system"))
        design_colors = _as_dict(design_system.get("colors"))
        source_theme = _theme_tokens_dict(design.get("theme_tokens"))
        source_theme.update(_as_dict(design.get("theme_tokens")))

        canvas_background = _first_valid_color(
            canvas.get("background"), source_theme.get("canvas"),
            source_theme.get("background")
        )

        if not canvas_background:
            canvas_background = (
                design_colors
                .get("page_background", design_colors.get("background", {}))
                .get("hex", "#F3F6FA")
                if isinstance(design_colors.get("page_background", design_colors.get("background", {})), dict)
                else design_colors.get("page_background", design_colors.get("background", "#F3F6FA"))
            )

        # Preserve other existing page-level objects.
        page_objects = page_payload.get("objects", {})

        page_objects["background"] = [{
            "properties": {
                "color": {
                    "solid": {
                        "color": literal(
                            "'" + canvas_background + "'"
                        )
                    }
                },
                "transparency": literal("0D")
            }
        }]

        page_payload["objects"] = page_objects
            
        write_json(page_dir / "page.json", page_payload)
        new_pages.append((page, page_id, page_dir))

    pages_meta = {
        "$schema": PAGES_SCHEMA_FALLBACK,
        "pageOrder": page_ids,
        "activePageName": page_ids[0] if page_ids else ""
    }
    write_json(pages_dir / "pages.json", pages_meta)
    return new_pages


def mapping_for_object(rows_by_key: dict, object_type: str, object_id: str,
                       placeholder: str):
    return rows_by_key.get((object_type, object_id, placeholder), [])


def make_rows_index(rows: list[dict], approved: dict):
    result = {}
    for row in rows:
        key = (row["Object Type"], row["Object ID"], row["Field Placeholder"])
        result[key] = approved.get(key, [])
    return result


def record_visual_layout(records: list[dict], page_name: str,
                          visual: dict, visual_kind: str,
                          canvas_width: int, canvas_height: int) -> None:
    position = visual.get("position", {}) or {}
    records.append({
        "Page": page_name,
        "Visual ID": visual.get("name", ""),
        "Visual Type": visual_kind,
        "X": int(position.get("x", 0)),
        "Y": int(position.get("y", 0)),
        "Width": int(position.get("width", 0)),
        "Height": int(position.get("height", 0)),
        "Canvas Width": int(canvas_width),
        "Canvas Height": int(canvas_height),
    })


def _visual_bounds(rec: dict) -> str:
    return (
        f'X={rec["X"]}, Y={rec["Y"]}, '
        f'W={rec["Width"]}, H={rec["Height"]}'
    )


def _layout_fix_hint(issue_code: str, rec_a: dict, rec_b: dict | None = None) -> str:
    if issue_code == "OUT_OF_CANVAS":
        return (
            "Power BI Desktop: select this visual and move/resize it inside "
            "the page canvas. Reduce X/Y or Width/Height as indicated."
        )
    if issue_code == "INVALID_DIMENSIONS":
        return (
            "Set Width and Height to positive values in the design JSON. "
            "Re-run the generator after correcting the visual position/dimensions."
        )
    if issue_code == "DUPLICATE_VISUAL_ID":
        return (
            "Give this visual a unique visual_id/component_id in the design JSON "
            "on this page, then regenerate."
        )
    if issue_code == "VISUAL_OVERLAP" and rec_b:
        return (
            "Inspect both visuals in Power BI Desktop. Move one visual, reduce "
            "its size, or adjust its x_pct/y_pct/width_pct/height_pct in the "
            "design JSON. Overlap can be intentional, so verify visually first."
        )
    return "Inspect the visual in Power BI Desktop and correct its position or size."


def validate_layout_records(records: list[dict]) -> list[dict]:
    """
    Return detailed layout issues. Duplicate visual IDs are page-scoped because
    PBIR visual names need to be unique within a page, not across all pages.
    """
    issues = []
    by_page = defaultdict(list)

    for rec in records:
        by_page[rec["Page"]].append(rec)

    for page_name, page_records in by_page.items():
        seen_ids = {}

        for rec in page_records:
            visual_id = rec["Visual ID"]
            if visual_id in seen_ids:
                issues.append({
                    "Page": page_name,
                    "Issue": "DUPLICATE_VISUAL_ID",
                    "Severity": "ERROR",
                    "Visual A ID": visual_id,
                    "Visual A Type": rec["Visual Type"],
                    "Visual A Bounds": _visual_bounds(rec),
                    "Visual B ID": "",
                    "Visual B Type": "",
                    "Visual B Bounds": "",
                    "Overlap Rectangle": "",
                    "Details": f"Visual ID also used by another visual on page {page_name}.",
                    "Suggested Manual Fix": _layout_fix_hint("DUPLICATE_VISUAL_ID", rec)
                })
            else:
                seen_ids[visual_id] = rec

            x, y, w, h = rec["X"], rec["Y"], rec["Width"], rec["Height"]
            cw, ch = rec["Canvas Width"], rec["Canvas Height"]

            if w <= 0 or h <= 0:
                issues.append({
                    "Page": page_name,
                    "Issue": "INVALID_DIMENSIONS",
                    "Severity": "ERROR",
                    "Visual A ID": visual_id,
                    "Visual A Type": rec["Visual Type"],
                    "Visual A Bounds": _visual_bounds(rec),
                    "Visual B ID": "",
                    "Visual B Type": "",
                    "Visual B Bounds": "",
                    "Overlap Rectangle": "",
                    "Details": f"Non-positive dimensions detected: Width={w}, Height={h}.",
                    "Suggested Manual Fix": _layout_fix_hint("INVALID_DIMENSIONS", rec)
                })

            if x < 0 or y < 0 or x + w > cw or y + h > ch:
                overflow = (
                    f"Right overflow={max(0, x+w-cw)}px; "
                    f"Bottom overflow={max(0, y+h-ch)}px; "
                    f"Canvas={cw}x{ch}."
                )
                issues.append({
                    "Page": page_name,
                    "Issue": "OUT_OF_CANVAS",
                    "Severity": "WARNING",
                    "Visual A ID": visual_id,
                    "Visual A Type": rec["Visual Type"],
                    "Visual A Bounds": _visual_bounds(rec),
                    "Visual B ID": "",
                    "Visual B Type": "",
                    "Visual B Bounds": "",
                    "Overlap Rectangle": "",
                    "Details": overflow,
                    "Suggested Manual Fix": _layout_fix_hint("OUT_OF_CANVAS", rec)
                })

        # Detect overlaps only among visuals on the same page.
        for i, a in enumerate(page_records):
            for b in page_records[i + 1:]:
                left = max(a["X"], b["X"])
                top = max(a["Y"], b["Y"])
                right = min(a["X"] + a["Width"], b["X"] + b["Width"])
                bottom = min(a["Y"] + a["Height"], b["Y"] + b["Height"])
                overlap_w = max(0, right - left)
                overlap_h = max(0, bottom - top)
                area = overlap_w * overlap_h
                smaller = max(
                    1,
                    min(a["Width"] * a["Height"], b["Width"] * b["Height"])
                )

                # Ignore tiny edge-touching and negligible intersections.
                if not area or area / smaller < 0.01:
                    continue

                issues.append({
                    "Page": page_name,
                    "Issue": "VISUAL_OVERLAP",
                    "Severity": "WARNING",
                    "Visual A ID": a["Visual ID"],
                    "Visual A Type": a["Visual Type"],
                    "Visual A Bounds": _visual_bounds(a),
                    "Visual B ID": b["Visual ID"],
                    "Visual B Type": b["Visual Type"],
                    "Visual B Bounds": _visual_bounds(b),
                    "Overlap Rectangle": (
                        f"X={left}, Y={top}, W={overlap_w}, H={overlap_h}"
                    ),
                    "Details": (
                        f"Intersection={overlap_w}x{overlap_h}px; "
                        f"overlap area={area}px²; "
                        f"{area/smaller:.1%} of smaller visual."
                    ),
                    "Suggested Manual Fix": _layout_fix_hint("VISUAL_OVERLAP", a, b)
                })

    return issues


def write_layout_issue_files(output_dir: Path, issues: list[dict]) -> tuple[Path, Path]:
    """Write a standalone XLSX and CSV that explain every layout warning."""
    headers = [
        "Page", "Issue", "Severity",
        "Visual A ID", "Visual A Type", "Visual A Bounds",
        "Visual B ID", "Visual B Type", "Visual B Bounds",
        "Overlap Rectangle", "Details", "Suggested Manual Fix"
    ]

    xlsx_path = output_dir / "Dashboard_Layout_Issue_Report.xlsx"
    csv_path = output_dir / "Dashboard_Layout_Issues.csv"

    wb = Workbook()
    ws = wb.active
    ws.title = "Layout Issues"
    ws.append(headers)

    if issues:
        for issue in issues:
            ws.append([issue.get(h, "") for h in headers])
    else:
        ws.append([
            "", "NO_LAYOUT_ISSUES_DETECTED", "INFO", "", "", "", "", "", "",
            "", "No duplicate IDs, out-of-canvas visuals, invalid dimensions, "
                "or significant overlaps were detected.",
            "No manual layout correction is required based on this checker."
        ])

    instructions = wb.create_sheet("How to Fix")
    for row in [
        ["Layout issue guide"],
        ["1. Open the generated .pbip file in Power BI Desktop."],
        ["2. In Layout Issues, filter Severity to ERROR or WARNING."],
        ["3. Use Page and Visual A/B IDs to identify the affected visual(s)."],
        ["4. Bounds are pixel coordinates: X=left, Y=top, W=width, H=height."],
        ["5. For overlap, inspect both visuals. Some overlaps may be intentional."],
        ["6. Visual positions and dimensions are read from target_geometry in the design JSON; normalized geometry is used when pixel geometry is absent."],
        ["7. To change placement, edit target_geometry in the design JSON and regenerate."],
        ["8. Re-run the generator into a NEW output folder and review this report again."],
        ["9. Do not edit the Semantic Model/TMDL to fix layout issues."],
        ["Note: This version applies JSON-provided geometry, visual types, component styles, typography, and chart palette where supported by PBIR."]
    ]:
        instructions.append(row)

    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions if sheet.max_row > 1 else "A1"
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        sheet.row_dimensions[1].height = 30
        for col in sheet.columns:
            letter = get_column_letter(col[0].column)
            max_len = max((len(str(c.value or "")) for c in col[:200]), default=12)
            sheet.column_dimensions[letter].width = min(max(max_len + 2, 14), 60)

    wb.save(xlsx_path)

    with csv_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=headers)
        writer.writeheader()
        if issues:
            writer.writerows(issues)
        else:
            writer.writerow({
                "Issue": "NO_LAYOUT_ISSUES_DETECTED",
                "Severity": "INFO",
                "Details": "No layout issues detected."
            })

    return xlsx_path, csv_path


def _layout_grid(items, x, y, area_w, area_h, gap=16, min_w=260, min_h=170,
                  preferred_cols=None):
    """Deterministic responsive grid. Returns non-overlapping pixel rectangles."""
    count = len(items)
    if not count:
        return []
    max_cols = max(1, int((area_w + gap) // (min_w + gap)))
    cols = min(count, preferred_cols or max_cols, max_cols)
    # If the available height is tight, prefer fewer columns only when it improves
    # readable card size; otherwise keep the grid compact.
    rows = (count + cols - 1) // cols
    cell_w = (area_w - gap * (cols - 1)) / cols
    cell_h = (area_h - gap * (rows - 1)) / rows
    if cell_h < min_h and cols > 1:
        for candidate in range(cols - 1, 0, -1):
            candidate_rows = (count + candidate - 1) // candidate
            candidate_h = (area_h - gap * (candidate_rows - 1)) / candidate_rows
            if candidate_h > cell_h:
                cols, rows, cell_h = candidate, candidate_rows, candidate_h
                cell_w = (area_w - gap * (cols - 1)) / cols
                break
    result = []
    for i, _ in enumerate(items):
        row, col = divmod(i, cols)
        result.append({
            "x": int(round(x + col * (cell_w + gap))),
            "y": int(round(y + row * (cell_h + gap))),
            "width": int(round(cell_w)),
            "height": int(round(cell_h))
        })
    return result


def _auto_page_layout(page, width, height, sidebar_width):
    """Allocate header, slicers, KPIs and charts into a 16:9-safe content grid."""
    margin = max(18, int(width * 0.012))
    content_x = sidebar_width + margin
    content_w = width - content_x - margin
    top = max(112, int(height * 0.105))
    gap = max(12, int(width * 0.008))

    components = page.get("components", []) or []
    kpis = [c for c in components if str(c.get("component_type", c.get("type", ""))).casefold()
            in {"kpi_card", "kpi", "card"}]
    slicer_groups = [c for c in components if str(c.get("component_type", c.get("type", ""))).casefold()
                     in {"slicer_group", "slicer-group", "filters"}]
    slicers = []
    for group in slicer_groups:
        for label in (group.get("labels", []) or []):
            slicers.append((f'{group.get("component_id", "slicer")}__{safe_id(str(label))}', str(label)))
    for item in page.get("filters", []) or []:
        slicers.append((str(item.get("component_id", "slicer")), str(item.get("label", "Filter"))))

    # Keep header title/subtitle area separate from slicers. Slicers wrap as needed.
    slicer_rows = 0
    slicer_layout = []
    if slicers:
        slicer_cols = min(5, len(slicers))
        slicer_rows = (len(slicers) + slicer_cols - 1) // slicer_cols
        slicer_h = 62 if slicer_rows == 1 else 54
        slicer_layout = _layout_grid(slicers, content_x, top, content_w,
                                     slicer_rows * slicer_h + (slicer_rows - 1) * 8,
                                     gap=8, min_w=150, min_h=48,
                                     preferred_cols=slicer_cols)
        top += slicer_rows * slicer_h + (slicer_rows - 1) * 8 + gap

    # KPI cards are laid out after slicers, irrespective of stale source geometry.
    kpi_layout = []
    if kpis:
        kpi_cols = min(6, len(kpis))
        kpi_rows = (len(kpis) + kpi_cols - 1) // kpi_cols
        available_for_kpi = max(110, min(190, int(height * 0.16)))
        kpi_layout = _layout_grid(kpis, content_x, top, content_w,
                                  available_for_kpi, gap=10, min_w=150,
                                  min_h=78, preferred_cols=kpi_cols)
        top += available_for_kpi + gap

    charts = page.get("visuals", []) or []
    bottom_margin = max(18, int(height * 0.02))
    chart_y = top
    chart_h = max(150, height - chart_y - bottom_margin)
    chart_layout = _layout_grid(charts, content_x, chart_y, content_w, chart_h,
                                gap=gap, min_w=300, min_h=170)
    return {
        "content_x": content_x, "content_w": content_w, "top": top,
        "slicers": slicer_layout, "kpis": kpi_layout, "charts": chart_layout,
        "slicer_items": slicers
    }



def _mapping_reference_text(refs: list[dict]) -> str:
    """Render validated model references in a compact, workbook-friendly form."""
    rendered = []
    for ref in refs or []:
        if ref.get("kind") == "measure":
            rendered.append(f'[{ref.get("name", "")}]')
        elif ref.get("kind") == "column":
            rendered.append(f'{ref.get("table", "")}[{ref.get("name", "")}]')
    return "; ".join(rendered)


def _object_mapping_details(object_type: str, object_id: str,
                            placeholders: list[tuple[str, str]],
                            mapping_index: dict) -> str:
    """
    Explain which model fields an object expects and which approved references
    are currently attached. placeholders entries are (role, placeholder).
    """
    if not placeholders:
        return "No field mapping required"
    parts = []
    for role, placeholder in placeholders:
        placeholder = str(placeholder or "").strip()
        if not placeholder:
            continue
        refs = mapping_for_object(
            mapping_index, object_type, str(object_id), placeholder
        )
        reference_text = _mapping_reference_text(refs)
        role_label = {
            "measure": "Measure",
            "value": "Measure",
            "y": "Measure",
            "values": "Measure",
            "category": "Column",
            "axis": "Column",
            "legend": "Legend column",
            "series": "Legend column",
            "slicer": "Slicer column",
            "navigation": "Navigation",
        }.get(str(role).casefold(), str(role).replace("_", " ").title())
        if reference_text:
            parts.append(f"{role_label}: {placeholder} → {reference_text}")
        else:
            parts.append(f"{role_label}: {placeholder} (mapping pending)")
    return " | ".join(parts) if parts else "No field mapping required"


def _navigation_detail(nav_items) -> str:
    """Summarize navigation targets without assuming a specific JSON shape."""
    labels = []
    for item in nav_items or []:
        if isinstance(item, str):
            label = item
        elif isinstance(item, dict):
            label = (
                item.get("label") or item.get("title") or item.get("page_name")
                or item.get("target") or item.get("destination")
                or item.get("name") or item.get("page_id")
            )
        else:
            label = None
        if label and str(label).strip():
            labels.append(str(label).strip())
    return "Navigation targets: " + ", ".join(labels) if labels else "Page navigation (targets defined in design JSON)"



def _json_geometry(item: dict, canvas_width: int, canvas_height: int,
                   fallback: tuple[int, int, int, int] | None = None) -> tuple[int, int, int, int]:
    """Resolve Full-HD pixel geometry. target_geometry is already scaled by the normalizer."""
    geom = item.get("target_geometry") or item.get("geometry") or item.get("source_geometry") or {}
    if not isinstance(geom, dict):
        geom = {}

    # Native Step-5 JSON fallback for callers that bypass normalization.
    if not geom:
        eg = item.get("estimated_geometry") or {}
        bounds = eg.get("bounds") if isinstance(eg, dict) else None
        ref = eg.get("reference_canvas", {}) if isinstance(eg, dict) else {}
        if isinstance(bounds, dict):
            ref_w = float(ref.get("width") or 1600)
            ref_h = float(ref.get("height") or 900)
            geom = {
                "x": float(bounds["x"]) * canvas_width / ref_w,
                "y": float(bounds["y"]) * canvas_height / ref_h,
                "width": float(bounds["width"]) * canvas_width / ref_w,
                "height": float(bounds["height"]) * canvas_height / ref_h,
            }

    if all(k in geom and geom.get(k) is not None for k in ("x", "y", "width", "height")):
        x, y, w, h = (float(geom[k]) for k in ("x", "y", "width", "height"))
    else:
        normalized = geom.get("normalized", {}) if isinstance(geom, dict) else {}
        if all(k in normalized for k in ("x", "y", "width", "height")):
            x = float(normalized["x"]) * canvas_width / 100
            y = float(normalized["y"]) * canvas_height / 100
            w = float(normalized["width"]) * canvas_width / 100
            h = float(normalized["height"]) * canvas_height / 100
        elif fallback:
            return tuple(int(v) for v in fallback)
        else:
            return (0, 0, max(80, int(canvas_width * .4)), max(40, int(canvas_height * .15)))

    x = max(0, min(int(round(x)), max(0, canvas_width - 1)))
    y = max(0, min(int(round(y)), max(0, canvas_height - 1)))
    w = max(20, min(int(round(w)), max(20, canvas_width - x)))
    h = max(12, min(int(round(h)), max(12, canvas_height - y)))
    return x, y, w, h


def _component_font_size(component: dict, style: dict) -> int:
    """Resolve component typography from explicit component settings or theme roles."""
    explicit = component.get("font_size_px")
    typography = _as_dict(component.get("typography"))
    if explicit is None:
        explicit = typography.get("size_px")
    if explicit is not None:
        try:
            return max(6, int(float(explicit)))
        except (TypeError, ValueError):
            pass

    ctype = str(component.get("component_type", component.get("type", ""))).casefold()
    name = str(component.get("name", "")).casefold()
    tokens = style.get("typography", {})
    if ctype in {"header", "page_title"} or "dashboard title" in name or "page title" in name:
        return int(tokens.get("page_title", {}).get("size_px", 30))
    if ctype in {"navigation_item", "navigation", "page_navigation"}:
        return int(tokens.get("navigation", tokens.get("body", {})).get("size_px", 14))
    if ctype in {"footer"}:
        return int(tokens.get("footer", tokens.get("body", {})).get("size_px", 10))
    if ctype == "badge":
        return int(tokens.get("kpi_label", {}).get("size_px", 10))
    return int(tokens.get("body", {}).get("size_px", 12))


def _visual_style_for_config(style: dict, config: dict | None = None,
                             component: dict | None = None) -> dict:
    result = {
        **style,
        "colors": dict(style.get("colors", {})),
        "typography": dict(style.get("typography", {})),
        "borders": dict(style.get("borders", {}))
    }
    config = config or {}
    component = component or {}
    bg = component.get("background") or config.get("background")
    border = component.get("border") or config.get("border")
    if isinstance(bg, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", bg):
        result["colors"]["navy_surface"] = bg
    if isinstance(border, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", border):
        result["borders"]["card_color"] = border
    elif isinstance(border, dict) and border.get("color"):
        result["borders"]["card_color"] = border["color"]
    if isinstance(component.get("typography"), dict):
        ctyp = component["typography"]
        if ctyp.get("color"):
            for target in ("body", "kpi_value", "visual_title"):
                result["typography"][target] = {
                    **result["typography"].get(target, {}),
                    "color": ctyp["color"]
                }
        for source_key, target_key in (("kpi_value_size_px", "kpi_value"),
                                       ("kpi_label_size_px", "kpi_label")):
            if ctyp.get(source_key) is not None:
                try:
                    size = max(6, int(float(ctyp[source_key])))
                    result["typography"][target_key] = {
                        **result["typography"].get(target_key, {}), "size_px": size
                    }
                except (TypeError, ValueError):
                    pass
    component_type = str(component.get("component_type", component.get("type", ""))).casefold()
    if component_type == "slicer":
        slicer_title = result["typography"].get("slicer_label", {})
        if slicer_title:
            result["typography"]["visual_title"] = dict(slicer_title)
        slicer_value_size = _as_dict(component.get("typography")).get("slicer_value_size_px")
        if slicer_value_size is not None:
            result["typography"]["slicer_value"] = {
                **result["typography"].get("slicer_value", {}),
                "size_px": int(float(slicer_value_size))
            }
    typography_overrides = _as_dict(config.get("typography"))
    if typography_overrides:
        for source_key, target_key in (("visual_title", "visual_title"),
                                       ("chart_axis", "chart_axis"),
                                       ("data_label", "data_label"),
                                       ("table_header", "table_header"),
                                       ("table_body", "table_body"),
                                       ("legend", "legend")):
            token = _as_dict(typography_overrides.get(source_key))
            if token:
                current = dict(result["typography"].get(target_key, {}))
                if token.get("size_px") is not None:
                    try:
                        current["size_px"] = max(6, int(float(token["size_px"])))
                    except (TypeError, ValueError):
                        pass
                if token.get("color"):
                    current["color"] = token["color"]
                if token.get("weight") is not None:
                    current["weight"] = token["weight"]
                result["typography"][target_key] = current
    foreground = component.get("foreground")
    if isinstance(foreground, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", foreground):
        result["typography"]["kpi_value"] = {
            **result["typography"].get("kpi_value", {}), "color": foreground
        }
        result["typography"]["kpi_label"] = {
            **result["typography"].get("kpi_label", {}), "color": foreground
        }
    return result


def build_dashboard(project_root: Path, design: dict, inventory: dict,
                    required_rows: list[dict], approved: dict,
                    visual_schema: str):
    """Build PBIR pages from JSON component geometry, styles, and visual definitions."""
    report_dir = next(project_root.glob("*.Report"))
    style = extract_design_style(design)
    layout_records = []
    page_records = create_or_update_page_structure(project_root, design)
    mapping_index = make_rows_index(required_rows, approved)

    summary = []
    total_created = total_bound = total_unbound = 0

    def emit(visual, visuals_dir, page_name, kind, width, height,
             object_id, title, status, mapping_details="No field mapping required"):
        nonlocal total_created, total_bound, total_unbound
        write_json(visuals_dir / visual["name"] / "visual.json", visual)
        record_visual_layout(layout_records, page_name, visual, kind, width, height)
        total_created += 1
        if status == "BOUND":
            total_bound += 1
        else:
            total_unbound += 1
        summary.append([page_name, object_id, title, kind, status, mapping_details])

    for page, page_id, page_dir in page_records:
        visuals_dir = page_dir / "visuals"
        if visuals_dir.exists():
            shutil.rmtree(visuals_dir)
        visuals_dir.mkdir(parents=True, exist_ok=True)

        page_name = page.get("page_name") or page.get("page_id") or page_id
        canvas = page.get("canvas") or {}
        width, height = 1920, 1080
        if width <= 0 or height <= 0:
            raise ValueError(f"Invalid canvas dimensions on {page_name}: {width}x{height}")

        components = page.get("components", []) or []
        z_counter = 0

        # Render every supported non-data component using its JSON target geometry.
        for component in sorted(
            components,
            key=lambda c: (int(c.get("z_order", 9999) or 9999),
                           str(c.get("component_id", "")))
        ):
            ctype = str(component.get("component_type", component.get("type", "text"))).casefold()
            cid = str(component.get("component_id") or f"{page_id}_component_{z_counter+1}")
            label = str(component.get("name") or component.get("label") or cid)
            text_value = str(component.get("text") or component.get("visible_text") or label).strip()
            if ctype in {"background", "page_background", "canvas"}:
                continue
            if ctype == "chart_panel":
                continue
            if ctype in {"visual_container", "chart", "kpi", "kpi_card", "card"}:
                # KPI cards are handled below with their explicit measure binding.
                if ctype in {"kpi", "kpi_card", "card"}:
                    pass
                else:
                    continue
            if ctype in {"kpi", "kpi_card", "card"}:
                measure_id = str(component.get("measure_id") or "").strip()
                placeholder = str(component.get("mapping_placeholder") or
                                   (f"MEASURE_ID:{measure_id}" if measure_id else label))
                refs = mapping_for_object(mapping_index, "KPI", cid, placeholder)
                query = None
                gate = str(component.get("status_gate") or "").casefold()
                if (len(refs) == 1 and refs[0]["kind"] == "measure"
                        and gate not in {"placeholder", "model_gate", "blocked", "unverified"}):
                    query = {"Data": {"projections": [ref_to_projection(refs[0])]}}
                x, y, w, h = _json_geometry(component, width, height)
                comp_style = _visual_style_for_config(style, component=component)
                visual = make_visual_json(
                    cid, label, x, y, w, h, int(component.get("z_order", z_counter)),
                    "cardVisual", query, comp_style, visual_schema,
                    placeholder=(query is None), palette_index=z_counter
                )
                details = _object_mapping_details(
                    "KPI", cid, [("measure", placeholder)], mapping_index
                )
                gate_note = str(component.get("model_gate_note") or "")
                if gate == "conditional" and gate_note:
                    details += f" | CONDITIONAL GATE: {gate_note}"
                elif gate in {"placeholder", "model_gate", "blocked", "unverified"}:
                    details += f" | MODEL GATE: {gate_note or gate}"
                emit(visual, visuals_dir, page_name, "KPI", width, height,
                     cid, label, "BOUND" if query else "UNBOUND_MAPPING_PENDING", details)
                z_counter += 1
                continue

            if ctype in {"slicer", "filter_chip"}:
                placeholder = str(component.get("mapping_placeholder") or label)
                refs = mapping_for_object(mapping_index, "SLICER", cid, placeholder)
                query = ({"Values": {"projections": [ref_to_projection(refs[0])]}}
                         if len(refs) == 1 and refs[0]["kind"] == "column" else None)
                x, y, w, h = _json_geometry(component, width, height)
                slicer_style = _visual_style_for_config(style, component=component)
                slicer = make_visual_json(
                    cid, label, x, y, w, h, int(component.get("z_order", z_counter)),
                    "slicer", query, slicer_style, visual_schema, placeholder=(query is None)
                )
                details = _object_mapping_details("SLICER", cid, [("slicer", placeholder)], mapping_index)
                emit(slicer, visuals_dir, page_name, "SLICER", width, height,
                     cid, label, "BOUND" if query else "UNBOUND_MAPPING_PENDING", details)
                z_counter += 1
                continue

            if ctype == "visual_panel_placeholder":
                x, y, w, h = _json_geometry(component, width, height)
                title_text = str(component.get("visual_title") or label)
                measure_req = str((component.get("field_requirements") or [{}])[0].get("field_placeholder", ""))
                gate = str(component.get("status_or_gate") or "Chart configuration and data binding pending.")
                mapped_meta = component.get("workbook_mapped", {}) or {}
                dimension_reqs = [get_field_placeholder(r) for r in (component.get("field_requirements") or [])[1:]]
                source_bqs = mapped_meta.get("source_bq_ids") or []
                filter_behavior = mapped_meta.get("filter_behavior") or "Not specified in source JSON"
                drill_path = mapped_meta.get("drill_path") or "Not specified in source JSON"
                mapping_note = mapped_meta.get("mapping_note") or mapped_meta.get("reason") or ""
                placeholder_text = (
                    f"{title_text}\n\nVISUAL PLACEHOLDER  |  BIND APPROVED FIELDS\n"
                    f"Measure / KPI: {measure_req or 'Not specified'}\n"
                    f"Dimensions: {', '.join(dimension_reqs) if dimension_reqs else 'Not specified'}\n"
                    f"Grain: {component.get('grain') or 'Not specified'}\n"
                    f"Filter behavior: {filter_behavior}\n"
                    f"Drill path: {drill_path}\n"
                    f"Source BQ IDs: {', '.join(map(str, source_bqs)) if source_bqs else 'Not specified'}\n"
                    f"Chart type: Not identified in source JSON\n"
                    f"Gate: {gate}\n{mapping_note}"
                )
                panel_visual = make_textbox_visual(
                    cid, placeholder_text, x, y, w, h,
                    int(component.get("z_order", z_counter)),
                    max(10, int(style["typography"]["body"]["size_px"])),
                    style["colors"].get("text_secondary", "#718096"),
                    style["font_family"], False, visual_schema
                )
                panel_style = component.get("style", {}) or {}
                panel_visual["visual"]["visualContainerObjects"] = {
                    "background": [{
                        "properties": {
                            "show": literal("true"),
                            "color": solid_color(panel_style.get("background") or
                                                style["colors"].get("navy_surface", "#FFFFFF")),
                            "transparency": literal("0D")
                        }
                    }],
                    "border": [{
                        "properties": {
                            "show": literal("true"),
                            "color": solid_color(panel_style.get("border_color") or
                                                 style["borders"].get("card_color", "#DCE4EC")),
                            "radius": literal(f'{panel_style.get("corner_radius_px", 16)}D')
                        }
                    }]
                }
                refs_for_panel = []
                for req in component.get("field_requirements", []) or []:
                    refs_for_panel.append((_infer_requirement_role(req, inventory),
                                           get_field_placeholder(req)))
                details = _object_mapping_details(
                    "VISUAL", str(component.get("visual_id") or cid), refs_for_panel, mapping_index
                )
                emit(panel_visual, visuals_dir, page_name, "VISUAL_PLACEHOLDER",
                     width, height, cid, title_text, "UNBOUND_MAPPING_PENDING", details)
                z_counter += 1
                continue

            if ctype in {"navigation", "page_navigation"}:
                x, y, w, h = _json_geometry(component, width, height)
                nav_visual = make_page_navigator_visual(
                    cid, x, y, w, h, int(component.get("z_order", z_counter)),
                    component.get("background") or style["colors"].get("navy_surface", "#121E30"),
                    visual_schema
                )
                emit(nav_visual, visuals_dir, page_name, "PAGE_NAVIGATION",
                     width, height, cid, text_value, "BOUND", text_value)
                z_counter += 1
                continue

            # A navigation rail is a real full-height dark panel, not a generic text label.
            if ctype == "navigation_rail":
                x, y, w, h = _json_geometry(component, width, height)
                rail_visual = make_textbox_visual(
                    cid, text_value, x, y, w, h, int(component.get("z_order", z_counter)),
                    max(10, _component_font_size(component, style)),
                    "#FFFFFF", style["font_family"], True, visual_schema
                )
                rail_visual["visual"]["visualContainerObjects"] = {
                    "background": [{"properties": {"show": literal("true"), "color": solid_color("#14263D"), "transparency": literal("0D")}}],
                    "border": [{"properties": {"show": literal("false")}}]
                }
                emit(rail_visual, visuals_dir, page_name, "NAVIGATION_RAIL", width, height,
                     cid, text_value, "BOUND", "Dark navigation rail background")
                nav_items = _as_dict(component.get("workbook_mapped")).get("navigation_items", [])
                if isinstance(nav_items, list) and nav_items:
                    top = y + 150
                    item_h = 58
                    for nav_idx, nav in enumerate(nav_items):
                        if not isinstance(nav, dict):
                            continue
                        nav_label = str(nav.get("label") or nav.get("target_page_id") or f"Page {nav_idx+1}")
                        active = str(nav.get("state", "")).casefold() == "active"
                        nav_y = top + nav_idx * (item_h + 12)
                        nav_id = f"{cid}_ITEM_{nav_idx+1}"
                        nav_text = make_textbox_visual(
                            nav_id, nav_label, x + 12, nav_y, max(100, w - 24), item_h,
                            int(component.get("z_order", z_counter)) + nav_idx + 1,
                            int(style["typography"].get("navigation", style["typography"].get("body", {})).get("size_px", 14)),
                            "#FFFFFF" if active else "#E3EAF2", style["font_family"], active, visual_schema
                        )
                        nav_text["visual"]["visualContainerObjects"] = {
                            "background": [{"properties": {"show": literal("true"),
                                "color": solid_color("#147D92" if active else "#14263D"),
                                "transparency": literal("0D")}}],
                            "border": [{"properties": {"show": literal("false")}}]
                        }
                        emit(nav_text, visuals_dir, page_name, "NAVIGATION_ITEM", width, height,
                             nav_id, nav_label, "BOUND", f"Target page: {nav.get('target_page_id', 'not specified')}; selected state: {nav.get('state', 'not specified')}")
                z_counter += 1
                continue

            if ctype == "filter_container":
                # Container is represented as a title/section element; individual slicers are rendered separately.
                if text_value:
                    x, y, w, h = _json_geometry(component, width, height)
                    visual = make_textbox_visual(cid, text_value, x, y, w, h,
                        int(component.get("z_order", z_counter)),
                        int(style["typography"].get("kpi_label", {}).get("size_px", 10)),
                        style["colors"].get("accent_teal", "#147D92"), style["font_family"], True, visual_schema)
                    emit(visual, visuals_dir, page_name, "FILTER_CONTAINER", width, height, cid, text_value, "BOUND", "Filter section label; slicers rendered separately")
                    z_counter += 1
                continue

            # Individual navigation labels are text elements in the extracted schema.
            if ctype == "navigation_item":
                if not text_value:
                    continue
                x, y, w, h = _json_geometry(component, width, height)
                comp_typography = component.get("typography", {}) or {}
                font_size = _component_font_size(component, style)
                color = (component.get("foreground") or comp_typography.get("color")
                         or style["colors"].get("text_secondary"))
                text_visual = make_textbox_visual(
                    cid, text_value, x, y, w, h,
                    int(component.get("z_order", z_counter)), font_size,
                    color, comp_typography.get("family") or style["font_family"],
                    bool(comp_typography.get("weight", 400) >= 600), visual_schema
                )
                nav_style = component.get("style", {}) or {}
                nav_bg = nav_style.get("background")
                nav_border = nav_style.get("border_color")
                if nav_bg or nav_border:
                    text_visual["visual"]["visualContainerObjects"] = {
                        "background": [{
                            "properties": {
                                "show": literal("true"),
                                "color": solid_color(nav_bg or "#FFFFFF"),
                                "transparency": literal("0D")
                            }
                        }],
                        "border": [{
                            "properties": {
                                "show": literal("true"),
                                "color": solid_color(nav_border or "#DCE4EC"),
                                "radius": literal(f'{nav_style.get("corner_radius_px", 9)}D')
                            }
                        }]
                    }
                emit(text_visual, visuals_dir, page_name, "NAVIGATION_ITEM",
                     width, height, cid, text_value, "BOUND", "Navigation label; action not inferred")
                z_counter += 1
                continue

            if ctype in {"slicer_group", "slicer-group", "filters"}:
                labels = component.get("labels", []) or []
                x, y, w, h = _json_geometry(component, width, height)
                if labels:
                    cell_w = max(80, int(w / len(labels)))
                    for idx, slicer_label in enumerate(labels):
                        slicer_id = f"{cid}__{safe_id(str(slicer_label))}"
                        sx = x + idx * cell_w
                        refs = mapping_for_object(mapping_index, "SLICER", slicer_id, str(slicer_label))
                        query = {"Values": {"projections": [ref_to_projection(refs[0])]}} if len(refs) == 1 and refs[0]["kind"] == "column" else None
                        slicer = make_visual_json(
                            slicer_id, str(slicer_label), sx, y, cell_w, h,
                            z_counter, "slicer", query, style, visual_schema,
                            placeholder=(query is None), palette_index=idx
                        )
                        details = _object_mapping_details(
                            "SLICER", slicer_id, [("slicer", str(slicer_label))], mapping_index
                        )
                        emit(slicer, visuals_dir, page_name, "SLICER", width, height,
                             slicer_id, str(slicer_label),
                             "BOUND" if query else "UNBOUND_MAPPING_PENDING", details)
                        z_counter += 1
                continue

            if ctype in {"header", "page_title", "text", "text_element",
                         "text_panel", "footer", "badge", "annotation",
                         "warning_panel", "logo", "image_or_svg_logo_approximation"}:
                if not text_value:
                    continue
                x, y, w, h = _json_geometry(component, width, height)
                font_size = _component_font_size(component, style)
                comp_typography = component.get("typography", {}) or {}
                color = (component.get("foreground") or
                         (component.get("style") or {}).get("foreground") or
                         comp_typography.get("color"))
                if not color:
                    if ctype == "badge":
                        color = style["colors"].get("warning", "#F5B942")
                    elif ctype == "header":
                        color = style["colors"].get("text_primary", "#E8EEF7")
                    else:
                        color = style["colors"].get("text_secondary", "#8C9AAF")
                font_family = str(comp_typography.get("family") or style["font_family"]).replace(" (estimated)", "")
                text_visual = make_textbox_visual(
                    cid, text_value, x, y, w, h,
                    int(component.get("z_order", z_counter)),
                    font_size, color, font_family,
                    bool(int(comp_typography.get("weight", 400)) >= 600
                         or "dashboard title" in label.casefold()
                         or ctype == "header"),
                    visual_schema
                )
                emit(text_visual, visuals_dir, page_name, ctype.upper(),
                     width, height, cid, text_value, "BOUND", "JSON component")
                z_counter += 1
                continue

        # Explicit page filters remain supported for JSON variants that define them.
        for item in page.get("filters", []) or []:
            slicer_id = str(item.get("component_id") or f"{page_id}_filter")
            label = str(item.get("label") or slicer_id)
            x, y, w, h = _json_geometry(item, width, height, (60, 210, 220, 54))
            refs = mapping_for_object(mapping_index, "SLICER", slicer_id, label)
            query = {"Values": {"projections": [ref_to_projection(refs[0])]}} if len(refs) == 1 and refs[0]["kind"] == "column" else None
            visual = make_visual_json(
                slicer_id, label, x, y, w, h, z_counter, "slicer", query,
                style, visual_schema, placeholder=(query is None)
            )
            details = _object_mapping_details("SLICER", slicer_id, [("slicer", label)], mapping_index)
            emit(visual, visuals_dir, page_name, "SLICER", width, height,
                 slicer_id, label, "BOUND" if query else "UNBOUND_MAPPING_PENDING", details)
            z_counter += 1

        # Charts use each visual's own target_geometry, visual type, configuration and measure IDs.
        for idx, visual_def in enumerate(page.get("visuals", []) or []):
            visual_id = str(visual_def.get("visual_id") or f"visual_{idx+1}")
            title = str(visual_def.get("title") or visual_id)
            refs_by_role = defaultdict(list)
            complete = True
            chart_placeholders = []

            gate = str(visual_def.get("status_or_gate") or "").casefold()
            gate_note = str(visual_def.get("model_gate_note") or "")
            for req in visual_def.get("field_requirements", []) or []:
                placeholder = get_field_placeholder(req)
                role = _infer_requirement_role(req, inventory)
                chart_placeholders.append((role, placeholder))
                refs = mapping_for_object(mapping_index, "VISUAL", visual_id, placeholder)
                if not refs:
                    complete = False
                    continue
                target_role = "measure" if role == "measure" else ("legend" if role == "legend" else "category")
                refs_by_role[target_role].extend(refs)

            for measure_id in visual_def.get("measure_ids", []) or []:
                placeholder = f"MEASURE_ID:{str(measure_id).strip()}"
                chart_placeholders.append(("measure", placeholder))
                refs = mapping_for_object(mapping_index, "VISUAL", visual_id, placeholder)
                if not refs:
                    complete = False
                    continue
                refs_by_role["measure"].extend(refs)

            if gate in {"placeholder", "model_gate", "blocked", "unverified"}:
                complete = False

            kind = visual_type(
                visual_def.get("powerbi_visual_type") or visual_def.get("visual_type") or visual_def.get("type")
            )
            # Text-box mockup panels are rendered from their corresponding page components.
            # Avoid creating a fake clustered-bar visual for a text_box entry.
            if kind == "textbox":
                continue
            if not kind:
                log.warning("Skipping visual %s because its chart type is not explicitly supported.", visual_id)
                continue
            query_state = page_query_state(refs_by_role, kind) if complete else None
            x, y, w, h = _json_geometry(
                visual_def, width, height,
                (60 + (idx % 2) * 900, 300 + (idx // 2) * 220, 850, 200)
            )
            config = visual_def.get("configuration", {}) or {}
            visual_style = _visual_style_for_config(style, config=config)
            visual = make_visual_json(
                visual_id, title, x, y, w, h,
                int(visual_def.get("z_order", z_counter) or z_counter), kind,
                query_state, visual_style, visual_schema,
                placeholder=(query_state is None), palette_index=idx
            )
            chart_details = _object_mapping_details(
                "VISUAL", visual_id, chart_placeholders, mapping_index
            )
            if gate == "conditional" and gate_note:
                chart_details += f" | CONDITIONAL GATE: {gate_note}"
            elif gate in {"placeholder", "model_gate", "blocked", "unverified"}:
                chart_details += f" | MODEL GATE: {gate_note or gate}"
            emit(visual, visuals_dir, page_name, "CHART", width, height,
                 visual_id, title,
                 "BOUND" if query_state else "UNBOUND_MAPPING_PENDING",
                 chart_details)
            z_counter += 1

    layout_issues = validate_layout_records(layout_records)
    return {
        "pages": len(page_records),
        "visual_containers_created": total_created,
        "bound_visuals": total_bound,
        "unbound_visuals": total_unbound,
        "summary": summary,
        "layout_records": layout_records,
        "layout_issues": layout_issues
    }



# ----------------------------- OUTPUT / VALIDATION -----------------------------

def write_generation_report(output_dir: Path, result: dict, model_unchanged: bool,
                            required_rows: list[dict], inventory: dict, design: dict):
    wb = Workbook()
    ws = wb.active
    ws.title = "Build Summary"
    ws.append(["Metric", "Value"])
    for row in [
        ["Pages", result["pages"]],
        ["Visual containers created", result["visual_containers_created"]],
        ["Bound visuals", result["bound_visuals"]],
        ["Unbound visuals", result["unbound_visuals"]],
        ["Measures discovered in PBIP model", len(inventory["measures"])],
        ["JSON pages in source", len(design.get("pages", []))],
        ["JSON components in source", sum(len(p.get("components", [])) for p in design.get("pages", []))],
        ["Semantic Model unchanged", "YES" if model_unchanged else "NO"],
    ]:
        ws.append(row)

    ws2 = wb.create_sheet("Visual Build Status")
    ws2.append([
        "Page", "Object ID", "Title", "Type", "Status",
        "Required Measures / Columns / Slicers / Navigation"
    ])
    for row in result["summary"]:
        # Backward-safe: older summary rows remain valid if this function is reused.
        ws2.append(row[:5] + [row[5] if len(row) > 5 else "No field mapping details"])

    ws4 = wb.create_sheet("Layout Validation")
    layout_headers = [
        "Page", "Issue", "Severity",
        "Visual A ID", "Visual A Type", "Visual A Bounds",
        "Visual B ID", "Visual B Type", "Visual B Bounds",
        "Overlap Rectangle", "Details", "Suggested Manual Fix"
    ]
    ws4.append(layout_headers)
    for issue in result.get("layout_issues", []):
        ws4.append([issue.get(h, "") for h in layout_headers])
    if not result.get("layout_issues"):
        ws4.append([
            "", "NO_LAYOUT_ISSUES_DETECTED", "INFO", "", "", "", "", "", "",
            "", "No duplicate IDs, out-of-canvas visuals, invalid dimensions, or significant overlaps detected.",
            "No manual layout correction is required based on this checker."
        ])

    ws3 = wb.create_sheet("JSON Design Audit")
    ws3.append(["Page", "Page ID", "Component ID", "Visual Type", "Title / Label",
                "Observed JSON", "Workbook Mapping JSON", "Geometry JSON", "Other Component JSON"])
    for page in design.get("pages", []):
        for component in page.get("components", []) or []:
            known = {"component_id", "visual_type", "title_or_label", "page", "observed",
                     "workbook_mapped", "estimated_geometry"}
            other = {k: v for k, v in component.items() if k not in known}
            ws3.append([
                page.get("page_name", ""), page.get("page_id", ""),
                component.get("component_id", ""), component.get("visual_type", ""),
                component.get("title_or_label", ""),
                json.dumps(component.get("observed", {}), ensure_ascii=False),
                json.dumps(component.get("workbook_mapped", {}), ensure_ascii=False),
                json.dumps(component.get("estimated_geometry", {}), ensure_ascii=False),
                json.dumps(other, ensure_ascii=False)
            ])
    ws5 = wb.create_sheet("JSON Page Metadata")
    ws5.append(["Page", "Page ID", "Decision Question", "Purpose", "Observed Page JSON",
                "Workbook Mapping JSON", "Estimated Geometry JSON"])
    for page in design.get("pages", []):
        ws5.append([
            page.get("page_name", ""), page.get("page_id", ""),
            page.get("decision_question", ""), page.get("purpose", ""),
            json.dumps(page.get("observed_page", {}), ensure_ascii=False),
            json.dumps(page.get("workbook_mapped_page", {}), ensure_ascii=False),
            json.dumps(page.get("estimated_geometry", {}), ensure_ascii=False)
        ])

    # Explicit audit of the typography actually resolved from the supplied JSON.
    ws_typo = wb.create_sheet("Typography Applied")
    ws_typo.append(["Typography Role", "Size (px)", "Weight", "Color", "Font Family"])
    resolved_style = extract_design_style(design)
    for role, token in sorted(resolved_style.get("typography", {}).items()):
        ws_typo.append([
            role,
            token.get("size_px", ""),
            token.get("weight", ""),
            token.get("color", ""),
            resolved_style.get("font_family", ""),
        ])

    ws6 = wb.create_sheet("JSON Root Metadata")
    ws6.append(["JSON Root Key", "JSON Value"])
    for key, value in design.items():
        if key != "pages":
            ws6.append([key, json.dumps(value, ensure_ascii=False)])


    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for col in sheet.columns:
            letter = get_column_letter(col[0].column)
            max_len = max((len(str(c.value or "")) for c in col[:150]), default=12)
            if sheet.title in {"Visual Build Status", "JSON Design Audit", "JSON Page Metadata"} and col[0].column >= (6 if sheet.title == "Visual Build Status" else 5):
                sheet.column_dimensions[letter].width = 72
                for cell in col[1:]:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            else:
                sheet.column_dimensions[letter].width = min(max(max_len + 2, 14), 48)
        if sheet.title == "Visual Build Status":
            sheet.freeze_panes = "A2"
            for row_idx in range(2, sheet.max_row + 1):
                sheet.row_dimensions[row_idx].height = 42
    wb.save(output_dir / "Dashboard_Generation_Report.xlsx")


def main():
    print("=" * 78)
    print(APP_NAME)
    print("Version:", VERSION)
    print("=" * 78)
    print("ONE EXTRACTION | ONE MODEL INVENTORY | ONE BUILD PIPELINE")
    print("SEMANTIC MODEL: READ-ONLY / SHA-256 VERIFIED")
    print("UNAPPROVED OR AMBIGUOUS FIELDS: NEVER AUTO-BOUND")
    print("=" * 78)

    pbip_zip, design_path, output_parent = choose_inputs()
    for path in (pbip_zip, design_path):
        if not path.is_file():
            raise FileNotFoundError(path)
    if pbip_zip.suffix.lower() != ".zip":
        raise ValueError("PBIP input must be a .zip file containing one .pbip project.")
    if design_path.suffix.lower() != ".json":
        raise ValueError("Dashboard design input must be a .json file.")

    output_dir = output_parent / DEFAULT_OUTPUT_NAME
    if output_dir.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_dir = output_parent / f"{DEFAULT_OUTPUT_NAME}_{stamp}"
    output_dir.mkdir(parents=True, exist_ok=False)

    log_file = output_dir / "Dashboard_Generation.log"
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
    log.addHandler(file_handler)

    work_dir = output_dir / "_work"
    work_dir.mkdir()
    try:
        print("\n[1/5] Reading and normalizing dashboard design...")
        design = normalize_design_structure(read_json(design_path))
        pages = design.get("pages", [])
        if not pages:
            raise ValueError("Dashboard design JSON contains no valid pages[].")
        print(f"      Pages detected: {len(pages)}")
        component_count = sum(len(p.get("components", [])) for p in pages)
        visual_count = sum(len(p.get("visuals", [])) for p in pages)
        print(f"      Page components detected: {component_count}")
        print(f"      Data visuals detected: {visual_count}")
        if component_count == 0 and visual_count == 0:
            raise ValueError(
                "The JSON contains pages but no page-local components or visuals. "
                "Expected a supported dashboard JSON schema with page-local components[]."
            )

        print("\n[2/5] Extracting original PBIP project once...")
        source_root, source_pbip, source_report, source_model = extract_safe_project(
            pbip_zip, work_dir
        )
        project_root = output_dir / source_root.name
        shutil.copytree(source_root, project_root)

        copied_model = project_root / source_model.name
        before_hashes = tree_hashes(source_model)
        copied_hashes = tree_hashes(copied_model)
        if before_hashes != copied_hashes:
            raise RuntimeError("Semantic Model copy failed SHA-256 integrity verification.")

        print("\n[3/5] Building TMDL inventory and JSON-driven mapping review...")
        inventory = load_model_inventory(copied_model)
        required_rows = collect_mapping_requirements(design, inventory)
        add_mapping_suggestions(required_rows, inventory)
        mapping_path = output_dir / "Dashboard_Field_Mapping_Review.xlsx"
        write_mapping_workbook(mapping_path, required_rows, inventory)

        # Human approval happens inside this same execution. Extraction and model
        # analysis are not repeated after the workbook is reviewed.
        if required_rows:
            print("\nMAPPING APPROVAL REQUIRED")
            print("1. Open this workbook:", mapping_path)
            print("2. Check Suggested Model Reference against Model Inventory.")
            print("3. Fill Approved Model Reference and set Approval = APPROVED.")
            print("4. Save AND CLOSE the workbook, then press ENTER here.")
            try:
                os.startfile(str(mapping_path))
            except (AttributeError, OSError):
                print("      Could not open Excel automatically. Open the path above manually.")
            input("\nPress ENTER after saving and closing the mapping workbook...")

        approved, required_rows = read_approved_mapping(mapping_path, required_rows, inventory)
        write_mapping_workbook(mapping_path, required_rows, inventory)
        approved_count = sum(1 for row in required_rows if row["Build Status"] == "APPROVED")
        print(f"      Approved mappings: {approved_count}/{len(required_rows)}")

        print("\n[4/5] Generating PBIR pages, text elements, KPI cards, filters and chart panels...")
        report_dir = next(project_root.glob("*.Report"))
        existing_visual_schema = None
        for visual_json in (report_dir / "definition" / "pages").rglob("visual.json"):
            try:
                existing_visual_schema = read_json(visual_json).get("$schema")
                if existing_visual_schema:
                    break
            except Exception:
                continue
        visual_schema = existing_visual_schema or VISUAL_SCHEMA_FALLBACK

        result = build_dashboard(
            project_root, design, inventory, required_rows, approved,
            visual_schema
        )

        after_hashes = tree_hashes(copied_model)
        model_unchanged = before_hashes == after_hashes
        if not model_unchanged:
            raise RuntimeError("Semantic Model SHA-256 changed. Output is rejected.")

        write_generation_report(output_dir, result, model_unchanged,
                                required_rows, inventory, design)
        layout_xlsx, layout_csv = write_layout_issue_files(
            output_dir, result.get("layout_issues", [])
        )

        manifest = {
            "generator": APP_NAME,
            "version": VERSION,
            "mode": "SINGLE_RUN_APPROVED_MAPPING_ONLY",
            "source_pbip_zip": pbip_zip.name,
            "project": project_root.name,
            "pbip_file": str(next(project_root.glob("*.pbip")).relative_to(output_dir)),
            "pages": result["pages"],
            "page_canvas": {"width": 1920, "height": 1080, "aspect_ratio": "16:9"},
            "source_geometry_canvas": "Inferred per page/component from JSON metadata; no global fixed assumption",
            "geometry_scale_factor": "Per-component reference canvas; page-local pixels preserved when dimensions match",
            "visual_containers_created": result["visual_containers_created"],
            "bound_visuals": result["bound_visuals"],
            "unbound_visuals": result["unbound_visuals"],
            "layout_issue_count": len(result.get("layout_issues", [])),
            "layout_issue_report_xlsx": layout_xlsx.name,
            "layout_issue_report_csv": layout_csv.name,
            "semantic_model_unchanged": model_unchanged,
            "semantic_model_file_count": len(after_hashes),
            "mapping_rows": len(required_rows),
            "approved_mapping_rows": approved_count,
            "measure_count_discovered_from_pbip_model": len(inventory["measures"]),
            "design_source": "dashboard_design.json_only",
            "schema_adapter": "Universal alias/structure/geometry adapter v3",
            "unknown_component_policy": "Preserve as text/audit entry; never silently discard",
            "chart_type_resolution": "Alias registry with source label retained",
            "dax_workbook_required": False,
            "runtime_dax_validation": "Not performed by this file generator. Open in Power BI Desktop and validate.",
            "source_specification_id": _as_dict(design.get("source_specification_metadata")).get("specification_id"),
            "source_specification_version": _as_dict(design.get("source_specification_metadata")).get("specification_version"),
            "source_json_component_count": _as_dict(design.get("source_specification_metadata")).get("original_component_count", component_count),
            "source_json_measure_catalog_count": len(_as_dict(design.get("source_specification_metadata")).get("measure_catalog", [])),
            "source_json_semantic_table_count": len(_as_dict(_as_dict(design.get("source_specification_metadata")).get("semantic_model")).get("tables", [])),
            "source_json_semantic_relationship_count": len(_as_dict(_as_dict(design.get("source_specification_metadata")).get("semantic_model")).get("relationships", [])),
            "source_json_global_warning_rule_count": len(_as_dict(design.get("source_specification_metadata")).get("global_warning_rules", [])),
            "source_specification_metadata_file": "Dashboard_Source_Specification_Metadata.json",
            "typography_applied": extract_design_style(design).get("typography", {}),
            "typography_font_family": extract_design_style(design).get("font_family", ""),
            "typography_note": "Role-based tokens are applied where supported by the target PBIR visual. Native Power BI pageNavigator label typography may remain controlled by Power BI's built-in visual formatting."
        }
        write_json(output_dir / "Dashboard_Source_Specification_Metadata.json",
                   design.get("source_specification_metadata", {}))
        write_json(output_dir / "Dashboard_Generation_Manifest.json", manifest)

        print("\n[5/5] Cleaning temporary files and completing build...")
        shutil.rmtree(work_dir, ignore_errors=True)

        print("\n" + "=" * 78)
        print("DASHBOARD GENERATION COMPLETED")
        print("=" * 78)
        print("PBIP project :", project_root)
        print("PBIP file    :", next(project_root.glob("*.pbip")))
        print("Mapping file :", mapping_path)
        print("Build report :", output_dir / "Dashboard_Generation_Report.xlsx")
        print("Layout XLSX  :", layout_xlsx)
        print("Layout CSV   :", layout_csv)
        print("Log file     :", log_file)
        print("Pages        :", result["pages"])
        print("Visuals      :", result["visual_containers_created"])
        print("Bound        :", result["bound_visuals"])
        print("Unbound      :", result["unbound_visuals"])
        print("Layout issues:", len(result.get("layout_issues", [])))
        print("Model intact :", model_unchanged)
        print("\nUnapproved fields remain unbound. Review the report before using the dashboard.")
        print("=" * 78)
    finally:
        # Retain the output project and logs, but never leave extracted staging files.
        shutil.rmtree(work_dir, ignore_errors=True)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        log.exception("Dashboard generation failed")
        print("\nERROR:", exc)
        sys.exit(1)
