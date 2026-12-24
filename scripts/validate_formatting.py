#!/usr/bin/env python3
"""Validate structural and visual fidelity to the bundled model template.

The validator uses the original workbook as the source of truth. It verifies
provenance, worksheet architecture, hierarchy rows, semantic cell formatting,
column widths, row heights, header-band placement, placeholders and generic
spreadsheet-table artifacts. It can also render the target and a template
exemplar for mandatory human/AI visual comparison.

Exit codes:
  0 = programmatic checks passed and visual review recorded as PASS
  1 = material programmatic failure or visual review recorded as FAIL
  2 = programmatic checks passed but visual review remains UNVERIFIED
"""
from __future__ import annotations

import argparse
import copy
import json
import math
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Mapping

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw

from apply_template_formatting import (
    DEFAULT_TEMPLATE,
    DIRECT_LINK_RE,
    PLACEHOLDER_RE,
    TemplateWorkbookBuilder,
    file_sha256,
    column_width,
    header_exemplar,
    header_role,
    hierarchy_layout_failures,
    is_supporting_driver,
)

from number_display import validate_number_display, apply_render_precision

ALLOWED_MODEL_FILLS = {None, "D9E2F3", "FFC6C6", "FFFFCC", "2F75B5", "FFFFFF"}
ALLOWED_FONT_COLORS = {None, "000000", "0000FF", "388600", "FFFFFF"}


def _custom_properties(wb) -> dict[str, str]:
    return {prop.name: str(prop.value) for prop in wb.custom_doc_props}


def _rgb(color) -> str | None:
    if color is None:
        return None
    if getattr(color, "type", None) == "rgb" and getattr(color, "rgb", None):
        return str(color.rgb)[-6:].upper()
    if getattr(color, "type", None) == "theme":
        theme = getattr(color, "theme", None)
        if theme == 1:
            return "000000"
        if theme == 0:
            return "FFFFFF"
        return f"THEME:{theme}"
    if getattr(color, "type", None) == "indexed":
        return f"INDEXED:{getattr(color, 'indexed', None)}"
    return None


def _fill(cell) -> str | None:
    if cell.fill.patternType != "solid":
        return None
    return _rgb(cell.fill.fgColor)


def _font(cell) -> str | None:
    return _rgb(cell.font.color)


def _border_styles(cell) -> tuple[str | None, str | None, str | None, str | None]:
    return (cell.border.left.style, cell.border.right.style, cell.border.top.style, cell.border.bottom.style)


def _all_dotted(cell) -> bool:
    return all(style == "dotted" for style in _border_styles(cell))


def _no_borders(cell) -> bool:
    return all(style is None for style in _border_styles(cell))


def _close(a: float | None, b: float | None, tolerance: float = 0.15) -> bool:
    if a is None or b is None:
        return a is b
    return math.isclose(float(a), float(b), abs_tol=tolerance, rel_tol=0.0)


def _cell_has_content(cell) -> bool:
    return cell.value is not None and cell.value != ""


def _placeholder_issues(wb) -> list[str]:
    issues: list[str] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and ("TEMPLATE ONLY" in value or PLACEHOLDER_RE.search(value)):
                    issues.append(f"{ws.title}!{cell.coordinate}: unresolved placeholder {value!r}")
                if cell.comment and ("[" in cell.comment.text and "]" in cell.comment.text):
                    issues.append(f"{ws.title}!{cell.coordinate}: placeholder remains in comment")
    return issues


def _contiguous_groups(columns: list[dict[str, Any]]) -> list[tuple[int, int, str]]:
    groups: list[tuple[int, int, str]] = []
    index = 0
    while index < len(columns):
        item = columns[index]
        group = item.get("group") if item.get("kind") != "divider" else None
        if not group:
            index += 1
            continue
        end = index
        while end + 1 < len(columns):
            nxt = columns[end + 1]
            if nxt.get("kind") == "divider" or nxt.get("group") != group or header_role(nxt) != header_role(item):
                break
            end += 1
        groups.append((7 + index, 7 + end, str(group)))
        index = end + 1
    return groups


def validate_workbook(workbook: Path | str, template: Path | str = DEFAULT_TEMPLATE) -> dict[str, Any]:
    workbook = Path(workbook)
    template = Path(template)
    wb = load_workbook(workbook, data_only=False)
    props = _custom_properties(wb)
    failures: list[str] = []
    warnings: list[str] = []

    template_hash = file_sha256(template)
    if props.get("CFM_TEMPLATE_SHA256") != template_hash:
        failures.append("Template provenance missing or does not match the bundled source workbook")
    if props.get("CFM_BUILD_METHOD") != "template-inheritance":
        failures.append("Workbook was not recorded as built through template inheritance")
    manifest_text = props.get("CFM_LAYOUT_MANIFEST")
    if not manifest_text:
        failures.append("CFM_LAYOUT_MANIFEST custom property is missing")
        manifest: dict[str, Any] = {"sheet_order": [], "sheets": {}}
    else:
        try:
            manifest = json.loads(manifest_text)
        except json.JSONDecodeError as exc:
            failures.append(f"CFM_LAYOUT_MANIFEST is invalid JSON: {exc}")
            manifest = {"sheet_order": [], "sheets": {}}

    preview = manifest.get("preview") is True
    if preview:
        if wb.sheetnames != ["Output sheet"]:
            failures.append("Approval preview must contain exactly one Output sheet")
    elif not wb.sheetnames or wb.sheetnames[0] != "Overview":
        failures.append("Overview must be the first worksheet")
    expected_order = ([] if preview else ["Overview"]) + list(manifest.get("sheet_order", []))
    if expected_order and wb.sheetnames != expected_order:
        failures.append(f"Worksheet order differs from template manifest: expected {expected_order}, got {wb.sheetnames}")
    failures.extend(_placeholder_issues(wb))

    if "Overview" in wb.sheetnames:
        overview = wb["Overview"]
        if overview.sheet_view.showGridLines is not False:
            failures.append("Overview: gridlines must be hidden")
        expected_map = list(manifest.get("sheet_order", []))
        actual_map = [overview.cell(r,2).value for r in range(14,overview.max_row+1) if overview.cell(r,2).value is not None]
        if actual_map != expected_map:
            failures.append("Overview: tab map differs from active workbook sheets")
        for idx,name in enumerate(expected_map,14):
            link = overview.cell(idx,2).hyperlink
            if not link or link.location != "'" + name.replace("'","''") + "'!B2":
                failures.append(f"Overview!B{idx}: missing or stale navigation link")
        for idx in range(14+len(expected_map),overview.max_row+1):
            if overview.cell(idx,2).hyperlink or overview.cell(idx,3).value is not None:
                failures.append(f"Overview!B{idx}: inactive template navigation row remains")
        for row in overview.iter_rows(min_col=2, max_col=6):
            for cell in row:
                if isinstance(cell.value, str) and cell.value.strip().lower() in {"scope", "logic approval"}:
                    failures.append(f"Overview!{cell.coordinate}: Scope / Logic approval fields must not be included")

    source_builder = TemplateWorkbookBuilder(template)
    source = source_builder.exemplar_ws
    source_divider_width = column_width(source, source_builder.exemplars.divider_col)
    base_widths = {get_column_letter(i): column_width(source, i) for i in range(1, 7)}

    sheets_meta: Mapping[str, Any] = manifest.get("sheets", {})
    for sheet_name in manifest.get("sheet_order", []):
        if sheet_name not in wb.sheetnames:
            failures.append(f"Manifest sheet missing: {sheet_name}")
            continue
        ws = wb[sheet_name]
        meta = sheets_meta.get(sheet_name, {})
        sheet_type = meta.get("type")
        if ws.sheet_view.showGridLines is not False:
            failures.append(f"{sheet_name}: gridlines must be hidden")
        if sheet_type == "separator":
            if not sheet_name.endswith(">"):
                failures.append(f"{sheet_name}: separator title must end in > or >>")
            if ws.sheet_properties.tabColor is None:
                failures.append(f"{sheet_name}: separator tab color is missing")
            for row in ws.iter_rows():
                for cell in row:
                    if cell.data_type == "f":
                        failures.append(f"{sheet_name}!{cell.coordinate}: formulas are not allowed on separator tabs")
            continue
        if sheet_type == "qa":
            if not ws.freeze_panes:
                warnings.append(f"{sheet_name}: QA sheet has no freeze panes")
            continue
        if sheet_type != "model":
            failures.append(f"{sheet_name}: unknown manifest sheet type {sheet_type!r}")
            continue

        columns = list(meta.get("columns", []))
        active_end = int(meta.get("active_end_col", 6 + len(columns)))
        if not columns:
            failures.append(f"{sheet_name}: no analytical columns recorded")
            continue
        for letter, expected_width in base_widths.items():
            actual = column_width(ws, ord(letter)-64)
            if not _close(actual, expected_width):
                failures.append(f"{sheet_name}: column {letter} width {actual} differs from template {expected_width}")
        if ws.freeze_panes != meta.get("freeze_panes"):
            failures.append(f"{sheet_name}: freeze panes {ws.freeze_panes!r} differ from recorded template layout {meta.get('freeze_panes')!r}")
        if ws.sheet_view.zoomScale not in (None, source.sheet_view.zoomScale):
            warnings.append(f"{sheet_name}: zoom scale {ws.sheet_view.zoomScale} differs from template {source.sheet_view.zoomScale}")

        # Required left-to-right architecture and dimension headers.
        for offset, col_meta in enumerate(columns, start=7):
            letter = get_column_letter(offset)
            if col_meta.get("kind") == "divider":
                if not _close(column_width(ws, offset), source_divider_width):
                    failures.append(f"{sheet_name}: divider column {letter} width differs from template")
                for row_idx in range(1, ws.max_row + 1):
                    if _cell_has_content(ws.cell(row_idx, offset)):
                        failures.append(f"{sheet_name}!{letter}{row_idx}: divider column must remain blank")
            else:
                if not _close(column_width(ws, offset), float(col_meta.get("width", column_width(source, 7)))):
                    failures.append(f"{sheet_name}: analytical column {letter} width differs from its template-derived specification")
                if not _cell_has_content(ws.cell(8, offset)):
                    failures.append(f"{sheet_name}!{letter}8: analytical dimension header is missing")
                if ws.cell(8, offset).alignment.horizontal != "right":
                    failures.append(f"{sheet_name}!{letter}8: analytical dimension header must be right-aligned")
        for col_idx in range(active_end + 1, ws.max_column + 1):
            if any(_cell_has_content(ws.cell(row_idx, col_idx)) for row_idx in range(1, ws.max_row + 1)):
                failures.append(f"{sheet_name}: content exists outside the declared active model width in column {get_column_letter(col_idx)}")

        # Each active group inherits the correct historical / projected / case 2 band.
        # The new template uses Center Across Selection (centerContinuous), never merges.
        expected_header_cells: set[int] = set()
        if any(r.min_row <= 7 <= r.max_row for r in ws.merged_cells.ranges):
            failures.append(f"{sheet_name}: row 7 must use Center Across Selection, not merged cells")
        for start_col, end_col, label in _contiguous_groups(columns):
            expected_header_cells.update(range(start_col, end_col + 1))
            exemplar = header_exemplar(source, columns[start_col - 7])
            top_left = ws.cell(7, start_col)
            if top_left.value != label:
                failures.append(f"{sheet_name}!{top_left.coordinate}: header group should be {label!r}")
            for col_idx in range(start_col, end_col + 1):
                cell = ws.cell(7, col_idx)
                if (_fill(cell) != _fill(exemplar) or _font(cell) != _font(exemplar)
                    or not cell.font.bold or cell.alignment.horizontal != "centerContinuous"
                    or copy.copy(cell.border) != copy.copy(exemplar.border)):
                    failures.append(f"{sheet_name}!{cell.coordinate}: header must inherit {header_role(columns[start_col-7])} template style, white borders and Center Across Selection")
                if col_idx != start_col and _cell_has_content(cell):
                    failures.append(f"{sheet_name}!{cell.coordinate}: only the first cell of a centered group may contain its label")
        header_colors = {_fill(header_exemplar(source, {"header_role": role})) for role in ("historical", "projected", "case2")}
        for col_idx in range(1, active_end + 1):
            cell = ws.cell(7, col_idx)
            if col_idx not in expected_header_cells and (_fill(cell) in header_colors or _cell_has_content(cell)):
                failures.append(f"{sheet_name}!{cell.coordinate}: header band or text extends outside intended groups")

        failures.extend(hierarchy_layout_failures(ws, meta))

        # Row hierarchy and semantic cell styles.
        column_index = {item["key"]: 7 + idx for idx, item in enumerate(columns)}
        divider_cols = {7 + idx for idx, item in enumerate(columns) if item.get("kind") == "divider"}
        for row_meta in meta.get("rows", []):
            row_idx = int(row_meta["row"])
            role = row_meta["role"]
            if role == "blank":
                if any(_cell_has_content(ws.cell(row_idx, c)) for c in range(2, active_end + 1)):
                    failures.append(f"{sheet_name}!{row_idx}: blank spacer row contains content")
                continue
            label_col = {"level1": 3, "level2": 4, "level3": 5, "level4": 5, "detail": 5}[role]
            label_cell = ws.cell(row_idx, label_col)
            if not _cell_has_content(label_cell):
                failures.append(f"{sheet_name}!{label_cell.coordinate}: metric/section label is missing")
            if role == "level1":
                if ws.cell(row_idx, 2).value != "x":
                    failures.append(f"{sheet_name}!B{row_idx}: Level 1 marker is missing")
                for c in range(3, active_end + 1):
                    if c not in divider_cols and _fill(ws.cell(row_idx, c)) != "D9E2F3":
                        failures.append(f"{sheet_name}!{ws.cell(row_idx,c).coordinate}: Level 1 band must use template light blue")
                        break
                if not label_cell.font.bold:
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: Level 1 label must be bold")
            elif role == "level2":
                if ws.cell(row_idx, 3).value != "x":
                    failures.append(f"{sheet_name}!C{row_idx}: Level 2 marker is missing")
                for c in range(4, active_end + 1):
                    if c not in divider_cols and _fill(ws.cell(row_idx, c)) != "FFC6C6":
                        failures.append(f"{sheet_name}!{ws.cell(row_idx,c).coordinate}: Level 2 band must use template light pink")
                        break
                if not label_cell.font.bold:
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: Level 2 label must be bold")
            elif role == "level3":
                if ws.cell(row_idx, 4).value != "x":
                    failures.append(f"{sheet_name}!D{row_idx}: Level 3 marker is missing")
                for c in range(5, active_end + 1):
                    if c in divider_cols:
                        continue
                    border = ws.cell(row_idx, c).border
                    if border.top.style != "thin" or border.bottom.style != "thin":
                        failures.append(f"{sheet_name}!{ws.cell(row_idx,c).coordinate}: Level 3 row must retain top and bottom rules")
                        break
                if not label_cell.font.bold:
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: Level 3 label must be bold")
            elif role == "level4":
                if not label_cell.font.bold or label_cell.font.underline != "single":
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: Level 4 label must be bold and underlined")
                if _fill(label_cell) is not None:
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: Level 4 label must not use a fill")
            elif role == "detail":
                if label_cell.font.bold or label_cell.font.underline:
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: detail labels must remain plain")
                if _fill(label_cell) is not None or not _no_borders(label_cell):
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: detail labels must not use table-like fills or borders")

            try:
                supporting_driver = is_supporting_driver(role, ws.cell(row_idx, 6).value, row_meta.get("supporting_driver"))
            except ValueError as exc:
                failures.append(f"{sheet_name}!{row_idx}: {exc}")
                supporting_driver = False
            if role == "detail":
                expected_indent = (source.cell(source_builder.exemplars.row_by_role["detail"], 5).alignment.indent or 0) + int(supporting_driver)
                if label_cell.alignment.indent != expected_indent or (supporting_driver and label_cell.alignment.horizontal != "left"):
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: supporting driver/ratio label must be indented one extra level" if supporting_driver else f"{sheet_name}!{label_cell.coordinate}: ordinary detail label must retain template indentation")
                if supporting_driver:
                    for c in range(5, active_end + 1):
                        if c not in divider_cols and not ws.cell(row_idx, c).font.italic:
                            failures.append(f"{sheet_name}!{ws.cell(row_idx,c).coordinate}: supporting driver/ratio row must be italic (label, unit and numerical cells)")
                elif label_cell.font.italic:
                    failures.append(f"{sheet_name}!{label_cell.coordinate}: ordinary detail label must not be italic")
            populated_semantic_cells = row_meta.get("cells", {})
            if role.startswith("level"):
                if row_meta.get("group_output") is True:
                    if not populated_semantic_cells:
                        failures.append(f"{sheet_name}!{row_idx}: declared result missing from its designated hierarchy row")
                    for col_key, semantic in populated_semantic_cells.items():
                        if col_key in column_index:
                            cell = ws.cell(row_idx, column_index[col_key])
                            if cell.data_type != "f" or not cell.font.bold or semantic not in {"formula", "rate", "decimal", "link"}:
                                failures.append(f"{sheet_name}!{cell.coordinate}: styled result must be a bold formula/direct link on its designated row")
                elif row_meta.get("group_output") is False:
                    if populated_semantic_cells or not row_meta.get("heading_reason", "").strip():
                        failures.append(f"{sheet_name}!{row_idx}: label-only heading must have no numeric result and documented rationale")
                else:
                    failures.append(f"{sheet_name}!{row_idx}: missing group_output declaration")
            # A manifest must not silently omit populated numeric cells, including moved group results.
            for col_key, col_idx in column_index.items():
                if col_idx not in divider_cols and _cell_has_content(ws.cell(row_idx, col_idx)) and col_key not in populated_semantic_cells:
                    failures.append(f"{sheet_name}!{ws.cell(row_idx,col_idx).coordinate}: undeclared numerical cell")
            if populated_semantic_cells and not row_meta.get("unit_optional") and not _cell_has_content(ws.cell(row_idx, 6)):
                failures.append(f"{sheet_name}!F{row_idx}: dedicated unit column is blank for a populated metric row")
            for col_key, semantic in populated_semantic_cells.items():
                if col_key not in column_index:
                    failures.append(f"{sheet_name}: manifest references unknown column {col_key}")
                    continue
                cell = ws.cell(row_idx, column_index[col_key])
                if cell.alignment.horizontal != "right":
                    failures.append(f"{sheet_name}!{cell.coordinate}: numerical cells must be right-aligned")
                font_color = _font(cell)
                fill_color = _fill(cell)
                if semantic == "input":
                    if font_color != "0000FF":
                        failures.append(f"{sheet_name}!{cell.coordinate}: editable input must use blue text")
                    if role in {"detail", "level4"} and (fill_color != "FFFFCC" or not _all_dotted(cell)):
                        failures.append(f"{sheet_name}!{cell.coordinate}: editable input must use pale-yellow fill and dotted outline")
                    if isinstance(cell.value, (int, float)) and not cell.comment:
                        failures.append(f"{sheet_name}!{cell.coordinate}: editable numerical input lacks source/assumption comment")
                elif semantic == "source":
                    if font_color != "0000FF" or fill_color is not None:
                        failures.append(f"{sheet_name}!{cell.coordinate}: hardcoded source data must be blue text without input shading")
                    series = ws.cell(row_idx, 5).comment
                    if isinstance(cell.value, (int, float)) and not cell.comment and not (row_meta.get("source_series") and series and series.text.startswith("Same-source series:")):
                        failures.append(f"{sheet_name}!{cell.coordinate}: hardcoded numerical source lacks cell or explicit same-source series comment")
                elif semantic == "link":
                    if font_color != "388600" or not isinstance(cell.value, str) or not DIRECT_LINK_RE.fullmatch(cell.value):
                        failures.append(f"{sheet_name}!{cell.coordinate}: direct cross-sheet link must be a green direct-reference formula")
                elif semantic in {"formula", "rate", "decimal"}:
                    if font_color != "000000" or not isinstance(cell.value, str) or not cell.value.startswith("="):
                        failures.append(f"{sheet_name}!{cell.coordinate}: calculation must be a black Excel formula")
                else:
                    failures.append(f"{sheet_name}!{cell.coordinate}: unknown semantic role {semantic!r}")

            # Reject generic table boxes and alternative colors in the active model area.
            for col_idx in range(2, active_end + 1):
                if col_idx in divider_cols:
                    continue
                cell = ws.cell(row_idx, col_idx)
                fill_color = _fill(cell)
                font_color = _font(cell)
                if fill_color not in ALLOWED_MODEL_FILLS:
                    failures.append(f"{sheet_name}!{cell.coordinate}: non-template fill color {fill_color}")
                if font_color not in ALLOWED_FONT_COLORS:
                    failures.append(f"{sheet_name}!{cell.coordinate}: non-template font color {font_color}")
                if role == "detail":
                    borders = _border_styles(cell)
                    if all(style in {"thin", "medium", "thick", "double"} for style in borders):
                        failures.append(f"{sheet_name}!{cell.coordinate}: generic boxed-table border detected")

        declared_rows = {int(r["row"]) for r in meta.get("rows", [])}
        for row_idx in range(9, ws.max_row + 1):
            if row_idx not in declared_rows and any(_cell_has_content(ws.cell(row_idx,c)) for c in range(2,active_end+1)):
                failures.append(f"{sheet_name}!{row_idx}: populated row outside the template layout manifest")
        if ws.tables:
            failures.append(f"{sheet_name}: generic Excel tables are not permitted")

        failures.extend(validate_number_display(ws, meta))

        # Row heights for hierarchy levels should inherit the exemplar where specified.
        exemplar_rows = source_builder.exemplars.row_by_role
        for row_meta in meta.get("rows", []):
            role = row_meta["role"]
            if role in exemplar_rows:
                expected_height = source.row_dimensions[exemplar_rows[role]].height
                actual_height = ws.row_dimensions[int(row_meta["row"])].height
                if expected_height is not None and not _close(actual_height, expected_height, tolerance=0.25):
                    failures.append(f"{sheet_name}!{row_meta['row']}: row height differs from {role} exemplar")

    return {
        "workbook": str(workbook),
        "template": str(template),
        "template_sha256": template_hash,
        "programmatic_status": "PASS" if not failures else "FAIL",
        "failures": failures,
        "warnings": warnings,
        "manifest_version": manifest.get("version"),
    }


def _render_sheet(artifact, sheet_name: str, cell_range: str, output: Path) -> Path:
    output.parent.mkdir(parents=True, exist_ok=True)
    artifact.render({"sheet_name": sheet_name, "range": cell_range, "scale": 1.3, "headers": False}).save(output)
    if not output.exists() or output.stat().st_size == 0:
        raise RuntimeError(f"Rendering produced no image for {sheet_name}")
    return output


def _render_view(path: Path, target: Path) -> Path:
    """Render-only copy: simulate Excel Center Across Selection if the renderer does not implement it.

    Never save this copy over the actual model. Render saved cached results, not a
    fresh recalculation; this avoids needless recomputation and preserves evidence.
    """
    wb = load_workbook(path, data_only=True)
    props = _custom_properties(wb)
    manifest = json.loads(props.get("CFM_LAYOUT_MANIFEST", "{}"))
    for ws in wb.worksheets:
        meta = manifest.get("sheets", {}).get(ws.title, {})
        if meta.get("type") == "model":
            apply_render_precision(ws, meta)
            # The preview renderer does not display Excel label indentation. Use
            # three nonbreaking spaces per level in this disposable view only.
            for row in meta.get("rows", []):
                if row.get("role") != "detail":
                    continue
                label = ws.cell(int(row["row"]), 5)
                indent = int(label.alignment.indent or 0)
                if indent and isinstance(label.value, str):
                    label.value = "\u00a0" * (3 * indent) + label.value
                    alignment = copy.copy(label.alignment)
                    alignment.indent = 0
                    label.alignment = alignment
        # Only replace recognized centered bands on row 7 with equivalent visual merges.
        if any(r.min_row <= 7 <= r.max_row for r in ws.merged_cells.ranges):
            continue
        c = 7
        while c <= ws.max_column:
            cell = ws.cell(7,c)
            if cell.alignment.horizontal != "centerContinuous" or not _cell_has_content(cell):
                c += 1
                continue
            last = c
            while last < ws.max_column:
                nxt = ws.cell(7,last+1)
                if nxt.alignment.horizontal != "centerContinuous" or _cell_has_content(nxt) or _fill(nxt) != _fill(cell):
                    break
                last += 1
            if last > c:
                # preserve the complete fill across the merged rendering surrogate
                styles = {i: copy.copy(ws.cell(7,i)._style) for i in range(c,last+1)}
                ws.merge_cells(start_row=7,start_column=c,end_row=7,end_column=last)
                for i, style in styles.items():
                    ws.cell(7,i)._style = style
                alignment = copy.copy(cell.alignment)
                alignment.horizontal = "center"
                cell.alignment = alignment
            c = last + 1
    wb.save(target)
    return target


def _select_sections(wb, full_render: bool = False):
    props = _custom_properties(wb)
    manifest = json.loads(props.get("CFM_LAYOUT_MANIFEST", "{}"))
    meta = manifest.get("sheets", {})
    chosen = []
    if "Overview" in wb.sheetnames:
        chosen.append(("Overview", f"A1:F{max(23, wb['Overview'].max_row)}"))
    kinds = set()
    for name in manifest.get("sheet_order", []):
        m = meta.get(name,{})
        if m.get("type") != "model":
            if full_render and m.get("type") == "qa":
                chosen.append((name,f"A1:O{wb[name].max_row}"))
            continue
        kind = m.get("kind")
        layout_key = (kind, m.get("hierarchy_mode", "output_first"))
        if not full_render and (kind not in {"output","input","calculation","source"} or layout_key in kinds):
            continue
        kinds.add(layout_key)
        end = int(m.get("active_end_col",wb[name].max_column))
        maxrow = max(9,max((int(r["row"]) for r in m.get("rows",[])),default=8))
        # Representative first 30 rows; render the whole sheet only on request.
        lastrow = maxrow if full_render else min(maxrow,30)
        # For very wide schedules use a representative first 15 numerical columns; full render is optional.
        lastcol = end if full_render else min(end,21)
        chosen.append((name,f"A1:{get_column_letter(lastcol)}{lastrow}"))
    if not chosen:
        raise ValueError("No representative model sections found in layout manifest")
    return chosen

def _contact_sheet(images: list[Path], output: Path, title: str) -> None:
    if not images:
        return
    thumbs: list[Image.Image] = []
    width = 1100
    for image_path in images:
        image = Image.open(image_path).convert("RGB")
        ratio = width / image.width
        thumbs.append(image.resize((width, max(1, int(image.height * ratio)))))
    label_height = 34
    total_height = 50 + sum(img.height + label_height for img in thumbs)
    canvas = Image.new("RGB", (width + 40, total_height), "white")
    draw = ImageDraw.Draw(canvas)
    draw.text((20, 15), title, fill="black")
    y = 50
    for image_path, image in zip(images, thumbs):
        draw.text((20, y), image_path.name, fill="black")
        y += label_height
        canvas.paste(image, (20, y))
        y += image.height
    canvas.save(output)


def render_comparison(workbook: Path, template: Path, render_dir: Path, *, full_render: bool = False, cache_dir: Path | None = None, timeout: float = 30, budget: float = 90) -> dict[str, Any]:
    from render_optimized import render_comparison as optimized_render
    return optimized_render(workbook, template, render_dir, full_render=full_render, cache_dir=cache_dir, timeout=timeout, budget=budget)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument("--render-dir", type=Path)
    parser.add_argument("--full-render", action="store_true")
    parser.add_argument("--cache-dir", type=Path)
    parser.add_argument("--evidence", type=Path, help="Existing render evidence JSON from the same unchanged workbook; avoids rerendering")
    parser.add_argument("--visual-review", choices=("pass", "fail", "unverified"), default="unverified")
    parser.add_argument("--review-note", default="")
    parser.add_argument("--report", type=Path)
    args = parser.parse_args()

    report = validate_workbook(args.workbook, args.template)
    if args.render_dir:
        try:
            report["render"] = render_comparison(args.workbook, args.template, args.render_dir, full_render=args.full_render, cache_dir=args.cache_dir)
            (args.render_dir / "render_evidence.json").write_text(json.dumps(report["render"],indent=2))
        except Exception as exc:  # rendering availability must be disclosed
            report["render_error"] = str(exc)
            report["warnings"].append(f"Visual rendering failed: {exc}")
    if args.evidence and not args.render_dir:
        try:
            report["render"] = json.loads(args.evidence.read_text())
        except Exception as exc:
            report["warnings"].append(f"Could not load render evidence: {exc}")
    report["visual_status"] = args.visual_review.upper()
    report["visual_review_note"] = args.review_note
    if args.visual_review == "pass":
        evidence = report.get("render", {})
        images = evidence.get("target_pages", []) + evidence.get("template_pages", [])
        if (evidence.get("workbook_sha256") != file_sha256(args.workbook) or evidence.get("template_sha256") != file_sha256(args.template) or not images or not all(Path(p).is_file() for p in images)):
            report["failures"].append("Visual PASS requires successful render evidence for this exact workbook and template")
        if not args.review_note.strip():
            report["failures"].append("Visual PASS requires a reviewer note")
    elif args.visual_review == "fail":
        report["failures"].append("Visual review identified material formatting deviation")
    else:
        report["warnings"].append("Visual comparison remains UNVERIFIED; do not claim full template-fidelity sign-off")

    if report["failures"]:
        report["overall_status"] = "FAIL"
        exit_code = 1
    elif args.visual_review == "pass":
        report["overall_status"] = "PASS"
        exit_code = 0
    else:
        report["overall_status"] = "UNVERIFIED"
        exit_code = 2

    text = json.dumps(report, indent=2, default=str)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(text + "\n", encoding="utf-8")
    print(text)
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
