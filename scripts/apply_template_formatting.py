#!/usr/bin/env python3
"""Build consulting-model workbooks by inheriting the bundled Excel template.

This module is intentionally template-driven. It loads the original workbook,
duplicates exemplar sheets in the same workbook, and copies cell/row styles from
identified exemplar cells. It never recreates the visual system from hardcoded
style IDs.

Typical use:
    from apply_template_formatting import TemplateWorkbookBuilder

    builder = TemplateWorkbookBuilder()
    builder.create_group("output", "Key output>>", "Executive-facing outputs")
    sheet = builder.create_model_sheet(...)
    sheet.append_row(...)
    builder.finalize("model.xlsx", overview={...})

A JSON CLI is also available. Run with --example-spec to write a documented
starter specification, then build with --spec and --output.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.packaging.custom import StringProperty
from openpyxl.utils import get_column_letter, column_index_from_string, range_boundaries
from openpyxl.formula.tokenizer import Tokenizer, TokenizerError
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

from number_display import apply_number_display

VERSION = "3.3.0"
HIERARCHY_MODES = {"output_first", "sequential"}
DEFAULT_TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "consulting_model_template.xlsx"

GROUP_EXEMPLARS = {
    "output": "Key output>>",
    "input": "Input>",
    "calculation": "Calculation>",
    "validation": "Validation>",
    "source": "Raw data>",
}
MODEL_EXEMPLARS = {
    "output": "Output",
    "input": "Assumptions",
    "calculation": "Calculation",
    "source": "Source data",
}

ROW_MARKERS = {
    "level1": "[Level 1 section]",
    "level2": "[Level 2 subsection / key total]",
    "level3": "[Level 3 subgroup / subtotal]",
    "level4": "[Level 4 subheading]",
    "source": "[Historical metric / forecast driver]",
    "input": "[Editable assumption]",
    "link": "[Direct cross-sheet link]",
    "formula": "[Calculated metric]",
    "rate": "[Calculated rate]",
    "decimal": "[Additional detail]",
}

DIRECT_LINK_RE = re.compile(
    r"^=\+?(?:'[^']*(?:''[^']*)*'|[A-Za-z_][A-Za-z0-9_. ]*)!\$?[A-Z]{1,3}\$?\d+$",
    re.IGNORECASE,
)
PLACEHOLDER_RE = re.compile(r"\[[^\]]+\]")


def file_sha256(path: Path | str) -> str:
    h = hashlib.sha256()
    with Path(path).open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _local_row_ranges(formula: str, sheet_name: str):
    """Yield row spans of explicit same-sheet A1 references (not named ranges)."""
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError:
        return
    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        address = token.value
        if "!" in address:
            sheet, address = address.rsplit("!", 1)
            if sheet.strip("'").replace("''", "'").casefold() != sheet_name.casefold():
                continue
        try:
            _, first, _, last = range_boundaries(address)
        except ValueError:
            continue
        if first is not None and last is not None:
            yield first, last


def hierarchy_layout_failures(ws, meta: Mapping[str, Any]) -> list[str]:
    """Check worksheet-level hierarchy intent against actual rows and formulas.

    Output-first retains the existing group declarations. Sequential statements
    use scope headings and bottom subtotals. Review named/indirect references,
    cross-sheet ties and business meaning independently; this is a structural check.
    """
    mode = meta.get("hierarchy_mode", "output_first")  # legacy manifests
    if mode not in HIERARCHY_MODES:
        return [f"{ws.title}: invalid hierarchy_mode {mode!r}"]
    if mode == "output_first":
        return []
    failures = []
    rows = sorted(meta.get("rows", []), key=lambda r: int(r["row"]))
    section_rows = [int(r["row"]) for r in rows if r["role"] == "level1"]
    columns = {c["key"]: i for i, c in enumerate(meta.get("columns", []), 7) if c.get("kind") != "divider"}
    section_start = None
    has_components = False
    has_result = False
    for row in rows:
        idx, role = int(row["row"]), row["role"]
        if role == "blank":
            continue
        prefix = f"{ws.title}!{idx}"
        if role == "level1":
            section_start = idx
            has_components = False
        elif section_start is None:
            failures.append(f"{prefix}: sequential statement must start with a Level 1 scope heading")
        if role in {"level1", "level4"} and row.get("group_output") is not False:
            failures.append(f"{prefix}: sequential scope/subheading must be label-only; place results below contributing lines")
        if role in {"level2", "level3"}:
            has_result = True
            if row.get("group_output") is not True or not row.get("cells"):
                failures.append(f"{prefix}: sequential Level 2/3 must be a populated financial result/subtotal")
            if not has_components:
                failures.append(f"{prefix}: sequential result must follow populated contributing rows within its statement")
            section_end = next((r for r in section_rows if r > idx), ws.max_row + 1)
            for key in row.get("cells", {}):
                if key not in columns:
                    continue
                cell = ws.cell(idx, columns[key])
                if cell.data_type != "f" or not isinstance(cell.value, str):
                    continue
                for first, last in _local_row_ranges(cell.value, ws.title):
                    if max(first, idx + 1) <= min(last, section_end - 1):
                        failures.append(f"{ws.title}!{cell.coordinate}: sequential result refers to a lower row in its own statement; place contributors above it")
                        break
        if role == "detail" and row.get("cells"):
            has_components = True
    if not has_result:
        failures.append(f"{ws.title}: sequential statement has no financial result/subtotal")
    return failures


def is_supporting_driver(role: str, unit: str, override: bool | None = None) -> bool:
    """Percentage details default to supporting ratios; declare other drivers explicitly."""
    if override is not None and (not isinstance(override, bool) or role != "detail"):
        raise ValueError("supporting_driver must be boolean and is only for detail rows")
    if role != "detail":
        return False
    if override is not None:
        return override
    normalized = str(unit or "").strip().lower()
    return normalized.startswith("%") or normalized in {"percent", "percentage"}


def apply_supporting_driver_styles(ws, meta: Mapping[str, Any], detail_indent: float) -> None:
    """Overlay only indentation and italics, after semantic styles are assigned."""
    active_columns = [5, 6] + [i for i, c in enumerate(meta["columns"], 7) if c.get("kind") != "divider"]
    for row in meta.get("rows", []):
        r = int(row["row"])
        if not is_supporting_driver(row["role"], ws.cell(r, 6).value, row.get("supporting_driver")):
            continue
        label = ws.cell(r, 5)
        alignment = copy.copy(label.alignment)
        alignment.horizontal = "left"  # Excel requires explicit left/right/distributed alignment for indentation.
        alignment.indent = detail_indent + 1
        label.alignment = alignment
        for col in active_columns:
            cell = ws.cell(r, col)
            font = copy.copy(cell.font)
            font.italic = True
            cell.font = font


def _copy_style(src, dst, *, include_number_format: bool = True) -> None:
    """Copy style components directly from an exemplar cell."""
    dst.font = copy.copy(src.font)
    dst.fill = copy.copy(src.fill)
    dst.border = copy.copy(src.border)
    dst.alignment = copy.copy(src.alignment)
    dst.protection = copy.copy(src.protection)
    if include_number_format:
        dst.number_format = src.number_format


def _copy_comment(comment: Comment | None) -> Comment | None:
    if comment is None:
        return None
    return Comment(comment.text, comment.author)


def _set_custom_property(wb, name: str, value: str) -> None:
    existing = None
    for prop in wb.custom_doc_props:
        if prop.name == name:
            existing = prop
            break
    if existing is not None:
        wb.custom_doc_props.remove(existing)
    wb.custom_doc_props.append(StringProperty(name=name, value=value))


def _find_cell_containing(ws, exact_text: str):
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == exact_text:
                return cell
    raise ValueError(f"Template marker not found on {ws.title}: {exact_text}")


def _safe_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", "-", name).strip()
    if not cleaned:
        raise ValueError("Worksheet name cannot be blank")
    return cleaned[:31]


def column_width(ws, index: int) -> float:
    """Resolve Excel grouped column dimensions without creating default dimensions."""
    letter = get_column_letter(index)
    exact = ws.column_dimensions.get(letter)
    if exact is not None and exact.width is not None:
        return float(exact.width)
    for key, dim in ws.column_dimensions.items():
        first = dim.min or column_index_from_string(key)
        last = dim.max or first
        if first <= index <= last and dim.width is not None:
            return float(dim.width)
    return float(ws.sheet_format.defaultColWidth or 13)


def header_role(item: Mapping[str, Any]) -> str:
    explicit = item.get("header_role")
    if explicit is not None:
        if explicit not in {"historical", "projected", "case2"}:
            raise ValueError(f"Unknown header role: {explicit}")
        return str(explicit)
    label = str(item.get("group") or "").strip().lower()
    if label in {"historical", "actual", "actuals", "history"}:
        return "historical"
    if re.search(r"\bcase\s+[2-9]\d*\b", label):
        return "case2"
    return "projected"


def header_exemplar(ws, item: Mapping[str, Any]):
    return _find_cell_containing(ws, {"historical": "Historical", "projected": "Projected / case 1", "case2": "Case 2 (optional)"}[header_role(item)])


def _normalize_columns(columns: Sequence[Mapping[str, Any] | str]) -> list[dict[str, Any]]:
    normalized: list[dict[str, Any]] = []
    seen: set[str] = set()
    for index, raw in enumerate(columns):
        if isinstance(raw, str):
            item = {"key": raw, "label": raw, "kind": "dimension"}
        else:
            item = dict(raw)
            item.setdefault("kind", "dimension")
        if item["kind"] == "divider":
            item.setdefault("key", f"__divider_{index + 1}")
            item.setdefault("label", "")
            item["group"] = None
        else:
            item.setdefault("label", item.get("key", ""))
            item.setdefault("key", re.sub(r"\W+", "_", str(item["label"])).strip("_") or f"col_{index + 1}")
        if item["kind"] != "divider":
            # Auto-label common explicitly marked actual / forecast year dimensions.
            if re.fullmatch(r"\d{4}A", str(item.get("label", "")), flags=re.I):
                item["group"] = "Historical"
                item["header_role"] = "historical"
            elif re.fullmatch(r"\d{4}E", str(item.get("label", "")), flags=re.I):
                item["group"] = item.get("group") or "Projected"
            if item.get("group"):
                item["header_role"] = header_role(item)
                if item["header_role"] == "historical":
                    item["group"] = "Historical"
        key = str(item["key"])
        if key in seen:
            raise ValueError(f"Duplicate analytical column key: {key}")
        seen.add(key)
        item["key"] = key
        normalized.append(item)
    if not any(c["kind"] != "divider" for c in normalized):
        raise ValueError("At least one analytical dimension column is required")
    if normalized[0]["kind"] == "divider" or normalized[-1]["kind"] == "divider":
        raise ValueError("Divider columns cannot be first or last")
    for left, right in zip(normalized, normalized[1:]):
        if left["kind"] == right["kind"] == "divider":
            raise ValueError("Consecutive divider columns are not allowed")
    return normalized


@dataclass
class ExemplarMap:
    source_sheet: str
    marker_cells: dict[str, str]
    row_by_role: dict[str, int]
    numeric_col: int
    header_cell: str
    dimension_header_cell: str
    divider_col: int


class ModelSheet:
    """A template-inherited model sheet with row-oriented model construction."""

    def __init__(
        self,
        builder: "TemplateWorkbookBuilder",
        ws,
        kind: str,
        columns: list[dict[str, Any]],
        unit_note: str,
        freeze_before: str | None,
        case_selector: Mapping[str, Any] | None,
    ) -> None:
        self.builder = builder
        self.ws = ws
        self.kind = kind
        self.columns = columns
        self.unit_note = unit_note
        self.row_cursor = 9
        self.row_keys: dict[str, int] = {}
        self.column_index: dict[str, int] = {}
        for offset, item in enumerate(columns, start=7):
            self.column_index[item["key"]] = offset
        self.data_columns = [item for item in columns if item["kind"] != "divider"]
        self._configure_header(freeze_before=freeze_before, case_selector=case_selector)

    @property
    def active_end_col(self) -> int:
        return 6 + len(self.columns)

    def _configure_header(
        self,
        *,
        freeze_before: str | None,
        case_selector: Mapping[str, Any] | None,
    ) -> None:
        ws = self.ws
        b = self.builder
        src = b.exemplar_ws

        # Remove the original analytical block and rebuild it from the requested dimensions.
        for merged in list(ws.merged_cells.ranges):
            if merged.min_row <= 8 and merged.max_row >= 7:
                ws.unmerge_cells(str(merged))
        if ws.max_column >= 7:
            ws.delete_cols(7, ws.max_column - 6)
        ws.insert_cols(7, len(self.columns))

        # Expand grouped source dimensions into explicit per-column widths.
        ws.column_dimensions.clear()
        for col_idx in range(1, 7):
            letter = get_column_letter(col_idx)
            ws.column_dimensions[letter].width = column_width(src, col_idx)
        for row_idx in range(1, 9):
            if src.row_dimensions[row_idx].height is not None:
                ws.row_dimensions[row_idx].height = src.row_dimensions[row_idx].height

        # Re-extend the title rule and header-area styles to the active width.
        blank_header_src = src.cell(7, b.exemplars.divider_col)
        dim_header_src = src[b.exemplars.dimension_header_cell]
        divider_letter = get_column_letter(b.exemplars.divider_col)
        for offset, item in enumerate(self.columns, start=7):
            letter = get_column_letter(offset)
            if item["kind"] == "divider":
                ws.column_dimensions[letter].width = column_width(src, b.exemplars.divider_col)
                for row_idx in range(1, 9):
                    _copy_style(src.cell(row_idx, b.exemplars.divider_col), ws.cell(row_idx, offset))
                    ws.cell(row_idx, offset).value = None
            else:
                ws.column_dimensions[letter].width = float(item.get("width", column_width(src, 7)))
                for row_idx in range(1, 7):
                    _copy_style(src.cell(row_idx, 7), ws.cell(row_idx, offset))
                    ws.cell(row_idx, offset).value = None
                _copy_style(blank_header_src, ws.cell(7, offset))
                ws.cell(7, offset).value = None
                _copy_style(dim_header_src, ws.cell(8, offset))
                ws.cell(8, offset).value = item.get("label", "")

        # Preserve the title style and bottom border across the full active model width.
        _copy_style(src["B2"], ws["B2"])
        for col_idx in range(3, self.active_end_col + 1):
            template_col = min(col_idx, src.max_column)
            _copy_style(src.cell(2, template_col), ws.cell(2, col_idx))
            ws.cell(2, col_idx).value = None

        # Restrict dark-blue header bands to contiguous analytical groups only.
        start = 0
        while start < len(self.columns):
            item = self.columns[start]
            group = item.get("group") if item["kind"] != "divider" else None
            if not group:
                start += 1
                continue
            end = start
            while end + 1 < len(self.columns):
                nxt = self.columns[end + 1]
                if nxt["kind"] == "divider" or nxt.get("group") != group or header_role(nxt) != header_role(item):
                    break
                end += 1
            start_col = 7 + start
            end_col = 7 + end
            header_src = header_exemplar(src, item)
            for col_idx in range(start_col, end_col + 1):
                _copy_style(header_src, ws.cell(7, col_idx))
                ws.cell(7, col_idx).value = None
            ws.cell(7, start_col).value = str(group)
            start = end + 1

        _copy_style(src["C8"], ws["C8"])
        ws["C8"] = self.unit_note

        # Optional selector: retain only when the approved logic needs one.
        for row in ws.iter_rows(min_row=5, max_row=5, min_col=2, max_col=9):
            for cell in row:
                cell.value = None
                cell.comment = None
                _copy_style(src["C5"], cell)
        if case_selector:
            _copy_style(src["B5"], ws["B5"])
            _copy_style(src["F5"], ws["F5"])
            display_col = min((i for i in range(7,self.active_end_col+1) if self.columns[i-7]["kind"] != "divider"), key=lambda i: abs(i-9))
            display_cell = ws.cell(5, display_col)
            _copy_style(src["I5"], display_cell)
            ws["B5"] = str(case_selector.get("label", "Case"))
            ws["F5"] = case_selector.get("value", "")
            display_cell.value = case_selector.get("display", "Selected case")
            ws["B5"].comment = Comment(
                "Retain only when the model logic requires an active case selector.",
                "OpenAI",
            )
            options = list(case_selector.get("options", []))
            if options:
                escaped = ",".join(str(x).replace('"', '""') for x in options)
                dv = DataValidation(type="list", formula1=f'"{escaped}"', allow_blank=False)
                ws.add_data_validation(dv)
                dv.add(ws["F5"])

        if freeze_before is None:
            freeze_col = 7
        else:
            if freeze_before not in self.column_index:
                raise ValueError(f"Unknown freeze_before column key: {freeze_before}")
            freeze_col = self.column_index[freeze_before]
        ws.freeze_panes = f"{get_column_letter(freeze_col)}9"
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = src.sheet_view.zoomScale or 90

        # Print/render conventions make visual QA reproducible without changing Excel layout.
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = "1:8"

    def coord(self, row_key: str, column_key: str) -> str:
        return f"{get_column_letter(self.column_index[column_key])}{self.row_keys[row_key]}"

    def append_blank(self, *, key: str | None = None, height: float | None = None) -> int:
        row = self.row_cursor
        self.row_cursor += 1
        if key:
            if key in self.row_keys:
                raise ValueError(f"Duplicate row key: {key}")
            self.row_keys[key] = row
        for col_idx in range(1, self.active_end_col + 1):
            self.ws.cell(row, col_idx).value = None
            _copy_style(self.builder.exemplar_ws["A19"], self.ws.cell(row, col_idx))
        if height is not None:
            self.ws.row_dimensions[row].height = height
        self.builder._record_row(self.ws.title, row, "blank", None, {})
        return row

    def append_row(
        self,
        *,
        key: str,
        role: str,
        label: str,
        unit: str = "",
        cells: Mapping[str, Any] | None = None,
        default_semantic: str | None = None,
        number_format: str | None = None,
        height: float | None = None,
        show_marker: bool = True,
        unit_optional: bool = False,
        group_output: bool | None = None,
        heading_reason: str = "",
        source_comment: str | None = None,
        supporting_driver: bool | None = None,
    ) -> int:
        """Append one model row using a template hierarchy role.

        cells maps analytical column keys to either a raw value/formula or a dict:
          {"value": 0.35, "semantic": "input", "comment": "Source: ...",
           "number_format": "0.0%;(0.0%);\"-\""}

        Supported semantics: input, source, link, formula, rate, decimal.
        supporting_driver marks a subordinate ratio/rate/per-unit driver; percentage
        detail rows default to true, standalone percentage metrics may opt out.
        """
        if key in self.row_keys:
            raise ValueError(f"Duplicate row key: {key}")
        if role not in {"level1", "level2", "level3", "level4", "detail"}:
            raise ValueError(f"Unsupported row role: {role}")
        is_supporting_driver(role, unit, supporting_driver)  # validate declaration early
        row = self.row_cursor
        self.row_cursor += 1
        self.row_keys[key] = row
        self._apply_row_role(row, role, label=label, unit=unit, show_marker=show_marker)
        if source_comment:
            if role != "detail":
                raise ValueError("Shared source comments belong on detail metric rows")
            self.ws.cell(row, 5).comment = Comment("Same-source series: " + str(source_comment), "OpenAI")
        if group_output is not None and (role == "detail" or not isinstance(group_output, bool)):
            raise ValueError("group_output must be boolean and is only for hierarchy rows")
        if height is not None:
            self.ws.row_dimensions[row].height = height

        manifest_cells: dict[str, str] = {}
        for column_key, payload in (cells or {}).items():
            if column_key not in self.column_index:
                raise ValueError(f"Unknown analytical column: {column_key}")
            item = next(c for c in self.columns if c["key"] == column_key)
            if item["kind"] == "divider":
                raise ValueError(f"Cannot populate divider column: {column_key}")
            if isinstance(payload, Mapping):
                value = payload.get("value")
                semantic = payload.get("semantic", default_semantic)
                comment = payload.get("comment")
                cell_number_format = payload.get("number_format", number_format)
            else:
                value = payload
                semantic = default_semantic
                comment = None
                cell_number_format = number_format
            if semantic is None:
                semantic = self._infer_semantic(value)
            self._write_numeric_cell(
                row=row,
                column_key=column_key,
                value=value,
                semantic=str(semantic),
                role=role,
                comment=comment,
                number_format=cell_number_format,
            )
            manifest_cells[column_key] = str(semantic)

        self.builder._record_row(
            self.ws.title,
            row,
            role,
            key,
            manifest_cells,
            unit_optional=unit_optional,
            group_output=group_output,
            heading_reason=heading_reason,
            source_series=bool(source_comment),
            supporting_driver=supporting_driver,
        )
        return row

    def set_numeric_cell(
        self,
        row_key: str,
        column_key: str,
        value: Any,
        *,
        semantic: str | None = None,
        comment: str | None = None,
        number_format: str | None = None,
    ) -> None:
        if row_key not in self.row_keys:
            raise ValueError(f"Unknown row key: {row_key}")
        if self.columns[self.column_index[column_key]-7]["kind"] == "divider":
            raise ValueError(f"Cannot populate divider column: {column_key}")
        role = self.builder._row_role(self.ws.title, self.row_keys[row_key])
        semantic = semantic or self._infer_semantic(value)
        self._write_numeric_cell(
            row=self.row_keys[row_key],
            column_key=column_key,
            value=value,
            semantic=semantic,
            role=role,
            comment=comment,
            number_format=number_format,
        )
        self.builder._update_manifest_cell(self.ws.title, self.row_keys[row_key], column_key, semantic)

    def _infer_semantic(self, value: Any) -> str:
        if isinstance(value, str) and value.startswith("="):
            return "link" if DIRECT_LINK_RE.fullmatch(value) else "formula"
        raise ValueError("Hardcoded numerical/text model cells require explicit semantic='input' or 'source'")

    def _apply_row_role(self, row: int, role: str, *, label: str, unit: str, show_marker: bool) -> None:
        b = self.builder
        src = b.exemplar_ws
        exemplar_row = b.exemplars.row_by_role[role]
        label_col = {"level1": 3, "level2": 4, "level3": 5, "level4": 5, "detail": 5}[role]
        marker_col = {"level1": 2, "level2": 3, "level3": 4}.get(role)

        # Copy row architecture from the corresponding exemplar row.
        for col_idx in range(1, self.active_end_col + 1):
            if col_idx <= 6:
                src_col = col_idx
            else:
                column_spec = self.columns[col_idx - 7]
                src_col = b.exemplars.divider_col if column_spec["kind"] == "divider" else b.exemplars.numeric_col
            _copy_style(src.cell(exemplar_row, src_col), self.ws.cell(row, col_idx))
            self.ws.cell(row, col_idx).value = None
            self.ws.cell(row, col_idx).comment = None

        if show_marker and marker_col:
            self.ws.cell(row, marker_col).value = "x"
        self.ws.cell(row, label_col).value = label
        if unit:
            self.ws.cell(row, 6).value = unit
        source_height = src.row_dimensions[exemplar_row].height
        if source_height is not None:
            self.ws.row_dimensions[row].height = source_height

    def _write_numeric_cell(
        self,
        *,
        row: int,
        column_key: str,
        value: Any,
        semantic: str,
        role: str,
        comment: str | None,
        number_format: str | None,
    ) -> None:
        if semantic not in {"input", "source", "link", "formula", "rate", "decimal"}:
            raise ValueError(f"Unsupported semantic role: {semantic}")
        col_idx = self.column_index[column_key]
        cell = self.ws.cell(row, col_idx)
        src = self.builder.exemplar_ws
        semantic_row = self.builder.exemplars.row_by_role[semantic]
        semantic_src = src.cell(semantic_row, self.builder.exemplars.numeric_col)

        if role == "detail":
            _copy_style(semantic_src, cell)
        else:
            # Summary outputs retain emphasis on group headers or sequential financial subtotal rows.
            # Inputs/source hardcodes belong beneath the header, not inside its band.
            if semantic in {"input", "source"}:
                raise ValueError("Hierarchy outputs must be formulas or links; put hardcodes in detail rows")
            if role == "level4":
                _copy_style(semantic_src, cell)
            # Keep semantic colour (including green direct links) with header boldness.
            font = copy.copy(src.cell(self.builder.exemplars.row_by_role[role], self.builder.exemplars.numeric_col).font) if role != "level4" else copy.copy(semantic_src.font)
            font.color = copy.copy(semantic_src.font.color)
            font.bold = True
            cell.font = font
            cell.alignment = copy.copy(semantic_src.alignment)
            cell.protection = copy.copy(semantic_src.protection)
            cell.number_format = semantic_src.number_format

        if number_format:
            cell.number_format = number_format
        cell.value = value
        cell.comment = Comment(str(comment), "OpenAI") if comment else None

        if semantic in {"input", "source"} and isinstance(value, (int, float)) and not isinstance(value, bool):
            shared = self.ws.cell(row, 5).comment
            if not comment and not (semantic == "source" and shared and shared.text.startswith("Same-source series:")):
                raise ValueError(f"{self.ws.title}!{cell.coordinate}: numeric {semantic} cells require a source/assumption comment")
        if semantic in {"formula", "rate", "decimal", "link"}:
            if not (isinstance(value, str) and value.startswith("=")):
                raise ValueError(f"{self.ws.title}!{cell.coordinate}: semantic {semantic} requires an Excel formula")
            if semantic == "link" and not DIRECT_LINK_RE.fullmatch(value):
                raise ValueError(f"{self.ws.title}!{cell.coordinate}: semantic link must be a direct cross-sheet reference")


class TemplateWorkbookBuilder:
    """Create a workbook by cloning and adapting the bundled template."""

    def __init__(self, template_path: Path | str = DEFAULT_TEMPLATE) -> None:
        self.template_path = Path(template_path)
        if not self.template_path.exists():
            raise FileNotFoundError(self.template_path)
        self.template_sha256 = file_sha256(self.template_path)
        self.wb = load_workbook(self.template_path)
        self.original_sheet_names = list(self.wb.sheetnames)
        self._template_sheet_map: dict[str, str] = {}
        self._reserve_template_sheets()
        self.exemplar_ws = self.wb[self._template_sheet_map["Assumptions"]]
        self.exemplars = self._discover_exemplars(self.exemplar_ws)
        self.created_order: list[str] = []
        self.sheet_manifest: dict[str, dict[str, Any]] = {}

    def _reserve_template_sheets(self) -> None:
        for idx, original_name in enumerate(self.original_sheet_names):
            if original_name == "Overview":
                continue
            ws = self.wb[original_name]
            tmp_name = f"_tpl_{idx:02d}"
            ws.title = tmp_name
            self._template_sheet_map[original_name] = tmp_name
        self._template_sheet_map["Overview"] = "Overview"

    def _discover_exemplars(self, ws) -> ExemplarMap:
        marker_cells: dict[str, str] = {}
        row_by_role: dict[str, int] = {}
        for role, marker in ROW_MARKERS.items():
            cell = _find_cell_containing(ws, marker)
            marker_cells[role] = cell.coordinate
            row_by_role[role] = cell.row
        # Structural detail row uses the same source row as hardcoded source data.
        row_by_role["detail"] = row_by_role["source"]
        return ExemplarMap(
            source_sheet=ws.title,
            marker_cells=marker_cells,
            row_by_role=row_by_role,
            numeric_col=7,
            header_cell=_find_cell_containing(ws, "Projected / case 1").coordinate,
            dimension_header_cell=_find_cell_containing(ws, "YYYYA").coordinate,
            divider_col=16,
        )

    def _copy_sheet_with_features(self, source_ws, title: str):
        target = self.wb.copy_worksheet(source_ws)
        target.title = _safe_sheet_name(title)
        # openpyxl's worksheet copier does not guarantee all functional objects.
        target.data_validations = copy.deepcopy(source_ws.data_validations)
        target.conditional_formatting = copy.deepcopy(source_ws.conditional_formatting)
        target.auto_filter = copy.copy(source_ws.auto_filter)
        target.print_options = copy.copy(source_ws.print_options)
        target.sheet_properties = copy.copy(source_ws.sheet_properties)
        target.page_margins = copy.copy(source_ws.page_margins)
        target.page_setup = copy.copy(source_ws.page_setup)
        target.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
        target.sheet_view.zoomScale = source_ws.sheet_view.zoomScale
        target.freeze_panes = source_ws.freeze_panes
        return target

    def create_group(self, kind: str, title: str, description: str) -> None:
        if kind not in GROUP_EXEMPLARS:
            raise ValueError(f"Unknown group kind: {kind}")
        title = _safe_sheet_name(title)
        if not title.endswith(">"):
            raise ValueError("Functional separator titles must end in > or >>")
        source = self.wb[self._template_sheet_map[GROUP_EXEMPLARS[kind]]]
        ws = self._copy_sheet_with_features(source, title)
        ws["B2"] = title
        ws["B4"] = description
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = source.sheet_view.zoomScale or 90
        self.created_order.append(title)
        self.sheet_manifest[title] = {"type": "separator", "kind": kind, "description": description}

    def create_model_sheet(
        self,
        *,
        kind: str,
        name: str,
        title: str,
        columns: Sequence[Mapping[str, Any] | str],
        unit_note: str,
        freeze_before: str | None = None,
        case_selector: Mapping[str, Any] | None = None,
        purpose: str = "",
        hierarchy_mode: str = "output_first",
    ) -> ModelSheet:
        if kind not in MODEL_EXEMPLARS:
            raise ValueError(f"Unknown model sheet kind: {kind}")
        if hierarchy_mode not in HIERARCHY_MODES:
            raise ValueError(f"Unknown hierarchy_mode: {hierarchy_mode!r}")
        normalized = _normalize_columns(columns)
        source = self.wb[self._template_sheet_map[MODEL_EXEMPLARS[kind]]]
        ws = self._copy_sheet_with_features(source, name)
        ws["B2"] = title
        if ws.max_row >= 9:
            ws.delete_rows(9, ws.max_row - 8)
        model_sheet = ModelSheet(
            builder=self,
            ws=ws,
            kind=kind,
            columns=normalized,
            unit_note=unit_note,
            freeze_before=freeze_before,
            case_selector=case_selector,
        )
        self.created_order.append(ws.title)
        self.sheet_manifest[ws.title] = {
            "type": "model",
            "kind": kind,
            "purpose": purpose,
            "hierarchy_mode": hierarchy_mode,
            "numeric_start_col": 7,
            "active_end_col": model_sheet.active_end_col,
            "unit_col": 6,
            "dimension_row": 8,
            "header_row": 7,
            "data_start_row": 9,
            "freeze_panes": ws.freeze_panes,
            "columns": normalized,
            "rows": [],
        }
        return model_sheet

    def create_qa_sheet(self, *, name: str = "QA", project_title: str = "Model", purpose: str = "Validation evidence"):
        source = self.wb[self._template_sheet_map["QA"]]
        ws = self._copy_sheet_with_features(source, name)
        ws["B2"] = f"{project_title} - QA and validation log"
        generic = {
            6: ("Q01", "Calculation", "Independent baseline and reconciliation checks"),
            7: ("Q02", "Sensitivity", "Material driver increase: direction and magnitude"),
            8: ("Q03", "Sensitivity", "Material driver decrease: direction and magnitude"),
            9: ("Q04", "Scenario", "Scenario or case switching, if applicable"),
            10: ("Q05", "Formatting", "Template provenance, architecture and visual fidelity"),
            11: ("Q06", "Restoration", "Baseline inputs restored and workbook recalculated"),
        }
        for row, (qid, category, description) in generic.items():
            ws.cell(row, 2).value = qid
            ws.cell(row, 3).value = category
            ws.cell(row, 4).value = description
            ws.cell(row, 13).value = "NOT RUN"
        ws.sheet_view.showGridLines = False
        self.created_order.append(ws.title)
        self.sheet_manifest[ws.title] = {"type": "qa", "kind": "validation", "purpose": purpose}
        return ws

    def _record_row(
        self,
        sheet_name: str,
        row: int,
        role: str,
        key: str | None,
        cells: Mapping[str, str],
        *,
        unit_optional: bool = False,
        group_output: bool | None = None,
        heading_reason: str = "",
        source_series: bool = False,
        supporting_driver: bool | None = None,
    ) -> None:
        self.sheet_manifest[sheet_name]["rows"].append(
            {
                "row": row,
                "role": role,
                "key": key,
                "cells": dict(cells),
                "unit_optional": unit_optional,
                "group_output": group_output,
                "heading_reason": heading_reason,
                "source_series": source_series,
                "supporting_driver": supporting_driver,
            }
        )

    def _row_role(self, sheet_name: str, row: int) -> str:
        for item in self.sheet_manifest[sheet_name]["rows"]:
            if item["row"] == row:
                return item["role"]
        raise ValueError(f"Row {row} not registered on {sheet_name}")

    def _update_manifest_cell(self, sheet_name: str, row: int, column_key: str, semantic: str) -> None:
        for item in self.sheet_manifest[sheet_name]["rows"]:
            if item["row"] == row:
                item["cells"][column_key] = semantic
                return
        raise ValueError(f"Row {row} not registered on {sheet_name}")

    def _update_overview(self, overview: Mapping[str, Any]) -> None:
        ws = self.wb["Overview"]
        ws["B2"] = overview.get("title", f"{overview.get('project', 'Project')} - {overview.get('model_name', 'Model')}")
        # Remove template-only notice and all bracketed placeholders.
        for coord in ("B4", "C4"):
            ws[coord].value = None
        values = {
            "C7": overview.get("client", "Not specified"),
            "C8": overview.get("as_of", "Not specified"),
            "C9": overview.get("project", "Not specified"),
            "C10": overview.get("description", "Not specified"),
            "F13": overview.get("currency", "Not specified"),
            "F14": overview.get("units", "Not specified"),
            "F15": overview.get("owner", "Not specified"),
            "F16": overview.get("period_case", "Not applicable"),
            "F17": overview.get("qa_status", "See accompanying QA report"),
        }
        for coord, value in values.items():
            ws[coord] = value

        # Snapshot immutable exemplar styles before replacing the navigation map.
        group_style_by_kind = {"output":14,"input":16,"calculation":18,"validation":20,"source":22}
        group_styles = {kind:copy.copy(ws.cell(r,2)._style) for kind,r in group_style_by_kind.items()}
        detail_style = copy.copy(ws["B15"]._style)
        desc_style = copy.copy(ws["C15"]._style)
        blank_styles = {2:copy.copy(ws["B13"]._style),3:copy.copy(ws["C13"]._style)}
        for row in range(14,max(ws.max_row,23)+1):
            for col in (2,3):
                cell = ws.cell(row,col)
                cell.hyperlink = None
                cell.value = None
                cell.comment = None
                cell._style = copy.copy(blank_styles[col])
        map_start = 14
        required_last = map_start + len(self.created_order) - 1
        for idx,sheet_name in enumerate(self.created_order,start=map_start):
            meta=self.sheet_manifest[sheet_name]
            cell=ws.cell(idx,2)
            cell.value=sheet_name
            cell.hyperlink=Hyperlink(ref=cell.coordinate,location="'"+sheet_name.replace("'","''")+"'!B2",display=sheet_name)
            cell._style=copy.copy(group_styles[meta["kind"]] if meta["type"]=="separator" else detail_style)
            ws.cell(idx,3)._style=copy.copy(desc_style)
            ws.cell(idx,3).value=meta.get("description") or meta.get("purpose") or meta.get("kind", "")
        ws.freeze_panes = "C7"
        ws.sheet_view.showGridLines = False
        ws.print_area = f"A1:F{max(required_last, 23)}"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1

    def _remove_template_sheets(self) -> None:
        for original_name, tmp_name in self._template_sheet_map.items():
            if original_name == "Overview":
                continue
            if tmp_name in self.wb.sheetnames:
                self.wb.remove(self.wb[tmp_name])

    def _assert_no_placeholders(self) -> None:
        for ws in self.wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):
                        if "TEMPLATE ONLY" in cell.value or PLACEHOLDER_RE.search(cell.value):
                            raise ValueError(f"Unresolved template placeholder: {ws.title}!{cell.coordinate}={cell.value!r}")

    def finalize(self, output_path: Path | str, *, overview: Mapping[str, Any], preview: bool = False) -> Path:
        if not self.created_order:
            raise ValueError("No model sheets were created")
        if preview:
            if self.created_order != ["Output sheet"] or self.sheet_manifest["Output sheet"]["kind"] != "output":
                raise ValueError("Preview must contain exactly one Output sheet, no separator or Overview")
            self.wb.remove(self.wb["Overview"])
        else:
            self._update_overview(overview)
        self._remove_template_sheets()
        ordered = ([] if preview else [self.wb["Overview"]]) + [self.wb[name] for name in self.created_order]
        self.wb._sheets = ordered
        # Resolve header declarations after deferred set_numeric_cell calls.
        for name, meta in self.sheet_manifest.items():
            for row in meta.get("rows", []):
                if row["role"].startswith("level"):
                    if row["group_output"] is None:
                        raise ValueError(f"Explicit group_output declaration required for {row['key']}")
                    if row["group_output"] and not row["cells"]:
                        raise ValueError(f"Declared output {row['key']} has no calculations on its designated row")
                    if not row["group_output"] and row["cells"]:
                        raise ValueError(f"Label-only header {row['key']} contains numeric cells")
                    if not row["group_output"] and not row["heading_reason"].strip():
                        raise ValueError(f"Label-only header {row['key']} needs a reason")

            if meta["type"] == "model":
                failures = hierarchy_layout_failures(self.wb[name], meta)
                if failures:
                    raise ValueError("; ".join(failures))

        # Apply dynamic display precision only after all model cells are populated.
        for name, meta in self.sheet_manifest.items():
            if meta["type"] == "model":
                detail_indent = self.exemplar_ws.cell(self.exemplars.row_by_role["detail"], 5).alignment.indent or 0
                apply_supporting_driver_styles(self.wb[name], meta, detail_indent)
                apply_number_display(self.wb[name], meta)

        # Record verifiable provenance and a compact construction manifest.
        manifest = {
            "version": VERSION,
            "preview": preview,
            "template_sha256": self.template_sha256,
            "sheet_order": self.created_order,
            "sheets": self.sheet_manifest,
        }
        _set_custom_property(self.wb, "CFM_TEMPLATE_SHA256", self.template_sha256)
        _set_custom_property(self.wb, "CFM_BUILD_METHOD", "template-inheritance")
        _set_custom_property(self.wb, "CFM_FORMATTING_UTILITY_VERSION", VERSION)
        _set_custom_property(self.wb, "CFM_LAYOUT_MANIFEST", json.dumps(manifest, separators=(",", ":")))

        # Set print areas after rows have been added.
        for name, meta in self.sheet_manifest.items():
            ws = self.wb[name]
            if meta["type"] == "model":
                last_row = max((r["row"] for r in meta["rows"]), default=8)
                ws.print_area = f"A1:{get_column_letter(meta['active_end_col'])}{last_row}"
            elif meta["type"] == "separator":
                ws.print_area = "A1:B4"
            elif meta["type"] == "qa":
                ws.print_area = f"A1:O{ws.max_row}"
                ws.sheet_properties.pageSetUpPr.fitToPage = True
                ws.page_setup.orientation = "landscape"
                ws.page_setup.fitToWidth = 1
                ws.page_setup.fitToHeight = 0

        self.wb.calculation.calcMode = "auto"
        self.wb.calculation.fullCalcOnLoad = True
        self.wb.calculation.forceFullCalc = True
        self._assert_no_placeholders()
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        self.wb.save(output_path)
        return output_path


def _build_from_spec(spec: Mapping[str, Any], output: Path, template: Path, *, preview: bool = False) -> Path:
    builder = TemplateWorkbookBuilder(template)
    groups = spec.get("groups", [])
    if preview:
        candidates = [s for g in groups for s in g.get("sheets", []) if s.get("kind") == "output"]
        if len(candidates) != 1 or sum(len(g.get("sheets", [])) for g in groups) != 1:
            raise ValueError("Preview spec must contain one output worksheet only; do not build the full model")
    for group in groups:
        if not preview:
            builder.create_group(group["kind"], group["title"], group.get("description", ""))
        for sheet_spec in group.get("sheets", []):
            if sheet_spec.get("kind") == "qa":
                builder.create_qa_sheet(
                    name=sheet_spec.get("name", "QA"),
                    project_title=sheet_spec.get("title", spec.get("overview", {}).get("project", "Model")),
                    purpose=sheet_spec.get("purpose", "Validation evidence"),
                )
                continue
            sheet = builder.create_model_sheet(
                kind=sheet_spec["kind"],
                name="Output sheet" if preview else sheet_spec["name"],
                title=("ILLUSTRATIVE PREVIEW - " if preview else "") + sheet_spec["title"],
                columns=sheet_spec["columns"],
                unit_note=sheet_spec.get("unit_note", "Units unless otherwise stated"),
                freeze_before=sheet_spec.get("freeze_before"),
                case_selector=sheet_spec.get("case_selector"),
                purpose=sheet_spec.get("purpose", ""),
                hierarchy_mode=sheet_spec.get("hierarchy_mode", "output_first"),
            )
            for row in sheet_spec.get("rows", []):
                if row.get("role") == "blank":
                    sheet.append_blank(key=row.get("key"), height=row.get("height"))
                else:
                    if row["role"].startswith("level") and "group_output" not in row:
                        raise ValueError("Declare group_output (true/false) on every styled hierarchy row, including sequential financial subtotals; explain label-only headings")
                    sheet.append_row(
                        key=row["key"],
                        role=row["role"],
                        label=row.get("label", ""),
                        unit=row.get("unit", ""),
                        cells=row.get("cells", {}),
                        default_semantic=row.get("default_semantic"),
                        number_format=row.get("number_format"),
                        height=row.get("height"),
                        show_marker=row.get("show_marker", True),
                        unit_optional=row.get("unit_optional", False),
                        group_output=row.get("group_output"),
                        heading_reason=row.get("heading_reason", ""),
                        source_comment=row.get("source_comment"),
                        supporting_driver=row.get("supporting_driver"),
                    )
    return builder.finalize(output, overview=spec.get("overview", {}), preview=preview)


def _example_spec(hierarchy_mode: str = "output_first") -> dict[str, Any]:
    spec = {
        "overview": {
            "project": "Example project",
            "model_name": "Analytical model",
            "description": "Replace with approved model scope",
            "currency": "USD unless noted",
            "units": "millions unless noted",
            "qa_status": "See accompanying QA report",
        },
        "groups": [
            {
                "kind": "output",
                "title": "Key output>>",
                "description": "Executive-facing outputs",
                "sheets": [
                    {
                        "kind": "output",
                        "name": "Summary",
                        "hierarchy_mode": "output_first",
                        "title": "Example project - Summary",
                        "unit_note": "USD millions unless stated",
                        "columns": [
                            {"key": "seg_a", "label": "Segment A", "group": "Analysis"},
                            {"key": "seg_b", "label": "Segment B", "group": "Analysis"},
                            {"key": "total", "label": "Total", "group": "Analysis"},
                        ],
                        "rows": [
                            {"key": "section", "role": "level1", "label": "Total value", "unit": "USD m", "group_output": True, "cells": {"seg_a": "=G10*G11", "seg_b": "=H10*H11", "total": "=SUM(G9:H9)"}},
                            {"key": "units", "role": "detail", "label": "Volume", "unit": "m units", "source_comment": "Illustrative dummy values only; units: m units; status: example", "cells": {"seg_a": {"value": 2, "semantic": "source"}, "seg_b": {"value": 3, "semantic": "source"}, "total": "=SUM(G10:H10)"}},
                            {"key": "price", "role": "detail", "label": "Unit price", "unit": "USD/unit", "supporting_driver": True, "cells": {"seg_a": {"value": 10, "semantic": "input", "comment": "Illustrative dummy assumption; USD/unit"}, "seg_b": {"value": 20, "semantic": "input", "comment": "Illustrative dummy assumption; USD/unit"}, "total": "=I9/I10"}},
                        ],
                    }
                ],
            }
        ],
    }


    if hierarchy_mode == "sequential":
        sheet = spec["groups"][0]["sheets"][0]
        sheet.update({"name": "P&L", "title": "Example project - P&L", "hierarchy_mode": "sequential", "columns": [{"key": "y1", "label": "2026E", "group": "Projected"}]})
        def detail(key, label, value, unit="USD m"):
            payload = value if isinstance(value, str) else {"value": value, "semantic": "source", "comment": "Illustrative dummy value only; units on row"}
            return {"key": key, "role": "detail", "label": label, "unit": unit, "cells": {"y1": payload}}
        def result(key, role, label, formula):
            return {"key": key, "role": role, "label": label, "unit": "USD m", "group_output": True, "cells": {"y1": formula}}
        sheet["rows"] = [
            {"key": "heading", "role": "level1", "label": "Consolidated P&L", "group_output": False, "heading_reason": "Sequential statement scope"},
            detail("revenue", "Revenue", 100),
            detail("cogs", "Cost of goods sold", -30),
            result("gp", "level3", "Gross profit", "=SUM(G10:G11)"),
            detail("gm", "Gross margin", "=G12/G10", "%"),
            detail("labour", "Labour cost", -22),
            detail("rent", "Rent", -15),
            detail("other", "Other operating expenses", -30),
            result("opex", "level3", "Total operating expenses", "=SUM(G14:G16)"),
            result("ebitda", "level2", "EBITDA", "=G12+G17"),
            detail("margin", "EBITDA margin", "=G18/G10", "%"),
        ]
    return spec


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument("--spec", type=Path, help="JSON workbook construction specification")
    parser.add_argument("--output", type=Path, help="Output .xlsx path")
    parser.add_argument("--example-spec", type=Path, help="Write an example JSON specification and exit")
    parser.add_argument("--example-hierarchy-mode", choices=sorted(HIERARCHY_MODES), default="output_first", help="Hierarchy mode for generated example spec")
    parser.add_argument("--preview", action="store_true", help="Create only the illustrative Output sheet for pre-build approval")
    args = parser.parse_args()
    if args.example_spec:
        args.example_spec.parent.mkdir(parents=True, exist_ok=True)
        args.example_spec.write_text(json.dumps(_example_spec(args.example_hierarchy_mode), indent=2), encoding="utf-8")
        return 0
    if not args.spec or not args.output:
        parser.error("--spec and --output are required unless --example-spec is used")
    spec = json.loads(args.spec.read_text(encoding="utf-8"))
    _build_from_spec(spec, args.output, args.template, preview=args.preview)
    print(args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
