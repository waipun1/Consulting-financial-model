"""Value-dependent number display for model cells; never round stored values.

Base format handles sign, right-parenthesis alignment and exact zero. Native
Excel conditional formatting supplies one decimal for nonzero single-digit
magnitudes, including results that change after recalculation.
"""
from __future__ import annotations

import math
from datetime import date, datetime, time, timedelta
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat, is_date_format
from openpyxl.utils import get_column_letter

FORMATS = {
    'number': ('#,##0_);(#,##0);"-"_);@', '#,##0.0_);(#,##0.0);"-"_);@', '10'),
    'percent': ('0%_);(0%);"-"_);@', '0.0%_);(0.0%);"-"_);@', '0.1'),
}


def display_kind(cell, unit):
    """Determine numeric unit type from the intended row unit or number format."""
    value = cell.value
    if cell.data_type != 'f' and (isinstance(value, bool) or not isinstance(value, (int, float, date, datetime, time, timedelta))):
        return None
    if isinstance(value, (date, datetime, time, timedelta)) or is_date_format(cell.number_format):
        return 'date'
    unit = str(unit or '').strip().lower()
    return 'percent' if '%' in cell.number_format or unit.startswith('%') or unit in {'percent', 'percentage'} else 'number'


def precision_formula(anchor, kind):
    threshold = FORMATS[kind][2]
    return f'AND(ISNUMBER({anchor}),ABS({anchor})<{threshold},{anchor}<>0)'


def expected_runs(meta):
    """Contiguous per-row runs avoid ambiguous relative CF references across ranges."""
    indices = {c['key']: i for i, c in enumerate(meta['columns'], 7)}
    for row in meta.get('rows', []):
        r = int(row['row'])
        cells = sorted((indices[key], kind) for key, kind in row.get('number_kinds', {}).items() if kind in FORMATS)
        i = 0
        while i < len(cells):
            first, kind = cells[i]
            last = first
            i += 1
            while i < len(cells) and cells[i] == (last + 1, kind):
                last = cells[i][0]
                i += 1
            anchor = f'{get_column_letter(first)}{r}'
            end = f'{get_column_letter(last)}{r}'
            yield (anchor if first == last else f'{anchor}:{end}'), kind, precision_formula(anchor, kind)


def apply_number_display(ws, meta):
    indices = {c['key']: i for i, c in enumerate(meta['columns'], 7)}
    for row in meta.get('rows', []):
        r = int(row['row'])
        kinds = {}
        for key in row.get('cells', {}):
            c = ws.cell(r, indices[key])
            kind = display_kind(c, ws.cell(r, 6).value)
            if kind is not None:
                kinds[key] = kind
            if kind in FORMATS:
                c.number_format = FORMATS[kind][0]
        row['number_kinds'] = kinds
    for area, kind, formula in expected_runs(meta):
        fmt = FORMATS[kind][1]
        # Register the actual format code; do not depend on template style IDs.
        fmt_id = 164 + ws.parent._number_formats.add(fmt)
        dxf = DifferentialStyle(numFmt=NumberFormat(numFmtId=fmt_id, formatCode=fmt))
        ws.conditional_formatting.add(area, Rule(type='expression', formula=[formula], dxf=dxf, stopIfTrue=False))


def validate_number_display(ws, meta):
    issues = []
    indices = {c['key']: i for i, c in enumerate(meta['columns'], 7)}
    for row in meta.get('rows', []):
        r = int(row['row'])
        kinds = row.get('number_kinds', {})
        for key in row.get('cells', {}):
            c = ws.cell(r, indices[key])
            kind = kinds.get(key)
            actual_kind = display_kind(c, ws.cell(r, 6).value)
            if kind != actual_kind:
                issues.append(f'{ws.title}!{c.coordinate}: numeric display type differs from declared units/format')
            if kind in FORMATS and c.number_format != FORMATS[kind][0]:
                issues.append(f'{ws.title}!{c.coordinate}: base number format must use aligned parentheses, zero decimals and dash for zero')
    # Check the exact live precision rules, not just cached displayed values.
    rule_map = {str(cf.sqref): ws.conditional_formatting[cf] for cf in ws.conditional_formatting}
    for area, kind, formula in expected_runs(meta):
        rules = rule_map.get(area, [])
        matches = [rule for rule in rules if rule.type == 'expression' and rule.formula == [formula]
                   and rule.dxf is not None and rule.dxf.numFmt is not None
                   and rule.dxf.numFmt.formatCode == FORMATS[kind][1]
                   and all(getattr(rule.dxf, prop) is None for prop in ('font', 'fill', 'alignment', 'border', 'protection'))]
        if len(matches) != 1:
            issues.append(f'{ws.title}!{area}: missing or incorrect dynamic single-digit precision rule')
    return issues


def apply_render_precision(ws, meta):
    """Materialize effective precision in a disposable cached-value render copy only."""
    indices = {c['key']: i for i, c in enumerate(meta['columns'], 7)}
    for row in meta.get('rows', []):
        for key, kind in row.get('number_kinds', {}).items():
            if kind not in FORMATS:
                continue
            cell = ws.cell(int(row['row']), indices[key])
            value = cell.value
            base, decimal, threshold = FORMATS[kind]
            cell.number_format = decimal if isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value) and 0 < abs(value) < float(threshold) else base
    # Remove only the live display rules from the render-only copy: the renderer
    # may not support number-format differential styles. The real file is untouched.
    range_map = {str(cf.sqref): cf for cf in ws.conditional_formatting}
    for area, kind, formula in expected_runs(meta):
        cf = range_map.get(area)
        if cf is None:
            continue
        rules = ws.conditional_formatting[cf]
        rules[:] = [rule for rule in rules if not (rule.type == 'expression' and rule.formula == [formula] and rule.dxf is not None and rule.dxf.numFmt is not None and rule.dxf.numFmt.formatCode == FORMATS[kind][1])]
        if not rules:
            del ws.conditional_formatting[area]
