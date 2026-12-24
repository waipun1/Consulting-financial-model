#!/usr/bin/env python3
"""Compile compact, declarative model blueprints into the existing builder format.
No Excel work is performed here. Legacy builder JSON is accepted unchanged.
"""
from __future__ import annotations
import copy
import json
import re
from pathlib import Path
from typing import Any
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from apply_template_formatting import _normalize_columns, _safe_sheet_name

SCHEMA = Path(__file__).resolve().parents[1] / 'references' / 'spec-schema.json'
TOKEN = re.compile(r'\$\{([A-Za-z_][A-Za-z0-9_.]*)\}')
REF = re.compile(r'@\{([^{}]+)\}')


def validate_schema(spec):
    try:
        from jsonschema import Draft202012Validator
    except ImportError as exc:
        raise RuntimeError('Install jsonschema to validate model blueprints') from exc
    schema = json.loads(SCHEMA.read_text())
    errors = sorted(Draft202012Validator(schema).iter_errors(spec), key=lambda e: str(e.path))
    if errors:
        e=errors[0]
        raise ValueError(f"Blueprint {'.'.join(map(str,e.path)) or '<root>'}: {e.message}")


def substitute(obj: Any, context: dict) -> Any:
    def lookup(key):
        value=context
        for part in key.split('.'):
            if not isinstance(value,dict) or part not in value:
                raise ValueError(f'Unknown blueprint parameter {key!r}')
            value=value[part]
        return value
    if isinstance(obj,str):
        m=TOKEN.fullmatch(obj)
        if m:
            return copy.deepcopy(lookup(m.group(1)))
        return TOKEN.sub(lambda m: str(lookup(m.group(1))),obj)
    if isinstance(obj,list):
        return [substitute(x,context) for x in obj]
    if isinstance(obj,dict):
        return {str(substitute(k,context)):substitute(v,context) for k,v in obj.items()}
    return obj


def expand_items(items, schedules, context):
    """Expand repeat blocks at sheet or row level, allowing nested repeats."""
    for item in items:
        if '$repeat' not in item:
            # Defer row repeat/template interpolation to its own scope.
            raw={k:v for k,v in item.items() if k!='rows'}
            result=substitute(raw,context)
            if 'rows' in item:
                result['rows']=list(expand_items(item['rows'],schedules,context))
            yield result
            continue
        block=item['$repeat']
        if set(item)!={'$repeat'}:
            raise ValueError('Repeat block must be the sole property')
        for key in ('var','over'):
            if key not in block: raise ValueError(f'Repeat block missing {key}')
        var=block['var']
        if var in context: raise ValueError(f'Repeat parameter {var!r} shadows an existing parameter')
        values=substitute(block['over'],context)
        if not isinstance(values,list) or not values: raise ValueError('Repeat over must resolve to a nonempty list')
        if ('items' in block)==('schedule' in block): raise ValueError('Repeat requires exactly one of items or schedule')
        body=block.get('items') if 'items' in block else schedules[block['schedule']]
        for value in values:
            yield from expand_items(body,schedules,{**context,var:value})


def series_cells(row, columns, *, preview=False):
    active=[str(c['key']) for c in columns if c['kind']!='divider']
    p='preview_' if preview else ''
    # Explicit cells override series only when intentionally provided.
    series=row.get(p+'series')
    cells=copy.deepcopy(row.get(p+'cells',{}))
    if series is not None:
        if isinstance(series,list):
            if len(series)!=len(active): raise ValueError(f"{row['key']}: series length {len(series)} != {len(active)}")
            series=dict(zip(active,series))
        if not isinstance(series,dict): raise ValueError(f"{row['key']}: series must be an array or column-key mapping")
        overlap=set(cells)&set(series)
        if overlap: raise ValueError(f"{row['key']}: series/cells overlap {sorted(overlap)}")
        cells={**series,**cells}
    formula=row.get(p+'formula')
    if formula is not None:
        if cells: raise ValueError(f"{row['key']}: formula conflicts with explicit cells/series")
        cells={k:formula for k in active}
    default_semantic=row.get(p+'semantic',row.get('default_semantic'))
    common_comment=row.get(p+'input_comment',row.get('input_comment'))
    if preview and not (p+'cells' in row or p+'series' in row or p+'formula' in row):
        # Safe reuse of literal inputs and local formulas from the output sheet.
        return series_cells(row,columns,preview=False)
    result={}
    for key,value in cells.items():
        if key not in active: raise ValueError(f"{row['key']}: unknown/divider column {key!r}")
        if isinstance(value,dict):
            payload=copy.deepcopy(value)
            if 'value' not in payload: raise ValueError(f"{row['key']}/{key}: missing value")
        else: payload={'value':value}
        if default_semantic and 'semantic' not in payload: payload['semantic']=default_semantic
        if common_comment and payload.get('semantic')=='input' and 'comment' not in payload: payload['comment']=common_comment
        if len(payload)==1: result[key]=payload['value']
        else: result[key]=payload
    return result


def _resolve_reference(text, sheet_name, column, coordinates, *, preview=False):
    def replacement(match):
        parts=match.group(1).split('|')
        if len(parts)>3 or not parts[0]: raise ValueError(f'Invalid formula reference {match.group(0)}')
        row=parts[0]; target=parts[1] if len(parts)>1 and parts[1] else sheet_name
        col=parts[2] if len(parts)>2 and parts[2] else column
        try: coord=coordinates[target][row][col]
        except KeyError as exc: raise ValueError(f'Unknown reference {target}/{row}/{col} in {sheet_name}') from exc
        if target==sheet_name: return coord
        if preview: raise ValueError(f'Preview formula links to {target}; supply preview_series or local preview_formula')
        return "'"+target.replace("'","''")+"'!"+coord
    return REF.sub(replacement,text)


def compile_blueprint(spec, *, preview=False):
    validate_schema(spec)
    context=spec.get('parameters',{}); schedules=spec.get('schedules',{})
    groups=[]
    for raw_group in spec['groups']:
        if preview and raw_group['kind']!='output': continue
        group=substitute({k:v for k,v in raw_group.items() if k!='sheets'},context)
        # For previews, expand definitions but never instantiate a production workbook.
        group['sheets']=list(expand_items(raw_group['sheets'],schedules,context))
        groups.append(group)
    if preview:
        outputs=[(g,s) for g in groups for s in g['sheets'] if s.get('kind')=='output']
        if len(outputs)!=1: raise ValueError('Preview requires exactly one canonical output sheet')
        g,s=outputs[0]; groups=[{**g,'sheets':[s]}]
    validate_schema({'groups':groups})
    coordinates={}
    sheet_names=set()
    for g in groups:
        for sheet in g['sheets']:
            name=sheet.get('name','QA')
            if _safe_sheet_name(name)!=name: raise ValueError(f'Use a valid Excel sheet name (max 31 characters): {name!r}')
            if name.casefold() in sheet_names: raise ValueError(f'Duplicate sheet name {name!r}')
            sheet_names.add(name.casefold())
            coordinates[name]={}
            if sheet['kind']=='qa': continue
            sheet['columns']=_normalize_columns(sheet['columns'])
            cols=sheet['columns']
            for idx,row in enumerate(sheet.get('rows',[]),9):
                key=row['key']
                if key in coordinates[name]: raise ValueError(f'{name}: duplicate row key {key}')
                coordinates[name][key]={c['key']:get_column_letter(n)+str(idx) for n,c in enumerate(cols,7) if c['kind']!='divider'}
    for g in groups:
        for sheet in g['sheets']:
            name=sheet.get('name','QA')
            if sheet['kind']=='qa': continue
            for row in sheet.get('rows',[]):
                cells=series_cells(row,sheet['columns'],preview=preview)
                for key,payload in list(cells.items()):
                    val=payload.get('value') if isinstance(payload,dict) else payload
                    if isinstance(val,str) and val.startswith('='):
                        val=_resolve_reference(val,name,key,coordinates,preview=preview)
                        if preview:
                            # No cross-sheet formula references in the single-tab preview.
                            from openpyxl.formula.tokenizer import Tokenizer
                            for t in Tokenizer(val).items:
                                if t.type=='OPERAND' and t.subtype=='RANGE' and '!' in t.value:
                                    raise ValueError(f"{name}/{row['key']}: preview needs illustrative values or local formulas")
                        if isinstance(payload,dict): payload['value']=val
                        else: cells[key]=val
                row['cells']=cells
                if preview and row.get('preview_semantic'):
                    row['default_semantic']=row['preview_semantic']
                if preview and 'preview_source_comment' in row:
                    row['source_comment']=row['preview_source_comment']
                for k in list(row):
                    if k.startswith('preview_') or k in ('series','formula','input_comment'): row.pop(k)
    return {'overview':substitute(spec.get('overview',{}),context),'groups':groups}


def input_snapshot(path):
    """Stable identities from workbook manifest, independent of physical row/column changes."""
    wb=load_workbook(path,data_only=False)
    props={p.name:p.value for p in wb.custom_doc_props}
    if 'CFM_LAYOUT_MANIFEST' not in props: raise ValueError(f'{path}: no layout manifest; audit manually before revision')
    m=json.loads(props['CFM_LAYOUT_MANIFEST']); values={}
    for name,meta in m['sheets'].items():
        if meta.get('type')!='model': continue
        cols={c['key']:i for i,c in enumerate(meta['columns'],meta['numeric_start_col']) if c['kind']!='divider'}
        for row in meta['rows']:
            for col,semantic in row.get('cells',{}).items():
                if semantic not in ('input','source'): continue
                cell=wb[name].cell(row['row'],cols[col]); ident=(name,row['key'],col)
                shared=wb[name].cell(row['row'],5).comment if row.get('source_series') else None
                values[ident]=(semantic,cell.value,cell.comment.text if cell.comment else shared.text if shared else None)
    return values


def verify_revision(previous, candidate, allowed=()):
    before=input_snapshot(previous); after=input_snapshot(candidate)
    allowed={tuple(x) for x in allowed}
    if any(len(x)!=3 for x in allowed): raise ValueError('Allowed changes require [sheet,row_key,column_key]')
    changed=[k for k,v in before.items() if after.get(k)!=v]
    unexpected=[k for k in changed if k not in allowed]
    if unexpected: raise ValueError(f'{len(unexpected)} unapproved input/source changes or removals: {unexpected[:8]}')
    return {'preserved':len(before)-len(changed),'approved_changes':len(changed),'new':len(after.keys()-before.keys())}
