#!/usr/bin/env python3
"""Inspect a recalculated xlsx and compare cached outputs in recalculated variants.
Never recalculates files; a PASS is limited to the checks implemented here.
Requires openpyxl. Exit 1 for failures, 0 for no detected failures.
"""
import argparse, json, math, re
from pathlib import Path
from openpyxl import load_workbook

DIRECT = re.compile(r"^=\+?(?:'[^']*(?:''[^']*)*'|[A-Za-z_][A-Za-z0-9_. ]*)!\$?[A-Z]{1,3}\$?\d+$", re.I)
EXTERNAL = re.compile(r"\[[^\]]+\][^!]*!")
ERRORS = {'#REF!','#DIV/0!','#VALUE!','#N/A','#NAME?','#NUM!','#NULL!','#SPILL!','#CALC!','#GETTING_DATA','#BLOCKED!','#CONNECT!','#FIELD!','#UNKNOWN!'}

def color(cell):
    c=cell.font.color
    if c is None or (c.type=='theme' and c.theme==1): return '000000'
    return str(c.rgb)[-6:].upper() if c.type=='rgb' else None

def number(x):
    return isinstance(x,(int,float)) and not isinstance(x,bool) and math.isfinite(x)

def equal(a,b):
    return math.isclose(a,b,rel_tol=1e-12,abs_tol=1e-12) if number(a) and number(b) else a==b

def inspect(path):
    f=load_workbook(path,data_only=False); v=load_workbook(path,data_only=True)
    issues=[]; warnings=[]; formula_count=0
    if not f.sheetnames or f.sheetnames[0]!='Overview': issues.append('Overview must be first')
    sep=[s for s in f if s.title.endswith('>')]
    if not sep: issues.append('No functional separator tabs')
    if f._external_links: issues.append('External workbook links detected')
    if f.calculation and f.calculation.iterate: warnings.append('Iterative calculation enabled; inspect for approved circular logic')
    for s in f:
        if s.sheet_view.showGridLines is not False: warnings.append(f'{s.title}: gridlines not explicitly hidden')
        if s.title.endswith('>'):
            if s.sheet_properties.tabColor is None: issues.append(f'{s.title}: missing separator tab color')
            if not any(c.value is not None for row in s for c in row): warnings.append(f'{s.title}: empty separator (acceptable if intentional)')
        elif s.title!='Overview' and not s.freeze_panes: warnings.append(f'{s.title}: no freeze panes; inspect applicability')
        if s.sheet_state!='visible': warnings.append(f'{s.title}: hidden sheet; document rationale')
        for row in s:
            for c in row:
                x=c.value; a=f'{s.title}!{c.coordinate}'; cv=v[s.title][c.coordinate]
                if c.data_type=='e' or cv.data_type=='e' or (isinstance(cv.value,str) and cv.value in ERRORS): issues.append(f'{a}: error {cv.value!r}')
                if c.data_type=='f':
                    formula_count+=1
                    if s.title.endswith('>'): issues.append(f'{a}: formula on separator')
                    if cv.value is None: issues.append(f'{a}: no cached formula result (or empty-string result; verify)')
                    if isinstance(x,str):
                        if '#REF!' in x or EXTERNAL.search(x): issues.append(f'{a}: broken/external reference')
                        expected='388600' if DIRECT.fullmatch(x) else '000000'
                        if color(c)!=expected: warnings.append(f'{a}: expected formula font #{expected}, got {color(c)}')
                    else: warnings.append(f'{a}: nonstandard formula object; manually inspect')
                    if c.fill.patternType=='solid' and c.fill.fgColor.type=='rgb' and str(c.fill.fgColor.rgb)[-6:].upper()=='FFFFCC': warnings.append(f'{a}: formula styled as editable input')
                elif number(x) and color(c)=='0000FF' and not c.comment:
                    shared=s.cell(c.row,5).comment
                    editable=c.fill.patternType=='solid' and c.fill.fgColor.type=='rgb' and str(c.fill.fgColor.rgb)[-6:].upper()=='FFFFCC'
                    if editable or not (shared and shared.text.startswith('Same-source series:')):
                        warnings.append(f'{a}: blue numeric input/source lacks cell or documented series comment')
                elif number(x) and s.title!='Overview' and color(c) not in ('0000FF',):
                    warnings.append(f'{a}: numeric hardcode not blue; check if structural header or source/assumption')
    return f,v,{'file':str(path),'formula_count':formula_count,'failures':issues,'warnings':warnings}

def populated(w):
    return {(s.title,c.coordinate):c.value for s in w for row in s for c in row if c.value is not None}

def sensitivities(f,v,spec_path):
    spec=json.loads(spec_path.read_text()); results=[]; base=populated(f)
    for test in spec['tests']:
        problems=[]; observed=[]; inputs=[]; vf,vv,scan=inspect(spec_path.parent/test['variant'])
        if scan['failures']: problems.append('Variant structural/cache failures: '+'; '.join(scan['failures']))
        if vf.sheetnames!=f.sheetnames: problems.append('Sheet layout differs')
        allowed={(i['sheet'],i['cell'].upper()) for i in test['inputs']}
        variant=populated(vf)
        for key in set(base)|set(variant):
            if key not in allowed and not equal(base.get(key),variant.get(key)): problems.append(f'Unexpected changed cell {key[0]}!{key[1]}')
        for i in test['inputs']:
            key=(i['sheet'],i['cell'].upper()); old=base.get(key); new=variant.get(key)
            if key[0] not in f.sheetnames or key[0] not in vf.sheetnames: problems.append(f'{key}: missing input sheet'); continue
            cell=f[key[0]][key[1]]; variant_cell=vf[key[0]][key[1]]
            if cell.data_type=='f' or variant_cell.data_type=='f' or old is None or new is None: problems.append(f'{key}: not a populated hardcoded input in both workbooks')
            if color(cell)!='0000FF' or cell.fill.patternType!='solid' or cell.fill.fgColor.type!='rgb' or str(cell.fill.fgColor.rgb)[-6:].upper()!='FFFFCC': problems.append(f'{key}: baseline cell is not styled as an editable assumption')
            if equal(old,new) or not equal(new,i['new']): problems.append(f'{key}: input not changed to specified value')
            inputs.append({'cell':f'{key[0]}!{key[1]}','baseline':old,'changed':new,'expected':i['new']})
        for o in test['outputs']:
            sh,cell=o['sheet'],o['cell']; old=v[sh][cell].value; new=vv[sh][cell].value
            if not number(old) or not number(new): problems.append(f'{sh}!{cell}: nonnumeric/missing cached output'); continue
            delta=new-old; at=o.get('abs_tol',1e-8); rt=o.get('rel_tol',1e-6)
            if 'expected_delta' in o:
                expected=o['expected_delta']; passed=math.isclose(delta,expected,abs_tol=at,rel_tol=rt)
                # Explicitly check expected sign even when tolerance is wide.
                if expected>0: passed=passed and delta>0
                if expected<0: passed=passed and delta<0
            else:
                lo,hi=o['min_delta'],o['max_delta']; expected=[lo,hi]; passed=lo-at<=delta<=hi+at
                if lo>0: passed=passed and delta>0
                if hi<0: passed=passed and delta<0
            if not passed: problems.append(f'{sh}!{cell}: delta {delta} outside expectation {expected}')
            observed.append({'cell':f'{sh}!{cell}','baseline':old,'changed':new,'delta':delta,'expected':expected,'status':'PASS' if passed else 'FAIL'})
        if not test['inputs'] or not test['outputs']: problems.append('Empty input or output test list')
        results.append({'test':test['name'],'status':'FAIL' if problems else 'PASS','inputs':inputs,'outputs':observed,'failures':problems,'variant_warnings':scan['warnings']})
    return results

def main():
    p=argparse.ArgumentParser(description=__doc__); p.add_argument('workbook',type=Path); p.add_argument('--tests',type=Path); args=p.parse_args()
    f,v,report=inspect(args.workbook)
    if args.tests: report['sensitivity_tests']=sensitivities(f,v,args.tests)
    report['scope']='Static and cached-result comparison only; verify recalc freshness, source ties, formula correctness and visual QA independently.'
    print(json.dumps(report,indent=2,default=str))
    return int(bool(report['failures']) or any(t['status']=='FAIL' for t in report.get('sensitivity_tests',[])))
if __name__=='__main__': raise SystemExit(main())
