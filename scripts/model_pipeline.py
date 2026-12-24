#!/usr/bin/env python3
"""Single CLI for canonical blueprint compilation, approval preview, build and QA.
A user approves design in conversation; --confirmed records the operator's assertion,
not approval by the program. No production workbook is built by preview.
"""
from __future__ import annotations
import argparse
import hashlib
import json
import os
import sys
import time
from pathlib import Path
from apply_template_formatting import DEFAULT_TEMPLATE, _build_from_spec, _example_spec, file_sha256
from compile_blueprint import compile_blueprint, verify_revision
from render_optimized import atomic_json
from run_model_qa import main as run_qa, assert_binding, evidence_valid


def digest(obj):
    return hashlib.sha256(json.dumps(obj,sort_keys=True,separators=(',',':'),ensure_ascii=False).encode()).hexdigest()


def load_spec(path): return json.loads(Path(path).read_text())


def qa_arguments(a):
    args=[str(a.output),'--template',str(a.template),'--qa-dir',str(a.qa_dir),'--render-timeout',str(a.render_timeout),'--render-budget',str(a.render_budget)]
    if getattr(a,'cache_dir',None): args+=['--cache-dir',str(a.cache_dir)]
    if getattr(a,'full_render',False): args+=['--full-render']
    if getattr(a,'skip_render',False): args+=['--skip-render']
    if getattr(a,'workers',None): args+=['--workers',a.workers]
    if getattr(a,'tests',None): args+=['--tests',str(a.tests)]
    if getattr(a,'sensitivity_na',None): args+=['--sensitivity-na',a.sensitivity_na]
    return args


def preview(a):
    start=time.monotonic(); spec=load_spec(a.spec); compiled=compile_blueprint(spec,preview=True)
    a.qa_dir.mkdir(parents=True,exist_ok=True)
    _build_from_spec(compiled,a.output,a.template,preview=True)
    atomic_json(a.qa_dir/'preview_receipt.json',{'blueprint_sha256':file_sha256(a.spec),'preview_spec_sha256':digest(compiled['groups']),'template_sha256':file_sha256(a.template),'preview_path':str(a.output.resolve()),'qa_dir':str(a.qa_dir.resolve()),'build_seconds':round(time.monotonic()-start,3)})
    return run_qa(qa_arguments(a)+['--preview'])


def check_approval(a,spec):
    if not a.confirmed: raise ValueError('--confirmed is required only after explicit user approval or authorized routine revision in conversation')
    if a.mode=='routine':
        if not a.previous_workbook: raise ValueError('Routine revision requires --previous-workbook to verify preserved inputs')
        return
    if not a.approved_preview: raise ValueError('New/material build requires --approved-preview pointing to preview_receipt.json')
    rec=load_spec(a.approved_preview); report=load_spec(Path(rec['qa_dir'])/'qa_report.json')
    if report.get('status')!='PREVIEW PASS' or not report.get('preview'): raise ValueError('Preview must be visually signed off before production')
    assert_binding(report,Path(rec['preview_path']),a.template)
    if not evidence_valid(report): raise ValueError('Preview evidence is missing or changed')
    if rec['preview_spec_sha256']!=digest(compile_blueprint(spec,preview=True)['groups']): raise ValueError('Output preview changed: generate and approve revised preview')
    if rec['template_sha256']!=file_sha256(a.template): raise ValueError('Template changed: regenerate preview')
    # Full logic approval is a human gate; digest is specifically of the visible preview.


def build(a):
    start=time.monotonic(); spec=load_spec(a.spec); check_approval(a,spec)
    if a.mode=='material' and not a.previous_workbook: raise ValueError('Material revision requires --previous-workbook for input preservation checks')
    if not a.tests and not a.sensitivity_na: raise ValueError('Provide independent --tests or justified --sensitivity-na')
    if a.tests and a.sensitivity_na: raise ValueError('Provide tests or justified N/A, not both')
    if a.previous_workbook and a.previous_workbook.resolve()==a.output.resolve(): raise ValueError('Never overwrite the prior model; use a distinct output path')
    if a.output.resolve()==a.template.resolve(): raise ValueError('Never overwrite template')
    a.qa_dir.mkdir(parents=True,exist_ok=True)
    compiled=compile_blueprint(spec); compile_seconds=time.monotonic()-start
    pending=a.output.with_name(a.output.stem+'.building.xlsx')
    try:
        _build_from_spec(compiled,pending,a.template)
        preservation=verify_revision(a.previous_workbook,pending,load_spec(a.allow_input_changes) if a.allow_input_changes else []) if a.previous_workbook else None
        os.replace(pending,a.output)
    finally:
        if pending.exists(): pending.unlink()
    atomic_json(a.qa_dir/'build_receipt.json',{'blueprint_sha256':file_sha256(a.spec),'compiled_spec_sha256':digest(compiled),'template_sha256':file_sha256(a.template),'mode':a.mode,'compile_seconds':round(compile_seconds,3),'compile_and_build_seconds':round(time.monotonic()-start,3),'input_preservation':preservation,'previous_workbook_sha256':file_sha256(a.previous_workbook) if a.previous_workbook else None})
    # Save canonical blueprint separately for safe later revisions; never include it in reusable skill.
    atomic_json(a.qa_dir/'canonical_blueprint.json',spec)
    return run_qa(qa_arguments(a))


def main(argv=None):
    p=argparse.ArgumentParser(description=__doc__); sub=p.add_subparsers(dest='command',required=True)
    def common(cmd,*,spec=False):
        if spec: cmd.add_argument('--spec',type=Path,required=True)
        cmd.add_argument('--output',type=Path,required=True,help='Workbook path')
        cmd.add_argument('--qa-dir',type=Path,required=True); cmd.add_argument('--template',type=Path,default=DEFAULT_TEMPLATE)
        cmd.add_argument('--render-timeout',type=float,default=30); cmd.add_argument('--render-budget',type=float,default=90)
    def performance(cmd):
        cmd.add_argument('--cache-dir',type=Path); cmd.add_argument('--full-render',action='store_true'); cmd.add_argument('--skip-render',action='store_true')
    def tests(cmd):
        cmd.add_argument('--tests',type=Path); cmd.add_argument('--sensitivity-na',default=''); cmd.add_argument('--workers',choices=['auto','1','2','3','4'],default='auto')
    e=sub.add_parser('example',help='Write legacy/example specification'); e.add_argument('--output',type=Path,required=True); e.add_argument('--hierarchy-mode',choices=['output_first','sequential'],default='output_first')
    x=sub.add_parser('expand',help='Compile compact blueprint into legacy builder format without building'); x.add_argument('--spec',type=Path,required=True); x.add_argument('--output',type=Path,required=True); x.add_argument('--preview',action='store_true')
    v=sub.add_parser('preview',help='Generate one-tab illustrative preview and automated layout QA'); common(v,spec=True); performance(v)
    b=sub.add_parser('build',help='Generate approved production workbook and checkpointed QA'); common(b,spec=True); performance(b); tests(b)
    b.add_argument('--mode',choices=['new','material','routine'],required=True); b.add_argument('--confirmed',action='store_true'); b.add_argument('--approved-preview',type=Path); b.add_argument('--previous-workbook',type=Path); b.add_argument('--allow-input-changes',type=Path,help='JSON list of explicitly authorized [sheet,row_key,column_key] identifiers')
    q=sub.add_parser('qa',help='Run QA on an already-built workbook'); common(q); performance(q); tests(q); q.add_argument('--preview',action='store_true')
    r=sub.add_parser('resume',help='Resume hash-bound checkpoint without rebuilding'); common(r); r.add_argument('--stage',choices=['render','sensitivity'],default='render'); r.add_argument('--workers',choices=['auto','1','2','3','4'],default='auto')
    s=sub.add_parser('signoff',help='Record actual independent/visual review; no recalc'); common(s); s.add_argument('--visual-review',choices=['pass','fail'],required=True); s.add_argument('--review-note',required=True); s.add_argument('--business-review-note',default='')
    a=p.parse_args(argv)
    if a.command=='example': atomic_json(a.output,_example_spec(a.hierarchy_mode)); return 0
    if a.command=='expand': atomic_json(a.output,compile_blueprint(load_spec(a.spec),preview=a.preview)); return 0
    if a.output.resolve()==a.template.resolve(): raise ValueError('Never overwrite the template')
    if a.command=='preview': return preview(a)
    if a.command=='build': return build(a)
    if a.command=='qa': return run_qa(qa_arguments(a)+(['--preview'] if a.preview else []))
    if a.command=='resume': return run_qa(qa_arguments(a)+['--resume',a.stage])
    if a.command=='signoff': return run_qa(qa_arguments(a)+['--visual-review',a.visual_review,'--review-note',a.review_note,'--business-review-note',a.business_review_note])


if __name__=='__main__':
    try: raise SystemExit(main())
    except (ValueError,KeyError,RuntimeError,FileNotFoundError) as exc:
        print(f'Pipeline error: {exc}',file=sys.stderr); raise SystemExit(1)
