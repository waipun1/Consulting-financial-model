#!/usr/bin/env python3
"""Staged, resumable QA with exact-hash evidence, isolated sensitivity copies,
bounded rendering and explicit independent business/visual sign-off.
Exit codes: 0 PASS/PREVIEW PASS, 1 FAIL, 2 UNVERIFIED (including review pending).
"""
from __future__ import annotations
import argparse
import concurrent.futures as cf
import json
import multiprocessing as mp
import os
import time
from pathlib import Path
from openpyxl import load_workbook
from apply_template_formatting import DEFAULT_TEMPLATE,file_sha256
from audit_model import inspect,sensitivities
from recalculate_preserving_layout import recalculate_preserving_layout
from validate_formatting import validate_workbook,render_comparison
from render_optimized import atomic_json,good_image,renderer_id

VERSION='4.0'


def tool_hash():
    import hashlib
    files=('run_model_qa.py','audit_model.py','apply_template_formatting.py','recalculate_preserving_layout.py','validate_formatting.py','number_display.py','render_optimized.py')
    return hashlib.sha256(b''.join(Path(__file__).with_name(p).read_bytes() for p in files)).hexdigest()


def memory_available():
    """Conservative available RAM, including Linux cgroup caps; unknown => serial."""
    try:
        import psutil
        available=psutil.virtual_memory().available
        for cap,current in [('/sys/fs/cgroup/memory.max','/sys/fs/cgroup/memory.current'),('/sys/fs/cgroup/memory/memory.limit_in_bytes','/sys/fs/cgroup/memory/memory.usage_in_bytes')]:
            if Path(cap).exists() and Path(current).exists():
                limit=Path(cap).read_text().strip()
                if limit!='max': available=min(available,max(0,int(limit)-int(Path(current).read_text().strip())))
        return available
    except Exception: return 0


def worker_count(requested,count,workbook):
    # Default conservative auto: at most two independent engine processes.
    # Large/unknown-memory workbooks stay serial; explicit workers still respect capacity.
    # Engine startup dominates small workloads; explicit requests can still use parallel.
    if requested=='auto' and (count<8 or Path(workbook).stat().st_size<256*1024): return 1
    cpus=os.cpu_count() or 1
    try: cpus=min(cpus,len(os.sched_getaffinity(0)))
    except AttributeError: pass
    # 1 GiB per engine worker plus 0.5 GiB headroom; compressed xlsx size adds a conservative allowance.
    per_worker=max(1024*2**20,Path(workbook).stat().st_size*80)
    safe=max(1,(memory_available()-512*2**20)//per_worker)
    return max(1,min(count,cpus,2 if requested=='auto' else int(requested),safe,4))


def _variant_job(workbook, variant, test, engine):
    started=time.monotonic(); w=load_workbook(workbook)
    seen=set()
    for item in test['inputs']:
        key=(item['sheet'],item['cell'].upper())
        if key in seen: raise ValueError(f'Duplicate sensitivity input {key}')
        seen.add(key); cell=w[key[0]][key[1]]
        if cell.data_type=='f' or cell.value is None: raise ValueError(f'Sensitivity input {key} is not a populated hardcode')
        cell.value=item['new']
    w.save(variant); w.close()
    recalculate_preserving_layout(variant,engine=engine)
    return round(time.monotonic()-started,3)


def generate_variants(workbook, tests_path, qa_dir, engine, requested='auto'):
    spec=json.loads(Path(tests_path).read_text())
    if not spec.get('tests'): raise ValueError('A sensitivity test specification must contain nonempty tests')
    variant_dir=qa_dir/'variants'; variant_dir.mkdir(parents=True,exist_ok=True)
    binding={'workbook_sha256':file_sha256(workbook),'tests_sha256':file_sha256(tests_path),'engine':engine,'tool_sha256':tool_hash()}
    state_path=variant_dir/'checkpoint.json'; state={**binding,'completed':{},'attempts':[]}
    if state_path.exists():
        old=json.loads(state_path.read_text())
        if all(old.get(k)==v for k,v in binding.items()): state=old
    jobs=[]
    for idx,test in enumerate(spec['tests'],1):
        if not test.get('inputs') or not test.get('outputs'): raise ValueError('Sensitivity tests need nonempty inputs and outputs')
        variant=variant_dir/f'test_{idx:03d}.xlsx'; test['variant']=str(variant.relative_to(qa_dir)); key=str(idx)
        prior=state['completed'].get(key,{})
        if variant.is_file() and prior.get('sha256')==file_sha256(variant): continue
        jobs.append((key,variant,test))
    def mark(job,elapsed):
        key,path,_=job; state['completed'][key]={'sha256':file_sha256(path),'seconds':elapsed}; atomic_json(state_path,state)
    workers=worker_count(requested,len(jobs),workbook); fallback=None
    if workers>1:
        try:
            # Spawn: do not fork an initialized calculation engine. Each variant is an independent file.
            with cf.ProcessPoolExecutor(max_workers=workers,mp_context=mp.get_context('spawn')) as pool:
                futures={pool.submit(_variant_job,workbook,variant,test,engine):(key,variant,test) for key,variant,test in jobs}
                for future in cf.as_completed(futures): mark(futures[future],future.result())
        except Exception as exc:
            fallback=str(exc); state['attempts'].append({'parallel_fallback':fallback}); atomic_json(state_path,state)
    for job in jobs:
        if job[0] in state['completed'] and job[1].is_file() and state['completed'][job[0]]['sha256']==file_sha256(job[1]): continue
        mark(job,_variant_job(workbook,job[1],job[2],engine))
    path=qa_dir/'sensitivity_spec.json'; atomic_json(path,spec)
    return path,{'workers':workers,'requested_workers':requested,'fallback':fallback,'variants_recalculated':len(jobs),'variants_reused':len(spec['tests'])-len(jobs),'variant_timings':state['completed']}


def save_report(path,report,quiet=False):
    atomic_json(path,report)
    if not quiet:
        print(json.dumps({k:report.get(k) for k in ('status','workbook','failures','visual_status','stage','timings_seconds')},indent=2),flush=True)
        print(f'Report: {path}',flush=True)
    return 1 if report['status']=='FAIL' else (0 if report['status'] in {'PASS','PREVIEW PASS'} else 2)


def assert_binding(report,model,template):
    if report.get('workbook_sha256')!=file_sha256(model) or report.get('template_sha256')!=file_sha256(template):
        raise ValueError('Workbook/template changed after QA; run initial QA again')
    if report.get('tool_sha256')!=tool_hash(): raise ValueError('QA implementation changed; run initial QA again')
    if report.get('tests_path'):
        path=Path(report['tests_path'])
        if not path.exists() or file_sha256(path)!=report.get('tests_sha256'): raise ValueError('Sensitivity specification changed/missing; run initial QA again')


def evidence_valid(report):
    evidence=report.get('render',{}); hashes=evidence.get('image_sha256',{})
    images=evidence.get('target_pages',[])+evidence.get('template_pages',[])
    return bool(images and evidence.get('target_pages') and evidence.get('template_pages') and evidence.get('workbook_sha256')==report['workbook_sha256'] and evidence.get('template_sha256')==report['template_sha256'] and evidence.get('renderer_id')==renderer_id() and all(good_image(x) and hashes.get(x)==file_sha256(x) for x in images))


def run_render(report,model,template,qa,path,timeout,budget):
    assert_binding(report,model,template)
    # Restore only render-related state. Numerical/formatting evidence is immutable.
    if not all(s in report['completed_stages'] for s in ('baseline','formatting','calculation','sensitivity')):
        raise ValueError('Numerical QA not checkpointed; rerun initial QA')
    report['visual_status']='UNVERIFIED'; report.pop('visual_review_note',None); report.pop('business_review_note',None); report.pop('render',None); report.pop('render_error',None)
    report['completed_stages']=[s for s in report['completed_stages'] if s!='render']
    report['stage']='render'; report['status']='FAIL' if report['failures'] else 'UNVERIFIED'; save_report(path,report,quiet=True)
    start=time.monotonic()
    try:
        report['render']=render_comparison(model,template,qa/'rendered',full_render=report['full_render'],cache_dir=Path(report['cache_dir']) if report['cache_dir'] else None,timeout=timeout,budget=budget)
        if not evidence_valid(report): raise RuntimeError('Render evidence did not pass hash/image validation')
        report['completed_stages'].append('render')
    except Exception as exc:
        report['render_error']=str(exc); report.pop('render',None)
    report['timings_seconds']['render']=round(time.monotonic()-start,3); report['stage']='review_pending' if 'render' in report['completed_stages'] else 'render_pending'
    report['status']='FAIL' if report['failures'] else 'UNVERIFIED'
    return save_report(path,report)


def main(argv=None):
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('workbook',type=Path); p.add_argument('--template',type=Path,default=DEFAULT_TEMPLATE)
    p.add_argument('--qa-dir','--render-dir',dest='qa_dir',type=Path,required=True)
    p.add_argument('--tests',type=Path); p.add_argument('--sensitivity-na',default='')
    p.add_argument('--engine',choices=['artifact_tool','libreoffice'],default='artifact_tool')
    p.add_argument('--workers',choices=['auto','1','2','3','4'],default='auto',help='Bounded isolated sensitivity workers; conservative memory gate')
    p.add_argument('--full-render',action='store_true',help='Tile all functional sheets')
    p.add_argument('--cache-dir',type=Path); p.add_argument('--render-timeout',type=float,default=30); p.add_argument('--render-budget',type=float,default=90)
    p.add_argument('--resume',choices=['render','sensitivity'],help='Reuse hash-bound completed stages; resume failed stage')
    p.add_argument('--skip-render',action='store_true',help='Checkpoint numerical QA only; never final PASS')
    p.add_argument('--visual-review',choices=['pass','fail']); p.add_argument('--review-note',default=''); p.add_argument('--business-review-note',default='')
    p.add_argument('--preview',action='store_true'); args=p.parse_args(argv)
    if args.render_timeout<=0 or args.render_budget<=0: p.error('--render-timeout must be positive')
    if args.tests and args.sensitivity_na: p.error('Choose tests or justified sensitivity N/A, not both')
    model=args.workbook.resolve(); qa=args.qa_dir.resolve(); qa.mkdir(parents=True,exist_ok=True); path=qa/'qa_report.json'; template=args.template.resolve()
    if args.resume or args.visual_review:
        if not path.exists(): raise ValueError('Run initial QA before resume or sign-off')
        report=json.loads(path.read_text()); assert_binding(report,model,template)
        if args.visual_review:
            if args.visual_review=='pass' and (not args.review_note.strip() or not evidence_valid(report) or 'render' not in report['completed_stages']): raise ValueError('Visual PASS requires inspected, complete, hash-bound evidence and reviewer note')
            report['visual_status']=args.visual_review.upper(); report['visual_review_note']=args.review_note; report['business_review_note']=args.business_review_note
            if args.visual_review=='fail' and 'Material visual deviation identified' not in report['failures']: report['failures'].append('Material visual deviation identified')
            complete=all(x in report['completed_stages'] for x in ('baseline','formatting','calculation','sensitivity','render'))
            report['status']='FAIL' if report['failures'] else ('PREVIEW PASS' if complete and report['preview'] and args.visual_review=='pass' else ('PASS' if complete and args.visual_review=='pass' and args.business_review_note.strip() and report['sensitivity_status'] in {'PASS','N/A'} else 'UNVERIFIED'))
            report['stage']='signed_off' if report['status'] in {'PASS','PREVIEW PASS'} else 'review_pending'; return save_report(path,report)
        if args.resume=='render': return run_render(report,model,template,qa,path,args.render_timeout,args.render_budget)
        if not all(s in report['completed_stages'] for s in ('baseline','formatting','calculation')): raise ValueError('Earlier numerical stages incomplete; rerun initial QA')
        if 'sensitivity' in report['completed_stages'] and report['sensitivity_status'] in {'PASS','N/A'}: raise ValueError('Sensitivity already complete; resume render instead')
        report['failures']=[x for x in report['failures'] if not x.startswith('Sensitivity execution failed:') and x!='One or more sensitivity tests failed']
        report['completed_stages']=[s for s in report['completed_stages'] if s not in ('sensitivity','render')]
        report['visual_status']='UNVERIFIED'; report.pop('render',None); report.pop('render_error',None); report.pop('visual_review_note',None); report.pop('business_review_note',None)
        f,v,_=inspect(model)
    else:
        report={'qa_version':VERSION,'workbook':str(model),'template_sha256':file_sha256(template),'tool_sha256':tool_hash(),'preview':args.preview,'failures':[],'visual_status':'UNVERIFIED','sensitivity_status':'NOT RUN','completed_stages':[],'timings_seconds':{},'engine':args.engine,'tests_path':str(args.tests.resolve()) if args.tests else None,'tests_sha256':file_sha256(args.tests) if args.tests else None,'sensitivity_na':args.sensitivity_na,'full_render':args.full_render,'cache_dir':str(args.cache_dir.resolve()) if args.cache_dir else None,'stage':'baseline','status':'UNVERIFIED'}
        # Do not leave a stale signed-off report during execution.
        save_report(path,report,quiet=True); start=time.monotonic()
        try: recalculate_preserving_layout(model,engine=args.engine)
        except Exception as exc:
            report['failures'].append(f'Recalculation failed: {exc}'); report['status']='FAIL'; report['workbook_sha256']=file_sha256(model); return save_report(path,report)
        report['workbook_sha256']=file_sha256(model); report['completed_stages'].append('baseline'); report['timings_seconds']['baseline']=round(time.monotonic()-start,3); save_report(path,report,quiet=True)
        start=time.monotonic(); report['stage']='formatting'; report['formatting']=validate_workbook(model,template); report['failures']+=report['formatting']['failures']; report['completed_stages'].append('formatting'); report['timings_seconds']['formatting']=round(time.monotonic()-start,3); save_report(path,report,quiet=True)
        start=time.monotonic(); report['stage']='calculation'
        if report['preview']:
            f=load_workbook(model,data_only=False); v=load_workbook(model,data_only=True)
            if f.sheetnames!=['Output sheet']: report['failures'].append('Preview must contain exactly one Output sheet')
            formula_count=0
            for ws in f:
                for row in ws:
                    for cell in row:
                        cv=v[ws.title][cell.coordinate]
                        if cell.data_type=='f':
                            formula_count+=1
                            if cv.value is None: report['failures'].append(f'Preview formula missing cache {ws.title}!{cell.coordinate}')
                        if cv.data_type=='e' or cell.data_type=='e': report['failures'].append(f'Preview formula error {ws.title}!{cell.coordinate}')
            report['calculation']={'formula_count':formula_count,'scope':'Preview layout and cache checks only'}
        else:
            f,v,audit=inspect(model); report['calculation']=audit; report['failures']+=audit['failures']
        report['completed_stages'].append('calculation'); report['timings_seconds']['calculation']=round(time.monotonic()-start,3); save_report(path,report,quiet=True)
    report['stage']='sensitivity'; report['status']='UNVERIFIED'; save_report(path,report,quiet=True); start=time.monotonic()
    if report['preview']:
        report['sensitivity_status']='N/A'; report['sensitivity_reason']='Illustrative layout only'
    elif report['tests_path']:
        try:
            spec,execution=generate_variants(model,Path(report['tests_path']),qa,report['engine'],args.workers)
            results=sensitivities(f,v,spec); report['sensitivity_tests']=results; report['sensitivity_execution']=execution
            report['sensitivity_status']='PASS' if all(t['status']=='PASS' for t in results) else 'FAIL'
            if report['sensitivity_status']=='FAIL': report['failures'].append('One or more sensitivity tests failed')
        except Exception as exc: report['sensitivity_status']='FAIL'; report['failures'].append(f'Sensitivity execution failed: {exc}')
    elif report['sensitivity_na'].strip(): report['sensitivity_status']='N/A'; report['sensitivity_reason']=report['sensitivity_na']
    report['completed_stages'].append('sensitivity'); report['timings_seconds']['sensitivity']=round(time.monotonic()-start,3)
    report['baseline_unchanged']=file_sha256(model)==report['workbook_sha256']
    if not report['baseline_unchanged']: report['failures'].append('Production baseline changed during tests')
    report['status']='FAIL' if report['failures'] else 'UNVERIFIED'; report['stage']='render_pending'; save_report(path,report,quiet=True)
    if args.skip_render or report['failures']: return save_report(path,report)
    return run_render(report,model,template,qa,path,args.render_timeout,args.render_budget)

if __name__=='__main__': raise SystemExit(main())
