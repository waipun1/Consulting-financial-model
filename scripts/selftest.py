#!/usr/bin/env python3
"""Synthetic, non-client regression fixtures; run from any directory.
Use --integration to exercise the real calculation engine as well. Visual sign-off
remains manual; no test fabricates a visual review or user approval.
"""
from __future__ import annotations
import argparse
import copy
import json
import re
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
from apply_template_formatting import _build_from_spec,_example_spec,DEFAULT_TEMPLATE,file_sha256
from compile_blueprint import compile_blueprint,verify_revision,input_snapshot
from validate_formatting import validate_workbook
from render_optimized import plan_sections,split_area,atomic_json,render_comparison,RenderBudgetExceeded
from run_model_qa import worker_count,assert_binding,generate_variants,tool_hash
from recalculate_preserving_layout import recalculate_preserving_layout
from audit_model import inspect,sensitivities
from model_pipeline import check_approval

ROOT=Path(__file__).resolve().parents[1]

def compact():
    # Exercise the actual documentation example instead of maintaining a duplicate fixture.
    return json.loads(re.search(r'```json\n(.*?)\n```',(ROOT/'references/blueprint-guide.md').read_text(),re.S).group(1))


def cases():
    spec=compact(); cols=[{'key':'a','label':'2025A','header_role':'historical'},{'key':'base','label':'2026E','group':'Base','header_role':'projected'},{'kind':'divider'},{'key':'up','label':'2026E','group':'Upside','header_role':'case2'}]
    spec['parameters']['years']=cols
    for m in spec['parameters']['markets']:
        m['volume'].append(m['volume'][-1]+2); m['price'].append(m['price'][-1]+1)
    return spec


class Regression(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup); self.p=Path(self.tmp.name)
    def build(self,spec,name='model',preview=False):
        p=self.p/f'{name}.xlsx'; _build_from_spec(compile_blueprint(spec,preview=preview),p,DEFAULT_TEMPLATE,preview=preview)
        result=validate_workbook(p,DEFAULT_TEMPLATE); self.assertEqual(result['programmatic_status'],'PASS',result['failures']); return p
    def test_compact_repeated_schedule_and_preview(self):
        spec=compact(); compiled=compile_blueprint(spec)
        self.assertEqual(compiled['groups'][0]['sheets'][0]['rows'][0]['cells']['2025'],"='Calculation A'!G9+'Calculation B'!G9")
        self.assertEqual(len(compiled['groups'][2]['sheets']),2)
        self.assertLess(len(json.dumps(spec)),len(json.dumps(compiled)))
        model=self.build(spec); preview=self.build(spec,'preview',True)
        w=load_workbook(model); self.assertEqual(w['Calculation B']['H10'].value,"='Assumptions'!H11"); self.assertEqual(len(input_snapshot(model)),8)
        self.assertEqual(load_workbook(preview).sheetnames,['Output sheet'])
    def test_sequential_and_legacy(self):
        p=self.build(_example_spec('sequential')); w=load_workbook(p); self.assertEqual(w['P&L']['G18'].value,'=G12+G17')
        self.build(_example_spec())
    def test_case_headers_and_divider(self):
        p=self.build(cases()); w=load_workbook(p); self.assertEqual(w['Summary']['J9'].value,"='Calculation A'!J9+'Calculation B'!J9")
        self.assertIsNone(w['Summary']['I9'].value)
    def test_invalid_reference_and_missing_preview_data(self):
        spec=compact(); row=spec['groups'][0]['sheets'][0]['rows'][0]
        row['formula']='=@{missing}'; self.assertRaises(ValueError,compile_blueprint,spec)
        row['formula']='=@{total|Calculation A}'; row.pop('preview_formula'); self.assertRaises(ValueError,compile_blueprint,spec,preview=True)
    def test_preserve_prior_inputs_and_allow_only_authorized_change(self):
        spec=compact(); p=self.build(spec,'prior'); revised=copy.deepcopy(spec)
        revised['parameters']['markets'][0]['price'][1]=5
        new=self.build(revised,'new'); self.assertRaises(ValueError,verify_revision,p,new)
        result=verify_revision(p,new,[['Assumptions','A_price','2026']]); self.assertEqual(result['preserved'],7); self.assertEqual(result['approved_changes'],1)
    def test_approval_gate(self):
        from types import SimpleNamespace
        for a in (SimpleNamespace(confirmed=False),SimpleNamespace(confirmed=True,mode='routine',previous_workbook=None),SimpleNamespace(confirmed=True,mode='new',approved_preview=None)):
            self.assertRaises(ValueError,check_approval,a,compact())
    def test_render_bounds_and_exact_fallback_coverage(self):
        from openpyxl.utils import range_boundaries
        p=self.build(cases()); w=load_workbook(p); plan=plan_sections(w); self.assertIn('Calculation B',{n for n,r in plan})
        for name,r in plan_sections(w,True):
            c1,r1,c2,r2=range_boundaries(r); self.assertLessEqual(r2-r1+1,30); self.assertLessEqual(c2-c1+1,21)
        pieces=split_area('A1:N30'); self.assertEqual(pieces,['A1:N15','A16:N30']); self.assertEqual(split_area('A1:H8'),[])
    def test_render_checkpoint_and_targeted_fallback(self):
        # Synthetic images only exercise scheduling; never use them as real visual evidence.
        from PIL import Image
        from collections import Counter
        model=self.build(compact()); calls=[]; interrupted=[True]
        class FakeRenderer:
            def __init__(self,*args): pass
            def __enter__(self): return self
            def __exit__(self,*args): pass
            def render(self,sheet,area,path):
                calls.append((sheet,area))
                if sheet=='Summary' and interrupted[0]:
                    interrupted[0]=False; raise RenderBudgetExceeded('synthetic interruption')
                if sheet=='Assumptions' and area=='A1:H12': raise TimeoutError('synthetic range timeout')
                Image.new('RGB',(20,20),'white').save(path)
        folder=self.p/'rendered'
        with patch('render_optimized.Renderer',FakeRenderer):
            self.assertRaises(RenderBudgetExceeded,render_comparison,model,DEFAULT_TEMPLATE,folder)
            first=json.loads((folder/'render_checkpoint.json').read_text()); self.assertEqual(len(first['pages']),1)
            evidence=render_comparison(model,DEFAULT_TEMPLATE,folder)
        self.assertEqual(Counter(calls)[('Overview','A1:F23')],1)
        self.assertTrue(evidence['fallback_splits']); self.assertTrue(evidence['target_pages'])
    def test_parallel_failure_falls_back_to_serial(self):
        model=self.build(compact()); qa=self.p/'qa'; qa.mkdir(); t=self.p/'tests.json'
        tests={'tests':[{'name':'one','inputs':[{'sheet':'Assumptions','cell':'G9','new':11}],'outputs':[{'sheet':'Summary','cell':'G9','expected_delta':3}]},{'name':'two','inputs':[{'sheet':'Assumptions','cell':'H9','new':13}],'outputs':[{'sheet':'Summary','cell':'H9','expected_delta':4}]}]}
        atomic_json(t,tests); before=file_sha256(model)
        def fake_job(workbook,variant,test,engine):
            w=load_workbook(workbook)
            for i in test['inputs']: w[i['sheet']][i['cell']]=i['new']
            w.save(variant); return 0.01
        with patch('run_model_qa.worker_count',return_value=2),patch('run_model_qa.cf.ProcessPoolExecutor',side_effect=RuntimeError('synthetic worker failure')),patch('run_model_qa._variant_job',side_effect=fake_job):
            _,execution=generate_variants(model,t,qa,'artifact_tool','2')
        self.assertIn('synthetic worker failure',execution['fallback']); self.assertEqual(len(execution['variant_timings']),2); self.assertEqual(file_sha256(model),before)
    def test_hash_binding_and_memory_gate(self):
        p=self.build(compact()); report={'workbook_sha256':file_sha256(p),'template_sha256':file_sha256(DEFAULT_TEMPLATE),'tool_sha256':tool_hash()}
        assert_binding(report,p,DEFAULT_TEMPLATE); w=load_workbook(p); w['Assumptions']['G9']=20; w.save(p); self.assertRaises(ValueError,assert_binding,report,p,DEFAULT_TEMPLATE)
        with patch('run_model_qa.memory_available',return_value=0): self.assertEqual(worker_count('auto',5,p),1)
        with patch('run_model_qa.memory_available',return_value=16*2**30),patch('run_model_qa.os.cpu_count',return_value=4): self.assertLessEqual(worker_count('auto',5,p),2)


def integration():
    # Real engine and independent expected values; test serial/parallel equivalence if capacity allows.
    with tempfile.TemporaryDirectory() as tmp:
        p=Path(tmp); template_before=file_sha256(DEFAULT_TEMPLATE)
        for name,spec,expected,output,tests in [
            ('compact',compact(),60,('Summary','G9'),{'tests':[{'name':'A volume +2','inputs':[{'sheet':'Assumptions','cell':'G9','new':12}],'outputs':[{'sheet':'Summary','cell':'G9','expected_delta':6},{'sheet':'Summary','cell':'H9','expected_delta':0}]},{'name':'B price -1','inputs':[{'sheet':'Assumptions','cell':'G12','new':1}],'outputs':[{'sheet':'Summary','cell':'G9','expected_delta':-15},{'sheet':'Calculation A','cell':'G9','expected_delta':0}]}]}),
            ('sequential',_example_spec('sequential'),3,('P&L','G18'),None),
            ('case',cases(),150,('Summary','J9'),None)]:
            model=p/f'{name}.xlsx'; _build_from_spec(compile_blueprint(spec),model,DEFAULT_TEMPLATE); recalculate_preserving_layout(model)
            f,v,audit=inspect(model); assert not audit['failures'],audit['failures']; assert not validate_workbook(model,DEFAULT_TEMPLATE)['failures']
            assert v[output[0]][output[1]].value==expected,(name,v[output[0]][output[1]].value,expected)
            if tests:
                t=p/'tests.json'; atomic_json(t,tests); qa=p/'serial'; qa.mkdir(); before=file_sha256(model)
                sp,execution=generate_variants(model,t,qa,'artifact_tool','1'); result=sensitivities(f,v,sp); assert all(r['status']=='PASS' for r in result),result
                # Resume uses the exact same variant files, not a new recalculation.
                _,reused=generate_variants(model,t,qa,'artifact_tool','1'); assert reused['variants_reused']==len(tests['tests'])
                parallel=p/'auto'; parallel.mkdir(); sp,parallel_exec=generate_variants(model,t,parallel,'artifact_tool','auto'); assert sensitivities(f,v,sp)==result; assert file_sha256(model)==before
                print('Sensitivity serial vs auto:',execution['workers'],parallel_exec['workers'],'workers; all numerical results equivalent')
            print('Integration fixture passed:',name)
        assert file_sha256(DEFAULT_TEMPLATE)==template_before

if __name__=='__main__':
    p=argparse.ArgumentParser(); p.add_argument('--integration',action='store_true'); args=p.parse_args()
    result=unittest.TextTestRunner(verbosity=2).run(unittest.defaultTestLoader.loadTestsFromTestCase(Regression))
    if not result.wasSuccessful(): raise SystemExit(1)
    if args.integration: integration()
