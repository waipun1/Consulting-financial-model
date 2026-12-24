#!/usr/bin/env python3
"""Bounded render planning, supervised range renderer and resumable page evidence."""
from __future__ import annotations
import hashlib
import importlib.metadata
import json
import multiprocessing as mp
import os
import shutil
import tempfile
import time
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries
from PIL import Image
from apply_template_formatting import file_sha256

RENDER_VERSION='v5'
MAX_ROWS=30
MAX_COLS=21


def atomic_json(path, data):
    path=Path(path); path.parent.mkdir(parents=True,exist_ok=True)
    tmp=path.with_name(path.name+'.tmp')
    tmp.write_text(json.dumps(data,indent=2,default=str)+'\n'); os.replace(tmp,path)


def renderer_id():
    try: version=importlib.metadata.version('artifact_tool')
    except importlib.metadata.PackageNotFoundError: version='unknown'
    code=hashlib.sha256(Path(__file__).read_bytes()+Path(__file__).with_name('validate_formatting.py').read_bytes()+Path(__file__).with_name('number_display.py').read_bytes()).hexdigest()[:16]
    return f'{RENDER_VERSION}-{version}-{code}'


def area(c1,r1,c2,r2): return f'{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}'


def _tiles(r1,r2,c1,c2):
    for r in range(r1,r2+1,MAX_ROWS):
        for c in range(c1,c2+1,MAX_COLS):
            yield area(c,r,min(c+MAX_COLS-1,c2),min(r+MAX_ROWS-1,r2))


def _row_signature(row):
    return (row.get('role'),row.get('group_output'),row.get('supporting_driver'),tuple(sorted(set(row.get('cells',{}).values()))),tuple(sorted(set(row.get('number_kinds',{}).values()))))


def plan_sections(wb, full_render=False):
    """Cover each functional sheet, key section starts, novel patterns, longest labels,
    band transitions and far-right cells. All coordinates remain in the real worksheet.
    Full review tiles every functional sheet rather than producing oversized images.
    """
    from validate_formatting import _custom_properties
    manifest=json.loads(_custom_properties(wb).get('CFM_LAYOUT_MANIFEST','{}'))
    meta=manifest.get('sheets',{}); chosen=[]
    if 'Overview' in wb.sheetnames:
        chosen.extend(('Overview',a) for a in _tiles(1,max(23,wb['Overview'].max_row),1,6))
    archetypes=set()
    for name in manifest.get('sheet_order',[]):
        m=meta.get(name,{}); ws=wb[name]
        if m.get('type')=='qa':
            last=max(9,ws.max_row); end=min(max(ws.max_column,6),16384)
            chosen.extend((name,a) for a in _tiles(1,last if full_render else min(last,MAX_ROWS),1,end))
            continue
        if m.get('type')!='model': continue
        rows=m.get('rows',[]); end=int(m.get('active_end_col',ws.max_column)); last=max(9,max((int(r['row']) for r in rows),default=8))
        if full_render:
            chosen.extend((name,a) for a in _tiles(1,last,1,end)); continue
        signatures=tuple(_row_signature(r) for r in rows)
        # Sheet-level duplicate structure still receives a header/result sample.
        key=(m.get('kind'),m.get('hierarchy_mode'),tuple(c.get('header_role') for c in m.get('columns',[])),signatures,end)
        repeated=key in archetypes; archetypes.add(key)
        top=min(last,14 if repeated else MAX_ROWS)
        ranges=[(1,top)]
        if last>top and not repeated:
            seen=set(); anchors=[]
            for row in rows:
                r=int(row['row']); sig=_row_signature(row)
                if r>top and (row['role']=='level1' or sig not in seen): anchors.append(r)
                seen.add(sig)
            # Test clipping on the longest populated label and unit, and include the last rows.
            for col in (3,4,5,6):
                candidates=[int(r['row']) for r in rows if ws.cell(int(r['row']),col).value is not None]
                if candidates: anchors.append(max(candidates,key=lambda r:len(str(ws.cell(r,col).value))))
            anchors.append(last)
            # Add a compact window around each novel section. Merge overlapping windows only within cap.
            for anchor in sorted(set(a for a in anchors if a>top)):
                if any(lo<=anchor<=hi for lo,hi in ranges): continue
                lo=max(9,anchor-2); hi=min(last,anchor+11)
                if len(ranges)>1 and lo<=ranges[-1][1]+1 and hi-ranges[-1][0]+1<=MAX_ROWS:
                    ranges[-1]=(ranges[-1][0],max(ranges[-1][1],hi))
                else: ranges.append((lo,hi))
        if repeated and last>top:
            # Check sheet-specific unusually long labels and last results, even for cloned archetypes.
            label_rows=[int(r['row']) for r in rows if r['role']!='blank']
            longest=max(label_rows,key=lambda r:max(len(str(ws.cell(r,c).value or '')) for c in (3,4,5,6)),default=9)
            if longest>top: ranges.append((max(9,longest-2),min(last,longest+5)))
        for lo,hi in ranges:
            chosen.append((name,area(1,lo,min(end,MAX_COLS),hi)))
        # Wide sheet: include all column blocks at the header, preserving boundary context.
        if end>MAX_COLS:
            for c in range(MAX_COLS-1,end+1,MAX_COLS-2):
                chosen.append((name,area(c,1,min(end,c+MAX_COLS-1),min(last,top))))
    if not chosen: raise ValueError('No representative model sections found')
    return list(dict.fromkeys(chosen))


def _worker(view, connection):
    try:
        from artifact_tool import SpreadsheetFile, Blob
        from validate_formatting import _render_sheet
        artifact=SpreadsheetFile.import_xlsx(Blob.load(Path(view)))
        connection.send(('ready',''))
        while True:
            request=connection.recv()
            if request is None: break
            sheet,cell_range,output=request
            try:
                _render_sheet(artifact,sheet,cell_range,Path(output))
                connection.send(('ok',''))
            except Exception as exc: connection.send(('error',str(exc)))
    except (EOFError,BrokenPipeError): pass
    except BaseException as exc:
        try: connection.send(('error',str(exc)))
        except Exception: pass
    finally: connection.close()


class RenderStartupError(RuntimeError): pass
class RenderBudgetExceeded(RuntimeError): pass


class Renderer:
    def __init__(self,view,timeout,deadline): self.view=str(view); self.timeout=timeout; self.deadline=deadline; self.process=None; self.pipe=None
    def close(self):
        if self.process is None: return
        try:
            if self.process.is_alive(): self.pipe.send(None)
        except Exception: pass
        self.process.join(0.5)
        if self.process.is_alive(): self.process.terminate(); self.process.join(2)
        if self.process.is_alive(): self.process.kill(); self.process.join()
        self.pipe.close(); self.process=None; self.pipe=None
    def receive(self):
        remaining=self.deadline-time.monotonic()
        if remaining<=0 or not self.pipe.poll(max(0,min(self.timeout,remaining))):
            self.close()
            if remaining<=self.timeout: raise RenderBudgetExceeded('Render invocation budget reached; resume from checkpoint')
            raise TimeoutError(f'Render worker exceeded {self.timeout:g}s limit')
        try: status,msg=self.pipe.recv()
        except EOFError as exc: self.close(); raise RuntimeError('Render worker exited') from exc
        if status=='error': self.close(); raise RuntimeError(msg)
        return status
    def render(self,name,cell_range,output):
        if self.process is None:
            ctx=mp.get_context('spawn'); self.pipe,child=ctx.Pipe()
            self.process=ctx.Process(target=_worker,args=(self.view,child),daemon=True); self.process.start(); child.close()
            try:
                if self.receive()!='ready': raise RuntimeError('Renderer initialization failed')
            except RenderBudgetExceeded: raise
            except Exception as exc:
                self.close(); raise RenderStartupError(str(exc)) from exc
        self.pipe.send((name,cell_range,str(output)))
        if self.receive()!='ok': self.close(); raise RuntimeError('Unexpected render response')
        if not good_image(output): raise RuntimeError(f'Invalid render image: {output}')
    def __enter__(self): return self
    def __exit__(self,*args): self.close()


def good_image(path):
    try:
        with Image.open(path) as img: img.verify()
        return True
    except Exception: return False


def split_area(cell_range):
    c1,r1,c2,r2=range_boundaries(cell_range); nr=r2-r1+1; nc=c2-c1+1
    # Keep some useful context; if even this minimum fails, report unverified.
    if nr>8:
        mid=(r1+r2)//2
        return [area(c1,r1,c2,mid),area(c1,mid+1,c2,r2)]
    if nc>8:
        mid=(c1+c2)//2
        return [area(c1,r1,mid,r2),area(mid+1,r1,c2,r2)]
    return []


def render_comparison(workbook,template,render_dir,*,full_render=False,cache_dir=None,timeout=30,budget=90):
    from validate_formatting import _render_view, _contact_sheet
    workbook=Path(workbook).resolve(); template=Path(template).resolve(); render_dir=Path(render_dir).resolve(); render_dir.mkdir(parents=True,exist_ok=True)
    deadline=time.monotonic()+budget
    identity={'workbook_sha256':file_sha256(workbook),'template_sha256':file_sha256(template),'renderer_id':renderer_id(),'full_render':full_render}
    wb=load_workbook(workbook); plan=plan_sections(wb,full_render); wb.close()
    state_path=render_dir/'render_checkpoint.json'
    state={**identity,'plan':[list(x) for x in plan],'pages':{},'splits':{},'attempts':[]}
    if state_path.exists():
        prior=json.loads(state_path.read_text())
        if all(prior.get(k)==v for k,v in identity.items()) and prior.get('plan')==state['plan']: state=prior
    def checkpoint(): atomic_json(state_path,state)
    checkpoint()
    with tempfile.TemporaryDirectory(prefix='cfm_render_') as td:
        td=Path(td); view=_render_view(workbook,td/'view.xlsx')
        with Renderer(view,timeout,deadline) as renderer:
            def process(name,cell_range):
                key=json.dumps([name,cell_range],ensure_ascii=False); prior=state['pages'].get(key)
                if prior and good_image(prior['path']) and file_sha256(prior['path'])==prior['sha256']: return [prior]
                if key in state['splits']:
                    return [page for sub in state['splits'][key] for page in process(name,sub)]
                safe=''.join(c if c.isalnum() else '_' for c in name)[:40]
                path=render_dir/f'{safe}_{cell_range.replace(":","-")}_{hashlib.sha256(key.encode()).hexdigest()[:8]}.png'
                start=time.monotonic()
                try:
                    renderer.render(name,cell_range,path)
                    page={'sheet':name,'range':cell_range,'path':str(path),'sha256':file_sha256(path)}
                    state['pages'][key]=page; state['attempts'].append({'section':[name,cell_range],'status':'PASS','seconds':round(time.monotonic()-start,3)}); checkpoint(); return [page]
                except (RenderBudgetExceeded,RenderStartupError):
                    checkpoint(); raise
                except Exception as exc:
                    state['attempts'].append({'section':[name,cell_range],'status':'RETRY','error':str(exc),'seconds':round(time.monotonic()-start,3)})
                    if path.exists(): path.unlink()
                    subs=split_area(cell_range)
                    if subs: state['splits'][key]=subs
                    checkpoint()
                    if not subs: raise RuntimeError(f'Render failed at minimum range {name}!{cell_range}: {exc}') from exc
                    return [page for sub in subs for page in process(name,sub)]
            pages=[page for name,cell_range in plan for page in process(name,cell_range)]
        cache=Path(cache_dir) if cache_dir else workbook.parent/'.cfm_template_render_cache'; cache.mkdir(parents=True,exist_ok=True)
        cache_key=hashlib.sha256((identity['template_sha256']+identity['renderer_id']).encode()).hexdigest()
        cached=cache/(cache_key+'.png')
        if not good_image(cached):
            ref=_render_view(template,td/'reference.xlsx'); pending=td/'template.png'
            with Renderer(ref,timeout,deadline) as renderer: renderer.render('Assumptions','A1:V21',pending)
            cache_temp=cache/(cache_key+f'.{os.getpid()}.tmp'); shutil.copy2(pending,cache_temp); os.replace(cache_temp,cached)
        template_image=render_dir/'template_exemplar.png'; shutil.copy2(cached,template_image)
    if file_sha256(workbook)!=identity['workbook_sha256'] or file_sha256(template)!=identity['template_sha256']: raise ValueError('Workbook/template changed during render')
    # Keep individual page images readable. Contact sheet is capped to avoid giant PNGs.
    target_pages=[p['path'] for p in pages]; contacts=[]
    for i in range(0,len(target_pages),5):
        contact=render_dir/f'contact_{i//5+1:02d}.png'; _contact_sheet([Path(p) for p in target_pages[i:i+5]],contact,'Representative model sections' if not full_render else 'Full model tiles'); contacts.append(str(contact))
    return {**identity,'target_pages':target_pages,'template_pages':[str(template_image)],'image_sha256':{p['path']:p['sha256'] for p in pages}|{str(template_image):file_sha256(template_image)},'target_contact_sheet':contacts[0],'contact_sheets':contacts,'template_contact_sheet':str(template_image),'planned_sections':[list(x) for x in plan],'sections':[[p['sheet'],p['range']] for p in pages],'fallback_splits':state['splits'],'attempts':state['attempts'],'render_budget_seconds':budget,'render_note':'Bounded ranges from cached values. Render-only surrogate simulates native alignment, indentation and precision; final workbook is verified programmatically.'}
