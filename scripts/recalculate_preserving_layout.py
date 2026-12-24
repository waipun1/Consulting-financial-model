#!/usr/bin/env python3
"""Calculate in an isolated engine copy; transplant only formula caches into the original XLSX.
Never replace the model's sheet XML, formula definitions, styles, center-across-selection,
comments, custom properties, data validations, or dimensions with an engine export.
Unsupported or uncached formulas fail explicitly. Requires openpyxl and lxml, plus a
compatible calculation engine. Default: available spreadsheet calculation capability.
"""
from __future__ import annotations
import argparse
import copy
import json
import posixpath
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from lxml import etree
from openpyxl import load_workbook

MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
Q = lambda name: f'{{{MAIN_NS}}}{name}'


def _sheet_targets(zf):
    w = etree.fromstring(zf.read('xl/workbook.xml'))
    rel = etree.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
    rels = {r.get('Id'):r.get('Target') for r in rel.findall(f'{{{PKG_NS}}}Relationship')}
    result = {}
    for sheet in w.find(Q('sheets')):
        target = rels[sheet.get(f'{{{REL_NS}}}id')]
        result[sheet.get('name')] = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl',target))
    return result


def _calculate(source: Path, target: Path, engine: str) -> str:
    if engine == 'artifact_tool':
        try:
            from artifact_tool import SpreadsheetFile, Blob
        except ImportError:
            from artifact_tool import SpreadsheetArtifact
            artifact = SpreadsheetArtifact.load(str(source))
            artifact.recalculate()
            artifact.export(str(target), overwrite=True)
        else:
            artifact = SpreadsheetFile.import_xlsx(Blob.load(source))
            artifact.recalculate()
            SpreadsheetFile.export_xlsx(artifact).save(target)
        return engine
    if engine == 'libreoffice':
        if not shutil.which('libreoffice'):
            raise RuntimeError('Requested calculation engine is unavailable')
        out = target.parent / 'engine_output'
        out.mkdir(exist_ok=True)
        profile = target.parent / 'profile'
        command = ['libreoffice',f'-env:UserInstallation={profile.as_uri()}','--headless','--convert-to','xlsx','--outdir',str(out),str(source.resolve())]
        result = subprocess.run(command,capture_output=True,text=True,timeout=180)
        candidate = out / source.name
        if result.returncode or not candidate.exists():
            raise RuntimeError(result.stderr or result.stdout or 'Calculation failed')
        shutil.copy2(candidate,target)
        return engine
    raise ValueError(f'Unsupported engine: {engine}')


def _formula_caches(engine_path: Path):
    """Extract typed cache values directly from recalculated OOXML; resolve shared strings."""
    result = {}
    with zipfile.ZipFile(engine_path) as z:
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            tree = etree.fromstring(z.read('xl/sharedStrings.xml'))
            shared = [''.join(t.text or '' for t in si.iter(Q('t'))) for si in tree.findall(Q('si'))]
        for name,target in _sheet_targets(z).items():
            sheet = etree.fromstring(z.read(target))
            cells = {}
            for c in sheet.iter(Q('c')):
                v = c.find(Q('v'))
                typ = c.get('t','n')
                if typ == 'inlineStr':
                    istr = c.find(Q('is'))
                    if istr is not None:
                        cells[c.get('r')] = ('str',''.join(t.text or '' for t in istr.iter(Q('t'))))
                elif v is not None:
                    val = v.text
                    if typ == 's' and val is not None:
                        typ,val = 'str',shared[int(val)]
                    cells[c.get('r')] = (typ,val)
            result[name] = cells
    return result


def recalculate_preserving_layout(workbook: Path | str, *, output: Path | str | None = None, engine: str = 'artifact_tool') -> Path:
    source = Path(workbook).resolve()
    destination = Path(output).resolve() if output else source
    destination.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='cfm_cache_') as tmp:
        tmp = Path(tmp)
        engine_path = tmp / 'calculated.xlsx'
        _calculate(source,engine_path,engine)
        caches = _formula_caches(engine_path)
        patched = tmp / 'preserved.xlsx'
        count = 0
        missing = []
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(patched,'w') as dst:
            targets = {target:name for name,target in _sheet_targets(src).items()}
            for info in src.infolist():
                data = src.read(info.filename)
                if info.filename in targets:
                    name = targets[info.filename]
                    tree = etree.fromstring(data)
                    for c in tree.iter(Q('c')):
                        if c.find(Q('f')) is None:
                            continue
                        coord = c.get('r')
                        value = caches.get(name,{}).get(coord)
                        if value is None or value[1] is None:
                            missing.append(f'{name}!{coord}')
                            continue
                        typ,val = value
                        if typ not in {'n','str','b','e','d'}:
                            missing.append(f'{name}!{coord} unsupported cached type {typ}')
                            continue
                        if typ == 'n':
                            c.attrib.pop('t',None)
                        else:
                            c.set('t',typ)
                        old = c.find(Q('v'))
                        if old is None:
                            old = etree.SubElement(c,Q('v'))
                        old.text = val
                        count += 1
                    data = etree.tostring(tree,xml_declaration=True,encoding='UTF-8',standalone=True)
                dst.writestr(info,data)
        if missing:
            raise RuntimeError(f'Calculation engine failed to return {len(missing)} formula caches: '+', '.join(missing[:12]))
        # Atomic replacement only after every formula cache has been retrieved.
        shutil.copy2(patched,destination)
    return destination


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook',type=Path)
    parser.add_argument('--output',type=Path)
    parser.add_argument('--engine',choices=['artifact_tool','libreoffice'],default='artifact_tool')
    args=parser.parse_args()
    print(recalculate_preserving_layout(args.workbook,output=args.output,engine=args.engine))
    return 0

if __name__=='__main__': raise SystemExit(main())
