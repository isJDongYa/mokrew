# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent verification of raw object boundaries and precedence in saved attribute trials."""
import hashlib
import json
import sys
from decimal import Decimal
from pathlib import Path
import pikepdf as pdf

directory=Path(sys.argv[1])
results={}
def value(item):
    if isinstance(item,pdf.Name): return str(item)[1:]
    if isinstance(item,pdf.Array): return [value(e) for e in item]
    if isinstance(item,Decimal): return float(item)
    return item
def opened(row):
    path=directory/(row['digest']+'.pdf')
    assert hashlib.sha256(path.read_bytes()).hexdigest()==row['digest']
    return pdf.open(path,attempt_recovery=False,inherit_page_attributes=False)
def field(a,key,owner):
    if a and a.get('/O')==pdf.Name('/'+owner) and '/'+key in a:
        return value(a['/'+key])
def initial_style(file,mcid):
    current=[0,0,0],1
    stack=[]
    for operands,operator in pdf.parse_content_stream(file.pages[0]):
        op=str(operator)
        if op=='q': stack.append(current)
        if op=='Q': current=stack.pop()
        if op=='rg': current=([float(n) for n in operands],current[1])
        if op=='w': current=(current[0],float(operands[0]))
        if op=='BDC' and operands[-1].get('/MCID')==mcid: return current
for report in sorted(directory.glob('PDF-S16-*.json')):
    data=json.loads(report.read_text())
    key=data['key']
    count=0
    for variant in data['variants']:
        with opened(variant) as model:
            count+=1
            if key=='O':
                owner=model.get_object((20,0)).A.get('/O')
                assert value(owner)==variant['owner']
                continue
            via=variant['after']
            root=model.Root.StructTreeRoot
            element=model.get_object((data['child'],0))
            parent=model.get_object((data['parent'],0))
            assert root.objgen==(data['root'],0)
            bad=variant['variant']=='broken'
            assert (element.P.objgen!=parent.objgen)==bad
            assert any(getattr(e,'objgen',None)==element.objgen for e in (list(parent.K) if isinstance(parent.K,pdf.Array) else [parent.K]))
            own=field(element.A,key,data['owner'])
            clazz=field(root.ClassMap[element.C[0]],key,data['owner']) if '/C' in element else None
            higher=field(parent.get('/A'),key,data['owner'])
            if variant['variant']=='indirect':
                assert model.get_object((930,0)) is not None
                assert value(model.get_object((930,0)))==own
            if variant['variant']=='invalid':
                assert own is None and value(element.A.O)!=data['owner']
            if own is not None: assert via['origin']=='A' and own==via['value']
            elif clazz is not None: assert via['origin']=='C' and clazz==via['value']
            elif higher is not None and not bad and key not in ['BaselineShift','BorderColor'] and (
                key!='TextDecorationType' or parent.S==pdf.Name.Span):
                assert via['origin']=='inherited' and higher==via['value'],(key,variant)
            elif key in ['Color','BorderColor','TextDecorationColor','TextDecorationThickness']:
                assert via['origin']=='content'
                fill,thickness=initial_style(model,element.K[0] if isinstance(element.K,pdf.Array) else element.K)
                assert via['value']==(thickness if key=='TextDecorationThickness' else fill)
            else: assert via['origin'] in ('absent','default')
            assert not model.get_warnings()
    if 'legacy' in data:
        with opened(data['legacy']) as model:
            assert model.pdf_version=='1.7' and model.Root.StructTreeRoot.K.K.objgen==(12,0)
            assert field(model.Root.StructTreeRoot.K.A,key,'Layout')==data['raw']['value']
            count+=1
    results[data['id']]=count
assert len(results)==27
(directory/'independent.json').write_text(json.dumps(results,sort_keys=True,indent=2))
print(len(results),'properties',sum(results.values()),'strict reopens')
