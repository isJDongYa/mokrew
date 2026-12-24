# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently walk nested forms and invert the measured desktop click."""
from pathlib import Path
from math import hypot
import hashlib
import json
import sys
import pikepdf as pdf

fixtures, folder, output = map(Path, sys.argv[1:4])
session = json.loads((folder/'session.json').read_bytes())
point = json.loads((folder/'point.json').read_bytes())
file = session['name']
assert session['build']==sys.argv[4] and Path(file).name==file
steps = {s['step']: s for s in session['steps']}
assert steps['verified']['output'] == hashlib.sha256((folder/file).read_bytes()).hexdigest()
assert session['original'] == hashlib.sha256((fixtures/file).read_bytes()).hexdigest()
for actor in ['ui','agent']:
    calls = steps[actor+'-transaction']['events'][0]['command']['target']['formText']['calls']
    assert [(c['streamObjectNumber'],c['operatorIndex']) for c in calls] == [(7,11),(10,2)]
    assert [steps[actor+'-'+s]['value'] for s in ['live','undo','redo']] == ['ROTATED 28','ROTATED 27','ROTATED 28']


def inverse(m, pt):
    a,b,c,d,e,f = m
    det = a*d-b*c
    x,y = pt[0]-e,pt[1]-f
    return [(d*x-c*y)/det,(-b*x+a*y)/det]


def calls(stream, resources, states, path):
    matrix = []
    for operands, op in pdf.parse_content_stream(stream):
        if str(op) in ('cm','Tm'):
            matrix = list(map(float,operands))
        if str(op) == 'Do':
            f = resources.XObject[str(operands[0])]
            yield from calls(f, f.Resources, states+[matrix], path+[f.objgen[0]])
        if str(op) in ('Tj','TJ'):
            value = operands[0] if str(op)=='Tj' else operands[0][0]
            assert str(resources.Font.F1.BaseFont) == '/Helvetica'
            yield dict(path=path, label=str(value), matrices=states+[matrix])


def visit(document):
    assert not document.check_pdf_syntax() and len(document.pages) == 2
    return [v for p in document.pages for v in calls(p.Contents[0],p.Resources,[],[])]


with pdf.open(fixtures/file,attempt_recovery=False) as original, pdf.open(folder/file,attempt_recovery=False) as current:
    before, after = visit(original), visit(current)
    assert [r['label'] for r in before] == ['ROTATED 27']*3
    assert [r['label'] for r in after] == ['ROTATED 27','ROTATED 28','ROTATED 27']
    assert [r['path'] for r in after] == [[10,6],[12,11],[10,6]]
    assert [r['matrices'] for r in after] == [r['matrices'] for r in before]
    for n in (6,8,9,10):
        assert original.get_object(n,0).read_raw_bytes() == current.get_object(n,0).read_raw_bytes()
    p = current.pages[0]
    assert p.Rotate==90 and list(p.CropBox)==[20,20,460,280] and float(p.UserUnit)==1.25
    click, rect = point['ink']['screen'],point['ink']['rect']
    user = [20+440*(click['y']-rect['top'])/rect['height'],20+260*(click['x']-rect['left'])/rect['width']]
    assert hypot(*(x-y for x,y in zip(user,point['user']))) < 1e-5
    text = user
    for m in before[1]['matrices']:
        text = inverse(m,text)
    # Advance widths in thousandths of the Helvetica em for "ROTATED 2".
    start = sum([722,778,611,667,611,667,722,278,556])*17/1000
    end = start + 556*17/1000
    assert start < text[0] < end and 0 < text[1] < 17
    assert abs(start-point['geometry']['advance']) < .001
    assert hypot(*(x-y for x,y in zip(text,point['text']))) < .001
    assert all(x>210 for x in point['ink']['rgb'][:3])
    audit = dict(build=session['build'], before=before, after=after, screen=click, user=user,
                 text=text, interval=[start,end], offset=9, file=steps['verified']['output'])
    (output/'rotated.json').write_text(json.dumps(audit, indent=2)+'\n')
    print('Click at',text,'in glyph 10',start,end,'through',before[1]['path'])
