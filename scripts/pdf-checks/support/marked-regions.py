# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify the downloads and retained coordinates independently of the editor."""
import hashlib
import json
from pathlib import Path
import sys

import pikepdf as pdf

samples, folder, out = map(Path, sys.argv[1:4])
report = json.loads((folder/'regions.json').read_bytes())
assert report['build']==sys.argv[4] and len(report['cases'])==5
audit = dict(build=report['build'], cases={})


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def inspect(path, marked):
    with pdf.open(path, attempt_recovery=False) as document:
        assert not document.check_pdf_syntax()
        marks = [a for p in document.pages for a in p.get('/Annots', []) if str(a.Subtype) == '/Redact']
        assert len(marks) == int(marked)
        if not marked:
            assert '/Prev' not in document.trailer
        return len(document.get_xref_table())


def array(document):
    page = document.pages[0]
    assert page.Rotate == 90 and list(page.CropBox) == [20,20,440,290]
    ops = [(str(op), list(args)) for args,op in pdf.parse_content_stream(page)]
    matrix, = [list(map(float, values)) for op,values in ops if op == 'Tm']
    assert matrix == [0.891006524,0.4539905,-0.4539905,0.891006524,60,96]
    values, = [value[0] for op,value in ops if op == 'TJ']
    return [str(v) if isinstance(v,pdf.String) else float(v) for v in values]


for item in report['cases']:
    name = item['type']
    marked = folder/(name+'-marked.pdf')
    target = folder/(name+'-released.pdf')
    assert digest(samples/item['name']) == item['source']
    assert digest(marked) == item['withMark'] != item['source']
    row = dict(marked=inspect(marked,True))
    audit['cases'][name]=row
    if name=='unknown':
        assert '无法安全移除' in item['error'] and not target.exists() and 'delivered' not in item
        row['blocked']=True
        continue
    assert digest(target)==item['delivered']
    row.update(delivered=digest(target),active=inspect(target,False))
    with pdf.open(marked,attempt_recovery=False) as before, pdf.open(target,attempt_recovery=False) as after:
        assert len(before.pages)==len(after.pages)
        page=after.pages[0]
        if name=='array':
            row.update(original=array(before),compiled=array(after),drift=item['errorMax'])
            assert row['original']==['LEFT',-335,'AX',75,'B',-315,'RIGHT']
            assert row['compiled']==['LEFT',-335,'A',-667,75,'B',-315,'RIGHT']
            # The removed X advances by 667 units of the Helvetica em.
            assert row['drift']<.001
            assert all(b'AX' not in x.read_bytes() for x in after.objects if isinstance(x,pdf.Stream))
        if name=='ligature':
            assert b'\x80' not in b''.join(s.read_bytes() for s in page.Contents)
            assert [v['text'] for v in item['after']]==['Native single-glyph ligature','Ordinary caption']
        if name=='layers':
            payload=b''.join(s.read_bytes() for s in after.objects if isinstance(s,pdf.Stream))
            assert b'DUPLICATE-195' not in payload and b'ALIAS-195' not in payload
            assert b'KEEP-HIDDEN-195' in payload and b'PUBLIC-195' in payload
            assert str(page.Annots[0].Contents)=='NOTE-198'
        if name=='screen':
            screen=page.Resources.XObject.Screen
            assert '/Thumb' not in page.obj and screen.Alternates[0].DefaultForPrinting
            alt=screen.Alternates[0].Image
            for stream,color in [(screen,[198,56,42]),(alt,[40,48,203]),(alt.SMask,[170])]:
                w,h=stream.Width,stream.Height
                assert stream.read_bytes()==(bytes(len(color)*w//2)+bytes(color)*(w//2))*h
            assert after.pages[1].Thumb.read_bytes()==bytes([51,179,204])*15
assert set(audit['cases'])=={'array','unknown','ligature','layers','screen'}
(out/'physical.json').write_text(json.dumps(audit,indent=2)+'\n')
print('Verified five marked originals, four downloaded files and one refusal. Maximum drift',audit['cases']['array']['drift'])
