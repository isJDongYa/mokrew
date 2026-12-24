# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Inspect the print-ready PDF on disk without reusing preview pixels."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import pikepdf
from PIL import Image

root = Path(sys.argv[1])
meta = json.loads((root/'S03-021.json').read_text())
assert meta['before']==meta['after'] and meta['normal']==[33,140,191,255] and meta['preview']==[255]*4
records={}
for key in ['source','print']:
    stem = root/('S03-021-'+key)
    f=stem.with_suffix('.pdf')
    assert hashlib.sha256(f.read_bytes()).hexdigest()==meta['source' if key=='source' else 'output']
    with pikepdf.open(f,attempt_recovery=False) as pdf:
        assert len(pdf.pages)==2
        if key=='source':
            settings=pdf.Root.OCProperties
            assert str(settings.D.BaseState)=='/ON'
            assert str(settings.OCGs[0].Usage.Print.PrintState)=='/OFF'
            assert str(settings.OCGs[0].Usage.View.ViewState)=='/ON'
            assert str(settings.D.AS[0].Event)=='/Print'
        boxes=[[float(x) for x in page.cropbox] for page in pdf.pages]
    subprocess.run(['pdftoppm','-r','72','-png',str(f),str(stem)],check=True)
    with Image.open(str(stem)+'-1.png') as img:
        count=sum(n for n, (r,g,b) in img.convert('RGB').getcolors(1000000) if r<50 and 130<g<150 and 181<b<200)
        assert count>11000 if key=='source' else count==0
        if key=='print':
            assert img.crop((48,215,224,265)).convert('RGB').getextrema()==((255,255),)*3
            assert img.crop((12,15,320,84)).convert('L').getextrema()[0]<120
    with Image.open(str(stem)+'-2.png') as img:
        assert img.crop((30,52,258,95)).convert('L').getextrema()[0]<120
    records[key]=dict(blue=count,crop=boxes)
(root/'S03-021-verified.json').write_text(json.dumps(records,indent=2))
print(records)
