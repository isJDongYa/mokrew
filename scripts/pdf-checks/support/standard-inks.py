# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
import json
import sys
from pathlib import Path
import pikepdf
from PIL import Image, ImageChops

base=Path(sys.argv[1])
report={}
for suffix in ('in','out'):
    states={}
    for mode in ('over','knockout'):
        stem='S03-008-'+mode+'-'+suffix
        with pikepdf.open(base/(stem+'.pdf'),attempt_recovery=False) as pdf:
            ops=pikepdf.parse_content_stream(pdf.pages[0])
            states[mode]=[(str(op),tuple(map(str,args))) for args,op in ops]
    differences=[(a,b) for a,b in zip(states['over'],states['knockout']) if a!=b]
    assert len(states['over'])==len(states['knockout'])
    assert differences==[(('gs',('/One',)),('gs',('/Zero',)))]
    for color in ['Cyan','Magenta','Yellow','Black','EchoMagentaInk']:
        def image(mode,fmt):
            with Image.open(base/f'S03-008-{mode}-{suffix}-{color}.{fmt}') as im:
                assert im.size==(620,380)
                return im.convert('L')
        deltas=[ImageChops.difference(image('over',k),image('knockout',k)) for k in ('png','tif')]
        assert not ImageChops.difference(*deltas).getbbox()
        bounds=deltas[0].getbbox()
        count=sum(deltas[0].histogram()[1:])
        assert (bounds,count)==(((346,154,444,250),9408) if color=='Yellow' else (None,0))
        report[suffix+'-'+color]=dict(bounds=bounds,count=count)
(base/'S03-008-verified.json').write_text(json.dumps(report,indent=2))
print('verified',len(report))
