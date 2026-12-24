# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
from pathlib import Path
import sys
import json
import pikepdf
from pyhanko.pdf_utils.reader import PdfFileReader

base = Path(sys.argv[1])
report = {}
for src in sorted(base.glob('*-out.pdf')):
    case = src.name[:-8]
    with pikepdf.open(src,attempt_recovery=False) as pdf:
        root = pdf.Root
        prefs = root.ViewerPreferences
        effective = root.get('/Version','/'+pdf.pdf_version)
        if case.startswith('S17'):
            assert prefs.objgen == (35,0)
            assert str(root.PageMode) == ('/FullScreen' if case=='S17-393' else '/UseThumbs')
            assert str(prefs.NonFullScreenPageMode) == '/UseOutlines'
            assert prefs.NumCopies == (3 if case=='S17-394' else 2)
            assert str(prefs.Duplex) == ('/Simplex' if case=='S17-387' else '/DuplexFlipLongEdge')
            assert list(prefs.PrintPageRange) == ([1,2,4,5] if case=='S17-398' else [2,4,7,7])
        elif case=='legacy-fullscreen':
            assert str(effective)=='/2.0' and str(root.PageMode)=='/FullScreen'
            assert str(prefs.NonFullScreenPageMode)=='/UseAttachments'
        else:
            assert case=='legacy-printer' and str(effective)=='/1.7'
            assert str(prefs.Duplex)=='/DuplexFlipShortEdge' and prefs.NumCopies==3
            assert list(prefs.PrintPageRange)==[1,1]
        report[case] = dict(version=str(effective),preferences=str(prefs))
with (base/'F190-untouched.pdf').open('rb') as f:
    reader = PdfFileReader(f,strict=True)
    status = reader.decrypt('synthetic-v002-signed-mac-owner')
    assert status.mac_status.name=='SUCCESSFUL'
    assert str(reader.root['/ViewerPreferences']['/NonFullScreenPageMode'])=='/UseAttachments'
    report['F190'] = status.mac_status.name
assert len(report)==7
(base/'viewer-checked.json').write_text(json.dumps(report,indent=2))
print('verified',len(report))
