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

import pikepdf

file,k,n=sys.argv[1:]; n=int(n)
with pikepdf.open(file,attempt_recovery=False) as pdf:
    assert not pdf.check_pdf_syntax()
    if k=='images':
        p=pdf.pages[0]
        keys=[a[0] for a,op in pikepdf.parse_content_stream(p) if str(op)=='Do']
        new=p.Resources.XObject[str(keys[0])]
        assert new.Width==12 and new.Height==8 and new.SMask.Width==420
        assert new.read_bytes()[:3]==bytes([n,37,89])
        peer=pdf.pages[1].Resources.XObject.Excerpt
        assert peer.Width==420 and peer.objgen==p.Resources.XObject.MainScan.objgen and new.SMask.objgen==peer.SMask.objgen
    if k=='certified':
        notes=[str(a.Contents) for a in pdf.pages[0].Annots if a.Subtype=='/Ink']
        assert notes==['Inspection '+str(i+1) for i in range(n)]
    print(json.dumps(dict(pages=len(pdf.pages),objects=len(pdf.objects))))
