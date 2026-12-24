# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently inspect actual desktop copies. No document writes or app imports."""
import hashlib
import json
from pathlib import Path
import sys

import pikepdf
import pymupdf


def inspect(path):
    with pikepdf.open(path) as pdf:
        warnings = pdf.check_pdf_syntax()
        assert warnings == []
        assert len(pdf.pages) == 3
        assert all('/ByteRange' not in obj for obj in pdf.objects
                   if isinstance(obj, pikepdf.Dictionary))
    with pymupdf.open(path) as doc:
        fields = {w.field_name: w.field_value for page in doc for w in page.widgets()}
        notes = [(page.number + 1, a.type[1]) for page in doc for a in page.annots()]
        appearance = [hashlib.sha256(p.get_pixmap().samples).hexdigest() for p in doc]
        assert 'FINAL 31' in doc[0].get_text()
    return dict(name=path.name, sha256=hashlib.sha256(path.read_bytes()).hexdigest(),
                warnings=warnings, fields=fields, notes=notes, appearance=appearance)


root = Path(sys.argv[1])
before = inspect(root / 'before-finalization.pdf')
after = inspect(root / 'after-finalization.pdf')
assert before['sha256'] != after['sha256']
assert before['appearance'] == after['appearance']
assert before['fields'] == dict(Released='FINAL 31', **after['fields'])
assert after['fields'] == dict(OperationsCertification='', ElectricalApproval='',
                               DispatchWitness='', **{'Further notes': 'review later'})
assert before['notes'] == [(1, 'Square'), (2, 'Text')]
assert after['notes'] == [(2, 'Text')]
(root / 'independent.json').write_text(json.dumps(dict(before=before, after=after), indent=2))
print(root.parent.name, '3/3 pages pixel-identical, 5→4 fields, 2→1 annotations, 0 signatures')
