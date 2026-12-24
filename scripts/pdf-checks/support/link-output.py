# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check real reopened PDF destinations without following external actions."""
import json
import hashlib
import sys
from pathlib import Path
import pikepdf
import pymupdf

root = Path(sys.argv[1])
path = root / 'moving-link.pdf'
with pikepdf.open(path) as doc:
    assert doc.check_pdf_syntax() == []
    assert len(doc.pages[0].Annots) == 2
    original, new = doc.pages[0].Annots
    assert original.objgen == (11, 0) and new.objgen == (12, 0)
    assert new.Subtype == pikepdf.Name.Link
    assert new.Dest[0].objgen == doc.pages[2].objgen
    rect = list(map(float, new.Rect))
    assert all(abs(a - b) < .01 for a, b in zip(rect, [108.496, 112.5, 200.496, 149.5], strict=True))
with pymupdf.open(path) as doc:
    links = doc[0].get_links()
    goto = [i for i in links if i['kind'] == pymupdf.LINK_GOTO]
    assert len(goto) == 1 and goto[0]['page'] == 2
(root / 'independent.json').write_text(json.dumps(dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest(),
    rect=rect, count=len(links), targetPage=goto[0]['page'] + 1), indent=2))
