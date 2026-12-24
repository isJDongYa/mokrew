# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent output check for literal filename, body, annotation and outline words."""
from pathlib import Path
from hashlib import sha256
import json
import sys

import pikepdf
import pymupdf

def inspect(path, desktop):
    expected = 'VIP · 会员服务协议' if desktop else 'Premium 与 𠮷 “où” (€) 🧰'
    with pymupdf.open(path) as doc:
        toc = doc.get_toc()
        assert toc == [[1, expected, 1]], toc
        body = doc[0].get_text()
    with pikepdf.open(path) as doc:
        title = str(doc.Root.Outlines.First.Title)
        assert title == expected
        notes = [str(a.Contents) for a in doc.pages[0].get('/Annots', []) if '/Contents' in a]
    if desktop:
        assert 'Plain VIP Italic' in body and 'BOLD' not in body
        assert notes == ['Premium · VIP 会员级别'], notes
    return dict(name=path.name, digest=sha256(path.read_bytes()).hexdigest(), body=body,
                annotations=notes, outline=title, toc=toc)


assert len(sys.argv) > 1
for arg in sys.argv[1:]:
    saved = Path(arg)
    desktop = (saved / 'VIP - Premium.pdf').is_file()
    names = ['VIP - Premium.pdf'] if desktop else ['incremental.pdf', 'rewritten.pdf']
    checks = [inspect(saved / name, desktop) for name in names]
    (saved / 'ordinary-words.json').write_text(json.dumps(checks, ensure_ascii=False, indent=2) + '\n')
    print(saved.parent.name, len(checks))
