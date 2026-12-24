# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check the selected cleanup scope against the downloaded PDF in a new process."""
import hashlib
import json
from pathlib import Path
import sys

import pikepdf


def check(path):
    raw = path.read_bytes()
    with pikepdf.open(path) as doc:
        errors = doc.check_pdf_syntax()
        assert not errors, errors
        assert len(doc.pages) == 3
        assert "/Prev" not in doc.trailer and raw.count(b"startxref") == 1
        assert "/Metadata" not in doc.Root
        assert "/PrivateMemo" not in doc.docinfo
        assert set(doc.attachments) == {"release-checklist.txt"}
        for page, annotations in zip(doc.pages, (3, 1, 0)):
            assert "/AF" not in page.obj
            assert len(page.obj.get("/Annots", ())) == annotations
        assert list(doc.pages[1].cropbox) == [8, 7, 602, 781]
        return {
            "file": path.name,
            "sha256": hashlib.sha256(raw).hexdigest(),
            "length": len(raw),
            "pages": len(doc.pages),
            "physicalRevisions": raw.count(b"startxref"),
            "info": sorted(doc.docinfo.keys()),
            "attachments": sorted(doc.attachments),
            "pageAnnotationCounts": [len(p.obj.get("/Annots", ())) for p in doc.pages],
            "secondPageCrop": list(doc.pages[1].cropbox),
            "hasXmp": "/Metadata" in doc.Root,
        }


if __name__ == "__main__":
    assert len(sys.argv) > 1
    print(json.dumps([check(Path(p)) for p in sys.argv[1:]], indent=2))
