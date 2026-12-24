# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Resolve direct and named destinations without relying on the application."""
import json
import sys

from pypdf import PdfReader

source, result = [PdfReader(path, strict=True) for path in sys.argv[1:]]
assert len(source.pages) == 4 and len(result.pages) == 6
text = [page.extract_text() for page in result.pages]
assert text[2:] == [page.extract_text() for page in source.pages]
assert all(page.startswith("巡检目录") for page in text[:2])
assert "港口巡检" in text[0]
assert "External navigation omitted" not in "".join(text[:2])
indices = {page.indirect_reference: i + 1 for i, page in enumerate(result.pages)}
destinations = []
for page in result.pages[:2]:
    font = next(iter(page["/Resources"]["/Font"].values())).get_object()
    assert font["/Subtype"] == "/Type3"
    assert b"beginbfchar" in font["/ToUnicode"].get_data()
    targets = []
    for pointer in page["/Annots"]:
        link = pointer.get_object()
        assert link["/Subtype"] == "/Link"
        x0, y0, x1, y1 = link["/Rect"]
        assert x0 < x1 and y0 < y1
        target = link["/Dest"]
        if isinstance(target, str):
            assert target == "Calibration target"
            number = result.get_destination_page_number(result.named_destinations[target]) + 1
        else:
            assert target[1] == "/Fit"
            number = indices[target[0]]
        assert 3 <= number <= 6
        targets.append(number)
    destinations.append(targets)
print(json.dumps(dict(text=text, destinations=destinations), ensure_ascii=False))
