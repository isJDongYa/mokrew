# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently inspect image paint order and transparency after an interactive edit."""

from pathlib import Path
import json
import sys

import pymupdf
import pikepdf


def inspect(path, overlay):
    with pikepdf.open(path) as document:
        page = document.pages[0]
        invocations = [str(args[0]) for args, opcode in pikepdf.parse_content_stream(page) if str(opcode) == 'Do']
        assert invocations[:2] == ['/Shared', '/Shared']
        assert len(invocations) == 2 + int(overlay)
        if overlay:
            image = page.Resources.XObject[invocations[-1]]
            assert (image.Width, image.Height) == (120, 80)
            mask = image.SMask
            assert (mask.Width, mask.Height, mask.BitsPerComponent) == (120, 80, 8)
            assert mask.read_bytes() == (bytes([255])*60 + bytes(60))*80
    with pymupdf.open(path) as doc:
        pix = doc[0].get_pixmap()
        return dict(painted=invocations, pixels=[pix.pixel(x, 370 - y) for x, y in [(267,207), (330,207), (366,207)]])


root = Path(sys.argv[1])
overlaid = inspect(root / 'overlaid-plate.pdf', True)
removed = inspect(root / 'removed-overlay.pdf', False)
assert overlaid['pixels'][0] == (0,187,102)
assert overlaid['pixels'][0] != removed['pixels'][0]
assert overlaid['pixels'][1:] == removed['pixels'][1:]
result = dict(overlaid=overlaid, removed=removed)
(root / 'alpha-result.json').write_text(json.dumps(result, indent=2) + '\n')
print(result)
