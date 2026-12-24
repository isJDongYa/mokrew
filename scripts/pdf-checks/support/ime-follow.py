# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify the native 90-degree candidate panel motion and saved embedded font."""
from pathlib import Path
import json
import sys

import numpy as np
from PIL import Image
import pymupdf


def verify(saved):
    log = json.loads((saved / 'pdf-87-native-inline-ime-events.json').read_text())
    assert log['projection']['matrix'] == [0, 1, -1, 0]
    arrows = [event for event in log['events'] if event.get('key') == 'ArrowLeft' and event['trusted']]
    assert len(arrows) >= 2
    geometry = log['geometry']
    left, top, width, height = geometry['capture']
    assert [geometry[phase]['offset'] for phase in ('before', 'moved')] == [1, 0]
    caret = [geometry[phase]['caret'] for phase in ('before', 'moved')]
    assert caret[0]['x'] == caret[1]['x']
    assert abs(caret[0]['y'] - caret[1]['y'] - 19) <= 1

    def panel(phase):
        rgb = np.array(Image.open(saved / ('pdf-ime-native-region-' + phase + '.png')).convert('RGB'))
        sy, sx = rgb.shape[0] / height, rgb.shape[1] / width
        assert sx == sy
        # The native input method highlights its first candidate in blue. Ignore
        # unrelated page colors outside the region around the AX text insertion.
        r, g, b = rgb.transpose(2, 0, 1)
        y, x = np.where((r < 100) & (g > 70) & (g < 160) & (b > 210))
        assert len(y) > 200 * sx * sy
        assert 26 < np.ptp(x) / sx < 52 and 16 < np.ptp(y) / sy < 32
        return dict(x=float(left + (x.max() + x.min()) / (2 * sx)),
                    y=float(top + (y.max() + y.min()) / (2 * sy)), scale=sx)

    first, second = panel('first'), panel('second')
    delta = first['y'] - second['y']
    assert abs(first['x'] - second['x']) <= 1 and abs(delta - 19) <= .5
    assert all(abs(view['x'] - insertion['x']) < 20 and 8 < view['y'] - insertion['y'] < 38
               for view, insertion in zip((first, second), caret))
    records = []
    for kind, expected in [('ime-saved-reopened', '中文'), ('inline-ime-saved', '中文中文')]:
        name = 'pdf-87-native-' + kind + '.pdf'
        with pymupdf.open(saved / name) as doc:
            text = doc[0].get_text()
            # Extraction may separate RIGHT because of the source's fixed gap.
            # Check every glyph and its baseline independently of line grouping.
            chars = [char for block in doc[0].get_text('rawdict')['blocks']
                     for line in block.get('lines', []) for span in line['spans'] for char in span['chars']]
            assert ''.join(char['c'] for char in chars) == 'LEFT ' + expected + ' RIGHTUnchanged footer'
            assert np.ptp([char['origin'][1] for char in chars[:-len('Unchanged footer')]]) < .01
            font = next(item for item in doc[0].get_fonts() if item[3].startswith('HarborFixtureEditable'))
            typ, value = doc.xref_get_key(font[0], 'ToUnicode')
            assert typ == 'xref'
            cmap = doc.xref_stream(int(value.split()[0])).lower()
            assert b'4e2d' in cmap and b'6587' in cmap
            records.append(dict(name=name, text=text, font=font, toUnicode=value))
    evidence = dict(caret=caret, first=first, second=second, movementDIP=delta, outputs=records)
    (saved / 'ime-motion.json').write_text(json.dumps(evidence, ensure_ascii=False, indent=2) + '\n')
    print(saved.parent.name, 'movement DIP', delta)


assert len(sys.argv) > 1
for folder in sys.argv[1:]:
    verify(Path(folder))
