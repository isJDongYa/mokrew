# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent comparison of glyph names, character programs and widths."""
import hashlib
import json
import subprocess
import sys
import tempfile
from pathlib import Path
import pikepdf
from fontTools import t1Lib
from fontTools.pens.recordingPen import RecordingPen

directory = Path(sys.argv[1])
for variant in ('custom', 'missing', 'named'):
    key = 'S03-018-' + variant
    native = json.loads((directory / (key + '.json')).read_text())
    report = []
    for suffix in ('in', 'out'):
        sample = directory / (key + '-' + suffix + '.pdf')
        with pikepdf.open(sample, attempt_recovery=False) as doc:
            font = doc.pages[0].Resources.Font.F2
            differences = font.Encoding.Differences
            encoding = {}
            for item in differences:
                if isinstance(item, int):
                    index = item
                else:
                    encoding[index] = str(item)[1:]
                    index += 1
            program = font.FontDescriptor.FontFile.read_bytes()
            with tempfile.NamedTemporaryFile(suffix='.pfa') as temp:
                temp.write(program)
                temp.flush()
                parsed = t1Lib.T1Font(temp.name)
                glyphs = parsed.getGlyphSet()
                scale = parsed['FontMatrix'][0]
            data = []
            original = native['before']['detail'] if suffix == 'in' else native['reopened']['detail']
            assert len(original['glyphs']) == len(b'TYPE ONE')
            for raw, glyph in zip(b'TYPE ONE', original['glyphs']):
                name = encoding.get(raw, 'space' if raw == 32 else chr(raw))
                assert glyph['glyphName'] == name and glyph['code'] == raw
                width = int(font.Widths[raw - int(font.FirstChar)])
                assert abs(glyph['advance'] - width * 49 / 1000) < 1e-7
                if name not in glyphs:
                    assert raw == 89 and glyph['missingGlyph'] and 'gid' not in glyph
                    data.append(dict(raw=raw, missing=name, width=width))
                    continue
                pen = RecordingPen()
                glyphs[name].draw(pen)
                intrinsic = glyphs[name].width * scale * 1000
                assert abs(intrinsic - width) < 1
                index = list(glyphs).index(name)
                if pen.value:
                    assert glyph['gid'] == index and len(glyph['bounds']) == 4
                else:
                    assert name == 'space'
                data.append(dict(raw=raw, name=name, gid=index, intrinsic=intrinsic,
                                 width=width, operations=len(pen.value)))
        rendered = subprocess.run(['pdftoppm', '-r', '72', '-singlefile', '-png', str(sample)],
                                  check=True, capture_output=True)
        report.append(dict(program=hashlib.sha256(program).hexdigest(), codes=data,
                           raster=hashlib.sha256(rendered.stdout).hexdigest()))
    assert report[0] == report[1]
    (directory / (key + '-independent.json')).write_text(json.dumps(report, indent=2))
    print(key, len(report[0]['codes']), 'glyphs preserved')
