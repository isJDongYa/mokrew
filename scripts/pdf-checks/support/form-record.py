# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent checks of file-backed widget styles, multiline text, bounds and values."""
from pathlib import Path
import hashlib
import json
import sys
import pikepdf


def inspect(path):
    with pikepdf.open(path) as doc:
        assert doc.check_pdf_syntax() == []
        fields = {}
        for item in doc.Root.AcroForm.Fields:
            if '/T' not in item:
                continue
            name = str(item.T)
            assert name not in fields
            edge = item.get('/BS', {})
            appearance = item.get('/MK', {})
            fields[name] = {
                'value': str(item.get('/V', '')), 'style': str(edge.get('/S', '')),
                'width': float(edge.get('/W', 0)), 'flags': int(item.get('/Ff', 0)),
                'font': str(item.get('/DA', '')), 'background': [round(255 * float(c)) for c in appearance.get('/BG', [])],
                'keys': sorted(str(k) for k in item.keys())
            }
        return dict(sha256=hashlib.sha256(path.read_bytes()).hexdigest(), fields=fields)


assert len(sys.argv) > 3
inputs = Path(sys.argv[2])
for target in map(Path, sys.argv[3:]):
    source = inspect(inputs / sys.argv[1])
    result = inspect(target)
    a, b = source['fields'], result['fields']
    assert source['sha256'] != result['sha256']
    assert a.keys() == b.keys()
    if target.name == 'styled-next.pdf':
        assert a['overlap'] == b['overlap']
        assert a['next']['style'] == '/S' and a['next']['width'] == 1
        assert b['next']['style'] == '/D' and b['next']['width'] == 2
        assert b['next']['background'] == [255, 237, 187]
        assert b['next']['font'].startswith('/Helv 12 Tf ')
        assert a['next']['value'] == b['next']['value'] == 'Next value'
    elif target.name == 'two-lines.pdf':
        assert a['overlap'] == b['overlap']
        assert not a['next']['flags'] & 4096 and b['next']['flags'] & 4096
        assert b['next']['value'].splitlines() == ['First', 'Second']
    elif target.name == 'number-on-limit.pdf':
        assert a['units_a']['value'] == '2' and float(b['units_a']['value']) == 4
        assert a['units_b']['value'] == b['units_b']['value'] == '3'
        assert '/AA' in b['units_a']['keys']
    else:
        raise ValueError(target)
    target.with_name('independent.json').write_text(json.dumps(dict(source=source, result=result), indent=2))
    print(target.parent.parent.name, 'OK')
