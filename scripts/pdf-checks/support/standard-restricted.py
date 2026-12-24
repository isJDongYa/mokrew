# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify individual context checks against the on-disk revisions."""
from hashlib import sha256
from pathlib import Path
import json
import sys
import pikepdf

directory = Path(sys.argv[1])


def digest(data):
    return sha256(data).hexdigest()


def inspect(case, phase):
    expected = case[phase]
    path = directory / (expected + '-' + phase + '.pdf')
    data = path.read_bytes()
    assert digest(data) == expected
    with pikepdf.Pdf.open(path, attempt_recovery=False, inherit_page_attributes=False) as pdf:
        node = pdf.get_object((case['n'], 0))
        assert node is not None
        for part in case['path'][:-1]:
            node = node['/' + part]
        key = '/' + case['key']
        if phase in ('repaired', 'retained'):
            assert pdf.Root.XXFieldProbe is True
        else:
            assert '/XXFieldProbe' not in pdf.Root
        if phase in ('base', 'repaired'):
            assert key not in node
            return data, None
        assert key in node
        value = node[key]
        if isinstance(value, pikepdf.Stream):
            contents = value.stream_dict.unparse() + b'\x00' + value.read_raw_bytes()
        elif isinstance(value, pikepdf.Object):
            contents = value.unparse(resolved=True)
        else:
            contents = repr(value).encode()
        return data, dict(objgen=list(getattr(value, 'objgen', (0, 0))), digest=digest(contents))


def verify(case):
    source, _ = inspect(case, 'base')
    original, val = inspect(case, 'input')
    assert original.startswith(source)
    assert inspect(case, 'untouched') == (original, val)
    if not case.get('protected'):
        retained, check = inspect(case, 'retained')
        assert check == val and retained.startswith(original)
        repaired, _ = inspect(case, 'repaired')
        assert repaired.startswith(retained)
    return val


confirmed = {}
for report in sorted(directory.glob('*.json')):
    if report.name in ('independent.json', 'input-hashes.json'):
        continue
    record = json.loads(report.read_bytes())
    confirmed[report.stem] = verify(record)
(directory / 'independent.json').write_text(json.dumps(
    dict(pikepdf=pikepdf.__version__, recovery=False, confirmed=confirmed), indent=2))
print('verified', len(confirmed))
