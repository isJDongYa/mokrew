# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check the actual image, annotation and page graph, plus every incremental xref entry."""
import hashlib
import json
import sys
from pathlib import Path

import pikepdf

source, out, dest = map(Path, sys.argv[1:4])
evidence = json.loads((out/"graph.json").read_text())
agent = json.loads((out/"agent.json").read_text())
assert evidence["build"] == agent["build"] == sys.argv[4]
original = source/evidence["file"]


def digest(data):
    return hashlib.sha256(data).hexdigest()


def positions(pdf):
    return {f"{n} {g}": slot.offset for (n, g), slot in pdf.get_xref_table().items() if slot.type == 1}


def raw(obj):
    if isinstance(obj, pikepdf.Array):
        obj, = obj
    return digest(obj.read_raw_bytes())


def calls(page):
    return [page.Resources.XObject[v[0]] for v, op in pikepdf.parse_content_stream(page) if str(op) == 'Do']


base = original.read_bytes()
assert digest(base) == evidence["source"]
with pikepdf.open(original, attempt_recovery=False) as pdf:
    offsets = positions(pdf)
    old = raw(calls(pdf.pages[0])[0])
    other = raw(pdf.pages[1].Contents)
    assert {raw(stream) for page in pdf.pages for stream in calls(page)} == {old}

checks = {}
plans = {o['key']: o['disposition'] for o in evidence['plans']['incremental']['objects']}
for name in ('incremental', 'agent', 'full', 'omitted', 'old', 'transferred'):
    filename = name + '.pdf'
    path = out/filename
    data = path.read_bytes()
    assert digest(data) == (agent['digest'] if name == 'agent' else evidence['files'][filename])
    with pikepdf.open(path, attempt_recovery=False) as pdf:
        assert not pdf.check_pdf_syntax()
        assert len(pdf.pages) == 2
        index = 1 if name == 'transferred' else 0
        page, other_page = pdf.pages[index], pdf.pages[1-index]
        left, right = calls(page)
        remaining, = calls(other_page)
        assert left.objgen == remaining.objgen and right.objgen != left.objgen
        assert raw(left) == old and raw(right) != old and raw(other_page.Contents) == other
        assert len(page.Annots) == 1 and not other_page.get('/Annots')
        a = page.Annots[0]
        assert a.P.objgen == page.objgen and str(a.Contents) == 'Active witness'
        assert str(a.Subtype) == '/Text' and a.AP.N.read_bytes()
        actual = positions(pdf)
        assert len(actual) == len(pdf.get_xref_table()) == int(pdf.trailer.Size) - 1
        report = dict(digest=digest(data), images=[x.objgen for x in (left, right, remaining)],
                      annotation=a.objgen, appearance=a.AP.N.objgen, offsets=actual)
        if name in ('incremental', 'agent'):
            assert data.startswith(base) and set(actual) == set(plans)
            for key, offset in actual.items():
                assert data[offset:].startswith((key + ' obj').encode('ascii'))
                if plans[key] == 'reuse':
                    assert offsets[key] == offset
                else:
                    assert plans[key] == 'encode' and offset >= len(base)
            assert a.objgen == (10, 0) and a.AP.N.objgen == (11, 0)
        elif name in ('full', 'omitted'):
            assert not data.startswith(base) and len(actual) == 11 and b'/Obsolete' not in data
        else:
            assert pdf.Root.Pages.Kids.objgen == (15, 0) and page.Resources.objgen == (12, 0)
            assert page.Annots.objgen == (13, 0) and page.Contents.objgen == (14, 0)
            assert [p.objgen for p in pdf.Root.Pages.Kids] == [(3, 0), (4, 0)]
            report.update(page=page.objgen, contentArray=page.Contents.objgen,
                          resources=page.Resources.objgen, annots=page.Annots.objgen)
        checks[filename] = report

(dest/'physical.json').write_text(json.dumps(dict(build=agent['build'], checks=checks), indent=2)+'\n')
print('Checked all active xref offsets in both incremental files and all six cold page graphs.')
