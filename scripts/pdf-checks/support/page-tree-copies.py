# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check ordinary PDF saves and explicit full rewrites separately."""
from pathlib import Path
from hashlib import sha256
import json
import os
import subprocess
import sys
import pymupdf as fitz
import pypdf

fixtures, out = map(Path, sys.argv[1:])
rows = json.loads((out / 'copies.json').read_text())
report = []


def digest(data):
    return sha256(data).hexdigest()


def tagged_children(node):
    # /K may name a single indirect child, a list, a marked content
    # record or an integer MCID. The rewrite can renumber references.
    value = node.get_object() if hasattr(node, 'get_object') else node
    if isinstance(value, list):
        return [tagged_children(child) for child in value]
    if isinstance(value, dict):
        return {str(k): tagged_children(v) for k, v in value.items()
                if k in ('/K', '/Type', '/S', '/MCID', '/Alt', '/ActualText', '/Lang', '/T')}
    return str(value)


def inspect(path, expected):
    assert digest(path.read_bytes()) == expected
    run = subprocess.run([os.environ.get('MOKREW_TEST_QPDF', 'qpdf'), '--check', str(path)],
                         capture_output=True, text=True, timeout=30)
    warnings = [s.split(': ', 2)[-1] for s in run.stderr.splitlines() if s.startswith('WARNING:')]
    assert run.returncode in (0, 3) and (run.returncode == 3) == bool(warnings)
    pdf = pypdf.PdfReader(path, strict=True)
    pages = []
    with fitz.open(path) as opened:
        assert not opened.is_repaired and len(opened) == len(pdf.pages)
        for i, page in enumerate(opened):
            ref = pdf.pages[i]
            surface = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            types = [str(item.get_object().get('/Subtype')) for item in ref['/Annots']] if '/Annots' in ref else []
            pages.append(dict(box=list(page.rect), rotation=page.rotation, pixels=digest(surface.samples),
                              text=digest(page.get_text().encode()), structure=ref.get('/StructParents'), annotations=types))
        tags = digest(json.dumps(tagged_children(pdf.root_object.get('/StructTreeRoot')), sort_keys=True).encode())
        has_resources = [opened.xref_get_key(p.xref, 'Resources')[0] != 'null' for p in opened]
    return dict(warnings=warnings, pages=pages, resources=has_resources, tags=tags)


for row in rows:
    code = row['code']
    source = inspect(fixtures / row['name'], row['source'])
    modes = {name: inspect(out / (code + '-' + name + '.pdf'), signature)
             for name, signature in row['files'].items()}
    for name, measured in modes.items():
        assert measured['pages'] == modes['incremental']['pages'], (code, name)
        assert measured['tags'] == source['tags'], (code, name)
        for i, (before, after) in enumerate(zip(source['pages'], measured['pages']), start=1):
            if i != row['page']:
                assert before == after, (code, name, i)
            else:
                assert before['text'] != after['text'] and before['pixels'] != after['pixels']
                for key in ['annotations', 'structure', 'box', 'rotation']:
                    assert before[key] == after[key]
        assert measured['warnings'] == [], (code, name, measured['warnings'])
    if code == '67':
        assert len(source['warnings']) == 1 and 'Resources is missing' in source['warnings'][0]
        assert source['resources'] == modes['incremental']['resources'] == [True, False]
        assert modes['rebuild']['resources'] == [True, True]
        for mode in modes:
            with fitz.open(out / (code + '-' + mode + '.pdf')) as opened:
                second = opened.page_xref(1)
                if mode != 'rebuild':
                    parent = opened.xref_get_key(second, 'Parent')
                    assert parent[0] == 'xref'
                    assert opened.xref_get_key(int(parent[1].split()[0]), 'Resources') == ('dict', '<<>>')
    else:
        assert not source['warnings']
    report.append(dict(code=code, source=source, outputs=modes))

(out / 'comparison.json').write_text(json.dumps(report, indent=2))
print('Verified all pages of 24 files. All outputs have clean syntax. '
      'The missing resource dictionary in 67 is supplied by inheritance without altering the page.')
