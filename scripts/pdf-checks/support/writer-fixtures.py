# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Match the registered writer controls without modifying the source directory."""
import hashlib
import io
import json
from pathlib import Path
import struct
import sys

import pikepdf

action, samples, signed, destination = sys.argv[1:]
assert action in ('prepare','verify')
folder, output = Path(samples).resolve(strict=True), Path(destination).resolve()
assert not output.is_relative_to(folder)
output.mkdir(parents=True, exist_ok=True)
manifest = output / 'writer-inputs.json'
owner = 'Owner for local QA only'


def inside(base, name):
    assert Path(name).name == name and name.endswith('.pdf')
    path = (base / name).resolve(strict=True)
    assert path.parent == base
    return path


def sha(buf):
    return hashlib.sha256(buf).hexdigest()


def table(document, entries, extra=b''):
    offset = document.tell()
    document.write(b'xref\n0 %d\n' % len(entries))
    for pos in entries:
        document.write(b'0000000000 65535 f \n' if not pos else b'%010d 00000 n \n' % pos)
    document.write(b'trailer\n<< /Size %d /Root 1 0 R %s >>\n' % (len(entries), extra))
    return offset


def build(kind):
    # This unsigned control carries the two plain title streams from the
    # independently certified fixture. It has no signatures or form widgets.
    data = io.BytesIO()
    data.write(b'%PDF-1.7\n%\xfa\xd3\xca\xdb\n')
    entries = [0]

    def add(body):
        entries.append(data.tell())
        data.write(b'%d 0 obj\n%s\nendobj\n' % (len(entries) - 1, body))

    add(b'<< /Type /Catalog /Pages 2 0 R >>')
    add(b'<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] >>')
    for page in (1, 2):
        add(b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] '
            b'/Resources << /Font << /F1 7 0 R >> >> /Contents %d 0 R >>' % (4 + page))
    for page in (1, 2):
        stream = b'BT /F1 17 Tf 55 660 Td (LOCAL TEST 417 PAGE %d) Tj ET' % page
        add(b'<</Length %d>>\nstream\n%s\nendstream' % (len(stream), stream))
    add(b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')
    if kind == 'classic':
        pos = table(data, entries)
    else:
        pos = data.tell()
        xref = b''.join(struct.pack('>BIH', int(n > 0), n, 0 if n else 65535) for n in entries + [pos])
        add(b'<< /Type /XRef /Size 9 /Root 1 0 R /W [1 4 2] /Length %d >>\nstream\n%s\nendstream' % (len(xref), xref))
        if kind == 'hybrid':
            pos = table(data, entries, b'/XRefStm %d' % pos)
    data.write(b'startxref\n%d\n%%%%EOF\n' % pos)
    return data.getvalue()


def registered(kind, digest):
    name = 'arch07-writer-' + kind + '-' + digest[:14] + '.pdf'
    assert sha(inside(folder,name).read_bytes()) == digest
    return dict(file=name,sha=digest)


# AES encryption uses a random salt. Reuse the original, byte-identified control.
registry = {kind:registered(kind,sha(build(kind))) for kind in ('classic','stream','hybrid')}
registry['protected'] = registered('protected','ff4f5aed8bc805b4a222d72d235158069f2387f5b65a5214e8d7dfcf2fa00e72')
registry['certified'] = dict(file=signed,sha=sha(inside(folder,signed).read_bytes()))
inputs = []
for label, spec in registry.items():
    path = inside(folder,spec['file'])
    assert sha(path.read_bytes()) == spec['sha']
    with pikepdf.open(path, attempt_recovery=False, password=owner if label == 'protected' else '') as doc:
        assert not doc.check_pdf_syntax()
        assert len(doc.pages) == 2 and doc.is_encrypted == (label == 'protected')
        if label == 'certified':
            assert doc.Root.Perms.DocMDP.Reference[0].TransformParams.P == 2
            field = doc.Root.AcroForm.Fields[1]
            assert field.objgen == (10,0) and str(field.T) == 'Approved'
            assert str(field.V) == str(field.AS) == '/Off'
        inputs.append([sha(page.Contents.read_bytes()) for page in doc.pages])
assert len({tuple(row) for row in inputs}) == 1
if action == 'prepare':
    manifest.write_text(json.dumps(registry,indent=2)+'\n')
else:
    assert json.loads(manifest.read_text()) == registry
    report = json.loads((output / 'writers.json').read_text())
    assert report['inputs'] == registry
    assert {row['label'] for row in report['accepted']} == set(registry) - {'certified'}
    assert len(report['accepted']) == 4
    assert [row['approved'] for row in report['signedEdits']] == ['Yes','Off','Yes']
    observations = []
    for case in report['accepted'] + report['signedEdits']:
        file = inside(output,case['file'])
        assert sha(file.read_bytes()) == case['sha']
        protected = case.get('label') == 'protected'
        with pikepdf.open(file, attempt_recovery=False, password=owner if protected else '') as doc:
            assert not doc.check_pdf_syntax()
            assert doc.is_encrypted == protected
            first, second = (page.Contents.read_bytes() for page in doc.pages)
            assert sha(second) == inputs[0][1]
            if 'approved' in case:
                assert sha(first) == inputs[0][0]
                widget = next(f for f in doc.Root.AcroForm.Fields if str(f.T) == 'Approved')
                assert widget.V == widget.AS and str(widget.V) == '/' + case['approved']
            else:
                assert b'LOCAL TEST 418 PAGE 1' in first
            observations.append(dict(file=file.name, encrypted=doc.is_encrypted,
                                     streams=[sha(first), sha(second)], pages=len(doc.pages)))
    (output / 'writer-independent.json').write_text(json.dumps(observations, indent=2))
print('Matched two page streams:', len(inputs), 'inputs', action)
