"""Prepare matched PDF writer cases and verify the generated files outside the engine."""
import hashlib
import io
import json
import struct
import sys
from pathlib import Path

import pikepdf

action, folder, state, output = sys.argv[1:]
folder, state, output = map(Path, (folder, state, output))
output.mkdir(parents=True, exist_ok=True)
manifest = output / 'writer-inputs.json'
owner = 'Owner for local QA only'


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


def register(kind, data):
    key = 'arch07-writer-' + kind + '-' + sha(data)[:14] + '.pdf'
    path = folder / key
    if not path.exists():
        with path.open('xb') as f:
            f.write(data)
    assert sha(path.read_bytes()) == sha(data)
    return dict(file=key, sha=sha(data))


if action == 'prepare' and not manifest.exists():
    records = {k: register(k, build(k)) for k in ('classic', 'stream', 'hybrid')}
    encrypted = io.BytesIO()
    with pikepdf.open(io.BytesIO(build('classic'))) as doc:
        doc.save(encrypted, encryption=pikepdf.Encryption(owner=owner, user='', R=6, aes=True))
    records['protected'] = register('protected', encrypted.getvalue())
    signed = (state / 'input.txt').read_text().strip()
    records['certified'] = dict(file=signed, sha=sha((folder / signed).read_bytes()))
    manifest.write_text(json.dumps(records, indent=2))

registry = json.loads(manifest.read_text())
inputs = []
for label, spec in registry.items():
    path = folder / spec['file']
    assert sha(path.read_bytes()) == spec['sha']
    with pikepdf.open(path, attempt_recovery=False, password=owner if label == 'protected' else '') as doc:
        assert not doc.check_pdf_syntax()
        inputs.append([sha(page.Contents.read_bytes()) for page in doc.pages])
assert len({tuple(row) for row in inputs}) == 1
if action == 'verify':
    report = json.loads((output / 'writers.json').read_text())
    observations = []
    for case in report['accepted'] + report['signedEdits']:
        file = output / case['file']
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
