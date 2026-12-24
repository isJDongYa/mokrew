# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent object-level witnesses for the final PDF copies."""
import hashlib
import json
from pathlib import Path
import sys

import pikepdf as pk

samples, impacts, runs = map(Path,sys.argv[1:4])
desktop, optional = map(Path,sys.argv[5:])
evidence = {}


def opened(path):
    doc = pk.open(path, inherit_page_attributes=False, attempt_recovery=False)
    assert not doc.check_pdf_syntax()
    key = path.relative_to(runs) if path.is_relative_to(runs) else path.name
    report = {'sha': hashlib.sha256(path.read_bytes()).hexdigest()}
    evidence[str(key)] = report
    return doc, report


def digest(stream):
    return hashlib.sha256(stream.read_bytes()).hexdigest()


inherited = []
for name in ('input', 'incremental', 'agent'):
    source = samples / 'pdf-57-canal-shared-image-occurrences.pdf' if name == 'input' else impacts / (name+'.pdf')
    pdf, report = opened(source)
    first, second = (page.obj for page in pdf.pages)
    assert first.Parent.objgen == second.Parent.objgen == (2, 0)
    shared = first.Parent.Resources.XObject
    assert list(shared.keys()) == ['/Shared'] and shared.Shared.objgen == (7, 0)
    inherited.append(digest(shared.Shared))
    assert ('/Resources' in first) == (name != 'input') and '/Resources' not in second
    if name != 'input':
        children = first.Resources.XObject
        assert children.Shared.objgen == shared.Shared.objgen
        assert len(children.keys()) == 2
        report['copies'] = {key: ref.objgen for key, ref in children.items()}
    report.update(parent=first.Parent.objgen, parentImage=shared.Shared.objgen, inheritedSHA=inherited[-1],
                  ownResources=['/Resources' in page for page in (first, second)])
assert len(set(inherited)) == 1

for name, value, left in [('first', 'B907', 170), ('second', 'C814', 180)]:
    doc, report = opened(desktop / (name+'.pdf'))
    field, = (x for x in doc.Root.AcroForm.Fields if str(x.T) == 'dispatch')
    assert str(field.V) == value and len(field.Kids) == 2
    widgets = []
    for page, widget, x in zip(doc.pages, field.Kids, [left, 160], strict=True):
        assert widget.Parent.objgen == field.objgen
        assert widget.objgen in [a.objgen for a in page.obj.Annots]
        assert list(widget.Rect) == [x, 278, x+156, 304]
        runs_on_page = [str(args[0]) for args, op in pk.parse_content_stream(widget.AP.N) if str(op) == 'Tj']
        assert runs_on_page == [value]
        widgets.append({'page': page.obj.objgen, 'widget': widget.objgen, 'rect':list(widget.Rect),
                        'appearance': runs_on_page, 'sha': digest(widget.AP.N)})
    report.update(field=field.objgen, value=value, widgets=widgets)

selection = json.loads((optional/'selection.json').read_text())
expected = {item['label']:item['sha'] for item in selection['outputs']}
for label in ('keep', 'author', 'attachment', 'notes'):
    doc, report = opened(optional / (label+'.pdf'))
    assert report['sha']==expected[label]
    assert '/Prev' not in doc.trailer
    assert ('/Author' in doc.docinfo) == (label != 'author')
    assert str(doc.docinfo.Title) == 'untitled'
    attachments = doc.Root.get('/Names', {}).get('/EmbeddedFiles', {}).get('/Names', [])
    assert [str(x) for x in attachments[::2]] == ([] if label == 'attachment' else ['fixture-reading.csv'])
    annotations = [str(obj.Subtype) for page in doc.pages for obj in page.obj.get('/Annots', [])]
    assert annotations == ([] if label == 'notes' else ['/Highlight', '/Text'])
    report.update(metadata=sorted(doc.docinfo.keys()), attachments=len(attachments)//2, annotations=annotations)

(runs / 'revision-witnesses.json').write_text(json.dumps(evidence, indent=2)+'\n')
