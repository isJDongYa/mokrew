# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check c15 series roles, visible legacy data and actual workbook cells."""
from collections import Counter
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from pathlib import Path, PurePosixPath
from posixpath import normpath
from zipfile import ZipFile
import json
import re
import sys

from lxml import etree as X

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

out, installed, alternate = map(Path, sys.argv[1:4])
schemas = Schemas(installed, alternate, 'T')
source = json.loads((out / 'input-hashes.json').read_text())['pptx-07-tables-and-charts.pptx']
keys = dict(area='OX-020', bar='OX-021', horizontal='OX-021', bubble='OX-022', line='OX-024',
            radar='OX-026', scatter='OX-027', surface='OX-029')
chart = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
filter_ns = 'http://schemas.microsoft.com/office/drawing/2012/chart'
rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
c, c15 = '{' + chart + '}', '{' + filter_ns + '}'
stats = Counter()


def validator(profile):
    # Bind the local extension members to the actual c:CT_*Ser declarations.
    # The chart schemas' lax wildcard alone does not check their internals.
    setup = X.Element('{http://www.w3.org/2001/XMLSchema}schema', nsmap={'c': chart, 'xs': 'http://www.w3.org/2001/XMLSchema'},
                      targetNamespace=filter_ns, elementFormDefault='qualified')
    xs = '{http://www.w3.org/2001/XMLSchema}'
    X.SubElement(setup, xs + 'import', namespace=chart,
                 schemaLocation='dml-chart.xsd')
    for kind in keys:
        if kind == 'horizontal':
            continue
        wrapper = X.SubElement(setup, xs + 'element', name='filtered' + kind.title() + 'Series')
        sequence = X.SubElement(X.SubElement(wrapper, xs + 'complexType'), xs + 'sequence')
        X.SubElement(sequence, xs + 'element', name='ser', type='c:CT_' + kind.title() + 'Ser')
    parser, _ = schemas.profiles[profile]
    return X.XMLSchema(X.fromstring(X.tostring(setup),parser))


def relation(pkg, path, rid, name):
    part = PurePosixPath(path)
    rels = X.fromstring(pkg.read(str(part.parent / '_rels' / (part.name + '.rels'))))
    [match] = [node for node in rels if node.get('Id') == rid]
    assert match.get('Type') == rel + '/' + name and match.get('TargetMode', 'Internal') == 'Internal'
    return normpath(str(part.parent / match.get('Target')))


def compare_cache(series, sheet, kind):
    roles = ['tx', 'xVal', 'yVal'] if kind in ('scatter', 'bubble') else ['tx', 'cat', 'val']
    if kind == 'bubble':
        roles.append('bubbleSize')
    for role in roles:
        [ref] = series.find(c + role)
        formula = ref.find(c + 'f').text
        col, lo, hi = re.fullmatch(r'Sheet1!\$([A-Z]+)\$(\d+)(?::\$\1\$(\d+))?', formula).groups()
        cache = ref[1]
        assert cache.tag in [c + 'numCache', c + 'strCache']
        pts = cache.findall(c + 'pt')
        assert len(pts) == int(cache.find(c + 'ptCount').get('val')) == int(hi or lo) - int(lo) + 1
        for index, pt in enumerate(pts):
            assert index == int(pt.get('idx'))
            cell = sheet[col + str(index + int(lo))]
            assert pt.find(c + 'v').text == cell
            stats['cell-bindings'] += 1
        stats['formulas'] += 1


def read_file(record, stage, entry, validators, folder=out):
    path = folder / entry['file']
    assert entry['sha256'] == sha256(path.read_bytes()).hexdigest()
    kind = 'bar' if record['kind'] == 'horizontal' else record['kind']
    with ZipFile(path) as pkg:
        owner, part, workbook = record['owner'], record['part'], record['workbook']
        slide = X.fromstring(pkg.read(owner))
        [frame] = slide.xpath('//*[local-name()="graphicFrame"][.//*[local-name()="cNvPr"]/@id=$id]', id=record.get('shape','9001'))
        rid = frame.find('.//' + c + 'chart').get('{' + rel + '}id')
        assert relation(pkg, owner, rid, 'chart') == part
        assert sha256(pkg.read(part)).hexdigest() == entry['chart']
        root = X.fromstring(pkg.read(part))
        rid = root.find(c + 'externalData').get('{' + rel + '}id')
        assert relation(pkg, part, rid, 'package') == workbook
        assert sha256(pkg.read(workbook)).hexdigest() == entry['workbook']
        with ZipFile(BytesIO(pkg.read(workbook))) as book:
            sheet = X.fromstring(book.read('xl/worksheets/sheet1.xml'))
            cells = {item.get('r'): ''.join(item.itertext()) for item in sheet.findall('.//{*}c')}
        for check in validators:
            check.assertValid(root)
            stats['chart-xsd'] += 1
        plot = root.find(c + 'chart/' + c + 'plotArea/' + c + kind + 'Chart')
        assert plot is not None
        members = {}
        hidden = []
        for wrapper in plot.findall(c + 'extLst/' + c + 'ext'):
            assert wrapper.get('uri') == '{02D57815-91ED-43cb-92C2-25804820EDAC}'
            [filtered] = wrapper
            assert filtered.tag == c15 + 'filtered' + kind.title() + 'Series'
            [ser] = filtered
            assert ser.tag == c15 + 'ser'
            for check in validators:
                check.assertValid(filtered)
                duplicate = deepcopy(filtered)
                duplicate.append(deepcopy(ser))
                assert not check.validate(duplicate)
                wrong = deepcopy(filtered)
                wrong[0].tag = c + 'ser'
                assert not check.validate(wrong)
                stats['filtered-xsd'] += 1
                stats['negative-xsd'] += 2
            native = deepcopy(ser)
            native.tag = c + 'ser'
            hidden.append(native)
        visible = plot.findall(c + 'ser')
        index = lambda item: int(item.find(c + 'idx').get('val'))
        assert [index(el) for el in visible] == [i for i in range(4) if i not in stage['hidden']]
        assert [index(el) for el in hidden] == stage['hidden']
        for item in visible + hidden:
            assert index(item) == int(item.find(c + 'order').get('val'))
            compare_cache(item, cells, kind)
            members[index(item)] = X.tostring(item, method='c14n', exclusive=True)
        assert sorted(members) == [0, 1, 2, 3]
        stats['hidden'] += len(hidden)
        stats['visible'] += len(visible)
        stats['files'] += 1
        return members


def verify(kind, validators):
    record = json.loads((out / (kind + '.json')).read_text())
    assert record['original'] == source
    assert [step['hidden'] for step in record['steps']] == [[], [0, 3], [1, 2], []]
    baseline = None
    for stage in record['steps']:
        assert len(stage['writes']) == 2
        for entry in stage['writes']:
            result = read_file(record, stage, entry, validators)
            if baseline is None:
                baseline = result
            assert result == baseline
    assert len({entry['workbook'] for stage in record['steps'] for entry in stage['writes']}) == 1
    return dict(id=keys[kind], **record)


validators = [validator(profile) for profile in 'EI']
checks = [verify(kind, validators) for kind in keys]
print(stats)
(out / 'standard-chart-filters.json').write_text(json.dumps(dict(archives=schemas.archives,totals=stats, records=checks), indent=1) + '\n')

# Optional independent audit of an existing native desktop run.
if len(sys.argv) > 4:
    folder = Path(sys.argv[4])
    desktop = json.loads((folder / 'standard-chart-filters-desktop.json').read_text())
    assert desktop['source'] == source
    assert set(desktop['cases']) == set(keys) - {'bar', 'line'}
    assert len(desktop['outputs']) == 2
    stats.clear()
    for kind, row in desktop['cases'].items():
        assert row['draft'] == row['hidden'] == row['reopened']
        assert row['before'] == row['restored'] != row['hidden']
        baseline = None
        for entry, hidden in zip(desktop['outputs'], ([0, 3], [])):
            with ZipFile(folder / entry['file']) as pkg:
                part = row['part']
                root = X.fromstring(pkg.read(part))
                rid = root.find(c + 'externalData').get('{' + rel + '}id')
                workbook = relation(pkg, part, rid, 'package')
                [owner] = [name for name in pkg.namelist() if name.startswith('ppt/slides/') and name.endswith('.xml')
                           and X.fromstring(pkg.read(name)).xpath('//*[local-name()="graphicFrame"][.//*[local-name()="cNvPr"]/@id=$id]', id=row['id'])]
                record = dict(kind=kind, owner=owner, part=part, workbook=workbook, shape=row['id'])
                saved = dict(**entry, chart=sha256(pkg.read(part)).hexdigest(), workbook=sha256(pkg.read(workbook)).hexdigest())
                row.setdefault('checks', []).append(dict(**record, hidden=hidden, chartDigest=saved['chart'],
                    workbookDigest=saved['workbook'], file=entry['file']))
            result = read_file(record, dict(hidden=hidden), saved, validators, folder)
            if baseline is None:
                baseline = result
            assert result == baseline
        assert row['checks'][0]['workbookDigest'] == row['checks'][1]['workbookDigest']
    stats['chart-states'] = stats.pop('files')
    stats['files'] = 2
    print(stats)
    (out / 'standard-chart-filters-desktop.json').write_text(json.dumps(dict(totals=stats, **desktop), ensure_ascii=False, indent=1) + '\n')
