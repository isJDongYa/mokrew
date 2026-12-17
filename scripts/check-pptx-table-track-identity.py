"""Inspect physical PML grid identities separately from the PPTX engine."""
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
from sys import argv
from zipfile import ZipFile

from lxml import etree as xml

fixtures, schemas, out, history = map(Path, argv[1:])
parser = xml.XMLParser(resolve_entities=False, no_network=True, remove_comments=True)
validators = [xml.XMLSchema(xml.parse(schemas / edition / 'pml.xsd', parser)) for edition in ('ET', 'IT')]
part = 'ppt/slides/slide1.xml'
a = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
a16 = '{http://schemas.microsoft.com/office/drawing/2014/main}'
p = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
markers = {'rowId': '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}', 'colId': '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}'}


def package(path, expected):
    assert sha256(path.read_bytes()).hexdigest() == expected, path
    with ZipFile(path) as archive:
        assert archive.testzip() is None
        return {name: archive.read(name) for name in archive.namelist() if not name.endswith('/')}


def value(node):
    return node.tag, dict(node.attrib), node.text or '', list(map(value, node))


def track(node, key):
    entries = [el for el in node.findall(a + 'extLst/' + a + 'ext') if el.get('uri', '').upper() == markers[key]]
    if not entries:
        return None
    assert len(entries) == 1
    targets = entries[0].findall(a16 + key)
    assert len(targets) == 1
    val = int(targets[0].get('val'))
    assert 0 <= val < 2**32
    return val


def inspect(parts, case, phase):
    doc = xml.fromstring(parts[part], parser)
    for validate in validators:
        validate.assertValid(doc)
    targets = [f for f in doc.iter(p + 'graphicFrame') if f.find(p + 'nvGraphicFramePr/' + p + 'cNvPr').get('id') == case['shapeId']]
    assert len(targets) == 1
    frame = targets[0]
    table = frame.find('.//' + a + 'tbl')
    rows = table.findall(a + 'tr')
    columns = table.find(a + 'tblGrid').findall(a + 'gridCol')
    grid = [[value(c) for c in tr.findall(a + 'tc')] for tr in rows]
    values = {'rows': [track(r, 'rowId') for r in rows], 'columns': [track(c, 'colId') for c in columns]}
    assert values == case[phase]
    assert all(len(row) == len(columns) for row in grid)
    for seq in values.values():
        if phase == 'after':
            assert None not in seq and len(set(seq)) == len(seq)
    if case['id'] == 'P201':
        attrs = frame.find('.//' + a + 'graphicFrameLocks').attrib
        assert all(attrs.get(flag) == 'true' for flag in ('noMove', 'noChangeAspect', 'noDrilldown'))
        assert all((attrs.get(flag) == 'true') == (phase == 'before') for flag in ('noResize', 'noSelect'))
    return grid, [int(c.get('w')) for c in columns], [int(r.get('h')) for r in rows]


def verify(case):
    base = out if case['id'] == 'mixed' else fixtures
    parts = package(base / case['source'], case['input'])
    cells, widths, heights = inspect(parts, case, 'before')
    assert len(cells) * len(widths) == case['trackedCells']
    assert len(case['writes']) == 2
    for saved in case['writes']:
        actual = package(out / saved['file'], saved['sha256'])
        assert parts.keys() == actual.keys()
        assert [name for name in parts if parts[name] != actual[name]] == [part]
        rows, cols, sizes = inspect(actual, case, 'after')
        assert [row[1:] for row in rows] == cells + [cells[0]], case['id']
        assert sizes == heights + [heights[0]]
        assert cols[2:] == widths[1:] and sum(cols[:2]) == widths[0]
        for axis, offset in [('rows', 0), ('columns', 1)]:
            for index, identity in enumerate(case['before'][axis]):
                if identity is None:
                    continue
                position = -1 if axis == 'rows' and index == 0 else index + offset
                assert case['after'][axis][position] == identity


cases = [loads(path.read_text()) for path in sorted(out.glob('P???.json')) + [out/'mixed.json']]
assert len(cases) == 13
for case in cases:
    verify(case)
adverse = {}
for tag in ['row', 'column']:
    for defect in ['duplicate', 'negative', 'overflow', 'decimal', 'missing', 'repeated', 'namespace']:
        name = tag + '-' + defect
        data = (out / (name + '.pptx')).read_bytes()
        adverse[name] = sha256(data).hexdigest()
adapters = {}
for code, command in [('PC-191','moveTableRow'), ('PC-192','duplicateTableRow')]:
    for route in ['command', 'tool']:
        key = code + '-' + route
        data = loads((history / (key + '.json')).read_text())
        assert data['command'] == 'presentation.' + command and data['route'] == route
        assert data['changedParts'] == [part] and data['revisions'] == [1, 2, 3, 4, 1]
        assert data['before'] != data['changed']
        adapters[key] = {k: data[k] for k in ('command', 'input', 'output', 'revisions', 'changedParts')}
report = {'cases': cases, 'adverse': adverse, 'adapters': adapters}
(out / 'standard-table-identity.json').write_text(dumps(report, ensure_ascii=False, indent=2) + '\n')
print(len(cases), sum(c['trackedCells'] for c in cases), sum(w['checked'] for c in cases for w in c['writes']),
      len(cases) * 6, len(adverse), len(adapters))
