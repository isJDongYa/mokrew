# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Inspect saved handoff stages through ZIP and expanded XML names."""
import sys
import hashlib
import io
import json
import posixpath
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

CODES = ('P055', 'P075', 'P080', 'P080Table', 'P095', 'P098', 'P137', 'P138')
RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def sha(data):
    return hashlib.sha256(data).hexdigest()


def contents(data):
    with ZipFile(io.BytesIO(data)) as archive:
        assert archive.testzip() is None
        members = {p: archive.read(p) for p in archive.namelist()}
        assert len(members) == len(archive.namelist())
        return members


def link(parts, host, element, kind):
    directory, leaf = posixpath.split(host)
    relationships = ET.fromstring(parts[f'{directory}/_rels/{leaf}.rels'])
    target, = (r for r in relationships if r.get('Id') == element.get(RID))
    assert target.get('Type').endswith('/' + kind)
    if target.get('TargetMode') == 'External':
        return None, target.get('Target')
    name = posixpath.normpath(posixpath.join(directory, target.get('Target'))).lstrip('/')
    assert name in parts
    return name, None


def chart(parts, page):
    slide = f'ppt/slides/slide{page}.xml'
    host, = ET.fromstring(parts[slide]).findall('.//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart')
    path, _ = link(parts, slide, host, 'chart')
    root = ET.fromstring(parts[path])
    sheet, external = link(parts, path, root.find('.//{*}externalData'), 'package')
    series = []
    for item in root.findall('.//{*}ser'):
        values = [float(v.text) for v in item.findall('.//{*}val//{*}v')]
        series.append([item.findtext('.//{*}tx//{*}v'), values])
    result = dict(chart=path, series=series)
    if sheet:
        cells = contents(parts[sheet])
        rows = ET.fromstring(cells['xl/worksheets/sheet1.xml'])
        values = {c.get('r'): ''.join(c.itertext()) for c in rows.findall('.//{*}c')}
        source = [values['B1'], [float(values[f'B{i}']) for i in (2, 3, 4)]]
        assert source == series[0], (page, source, series)
        result.update(sheet=sheet, source=source)
    else:
        result.update(external=external)
    return result, root


def value(axis, tag):
    return axis.find('.//{*}' + tag).get('val')


def charts(parts, code, step):
    if code == 'P095':
        data, _ = chart(parts, 5)
        assert data['series'] == [['Readings', [42, 38, 50]], ['Prior period', [40, 35, 46]]]
        return data
    first, root = chart(parts, 1 if code == 'P055' else 2)
    if code == 'P055':
        second, linked = chart(parts, 2)
        assert first['series'] == [['Cases', [14, (22, 24, 24, 26)[step], 18]]]
        assert second['external'] == 'source-books/linked-chart-supply.xlsx'
        assert second['series'] == [['Cases', [21, 13, 29]]]
        second['title'] = ''.join(t.text for t in linked.findall('.//{*}title//{*}t'))
        if step >= 2:
            assert second['title'] == 'Linked supply forecast · P055 local'
    elif code.startswith('P080'):
        second, _ = chart(parts, 3)
        assert first['series'] == [['Measured', [42, 41 if step >= 2 else 39, 52]], ['Release floor', [35] * 3]]
        assert second['series'] == [['Reference pressure', [2, 20, 200]]]
        axis = root.find('.//{*}valAx')
        category = root.find('.//{*}catAx')
        assert value(axis, 'axId') == value(category, 'crossAx')
        assert value(category, 'axId') == value(axis, 'crossAx')
        first['scale'] = [float(value(axis, k)) for k in ('min', 'max', 'majorUnit', 'minorUnit')]
        assert first['scale'] == [10 if step else 0, 80 if step else 70, 14 if step == 3 else 10, 5]
        first['dataTable'] = [x.get('val') for x in root.findall('.//{*}dTable/*')]
        assert first['dataTable'] == (['1'] * 4 if code == 'P080Table' else [])
    else:
        second, other = chart(parts, 3)
        assert first['sheet'] == second['sheet'] == 'ppt/embeddings/fixture-chart-1.xlsx'
        assert (first['chart'] == second['chart']) == (code == 'P137')
        header = 'Shared Readings' if code == 'P137' and step >= 2 else 'Readings'
        values = [97 if step else 42, 83 if step == 3 else 38, 50] if code == 'P138' else [42, 38, 50]
        assert first['series'] == second['series'] == [[header, values], ['Prior period', [40, 35, 46]]]
        if code == 'P138':
            second['legend'] = value(other, 'legendPos')
            assert second['legend'] == ('r' if step >= 2 else 'b')
    return [first, second]


def structure(node):
    return node.tag, sorted(node.attrib.items()), (node.text or '').strip(), list(map(structure, node))


def inspect(parts, original, code, step):
    def root(page, data=parts):
        return ET.fromstring(data[f'ppt/slides/slide{page}.xml'])

    if code == 'P095':
        timing = root(5).find('.//{*}timing')
        assert structure(timing) == structure(root(5, original).find('.//{*}timing'))
        nodes = timing.findall('.//{*}cTn')
        assert len(nodes) == 23
        effects = []
        for node in nodes:
            if node.get('nodeType') != 'clickEffect':
                continue
            fade = node.find('.//{*}animEffect')
            effects.append([node.get('id'), node.get('dur'), fade.get('transition'), fade.get('filter'),
                            fade.find('.//{*}spTgt').get('spid')])
        assert effects == [[i, '400', kind, 'fade', '2'] for i, kind in (('17','in'), ('19','none'), ('21','out'))]
        middle, = (node for node in nodes if node.get('id') == '19')
        assert not middle.findall('.//{*}animClr')
        assert middle.findtext('.//{*}attrName') == 'style.opacity'
        advance = int(root(2).find('.//{*}transition').get('advTm'))
        assert advance == (4500 if step >= 2 else 3500)
        assert root(5).find('.//{*}stSnd').get('loop') == '1'
        return dict(timing=len(nodes), cues=effects, advance=advance, chart=charts(parts, code, step))
    if code == 'P075':
        table = root(1).find('.//{*}tbl')
        original_table = root(1, original).find('.//{*}tbl')
        widths = [int(c.get('w')) for c in table.findall('.//{*}gridCol')]
        assert widths == [1676400, 1619250, 1695450, 1285875, 1620000 if step >= 2 else 1409700]
        target = table.findall('{*}tr')[1].findall('{*}tc')[1]
        text = [t.text for t in target.findall('.//{*}t')]
        assert text == ['WEST BAY' + (' 207501000000012345' if step else '') + (' 03' if step == 3 else ''), 'Pressure isolated']
        cells = list(table.iterfind('.//{*}tc'))
        baseline = list(original_table.iterfind('.//{*}tc'))
        assert len(cells) == len(baseline)
        for c, old in zip(cells, baseline):
            assert c.attrib == old.attrib
            if c is not target:
                assert structure(c) == structure(old)
        heights = [r.get('h') for r in table.findall('{*}tr')]
        assert heights == [r.get('h') for r in original_table.findall('{*}tr')]
        return dict(widths=widths, heights=heights, cells=len(cells), text=text)
    if code == 'P098':
        objects = lambda r: [structure(t) for t in r.findall('.//{*}oleObj')]
        for page in (1, 2):
            assert objects(root(page)) == objects(root(page, original))
        shape, = (o for o in root(1).findall('.//{*}graphicFrame') if o.find('.//{*}cNvPr').get('id') == '4')
        offset = shape.find('.//{*}xfrm/{*}off').attrib
        assert offset == {'x': '965265' if step else '750000', 'y': '1943510' if step == 3 else '1800000'}
        assert (' 2098020' in ''.join(root(2).itertext())) == (step >= 2)
        return dict(offset=offset, objects=[len(objects(root(page))) for page in (1, 2)])
    return charts(parts, code, step)


def audit(path, code, inputs, suffix=''):
    original = previous = contents(inputs.read_bytes())
    report = {}
    for i, label in enumerate(('input', 'A', 'B', 'C')):
        raw = (path / (label + suffix + '.pptx') if i else inputs).read_bytes()
        current = contents(raw)
        assert current.keys() == original.keys()
        changed = sorted(k for k in current if current[k] != previous[k])
        assert bool(changed) == bool(i)
        assert all(k.endswith(('.xml', '.xlsx')) for k in changed), changed
        assert all(not k.endswith('.rels') or current[k] == original[k] for k in current)
        report[label] = dict(sha256=sha(raw), changed=changed, observed=inspect(current, original, code, i))
        previous = current
    return report


def verify(directory, code, desktop):
    report = json.loads((directory / 'report.json').read_bytes())
    assert report['code'] == code
    assert [row['step'] for row in report['stages']] == list('ABC')
    phases = {}
    for mode, tail, digest in [('incremental', '', 'to'), ('full', '-full', 'full')]:
        values = phases[mode] = audit(directory, code, directory / 'input.pptx', tail)
        previous = values['input']['sha256']
        assert previous == report['source']
        for stage in report['stages']:
            label = stage['step']
            assert stage[digest] == values[label]['sha256']
            assert sorted(stage['parts']) == values[label]['changed']
            assert previous == stage['from']
            previous = stage['to']
    for label in 'ABC':
        assert phases['incremental'][label]['observed'] == phases['full'][label]['observed']
    for folder in desktop:
        mode = folder.name
        assert folder.parent.name == code
        assert mode in ('inplace', 'saveAs') and mode not in phases
        record = json.loads((folder / 'desktop.json').read_bytes())
        assert record['tree'] == report['tree'] and record['source'] == report['source']
        assert record['mode'] == mode and record['code'] == code
        assert not record.get('error')
        phases[mode] = audit(folder, code, directory / 'input.pptx')
        assert phases[mode] == phases['incremental']
    return phases


if __name__ == '__main__':
    if not __debug__:
        raise RuntimeError('Run Python with assertions enabled.')
    root, *desktop = map(Path, sys.argv[1:])
    assert all(folder.parent.name in CODES for folder in desktop)
    results = {code: verify(root / code, code, [folder for folder in desktop if folder.parent.name == code])
               for code in CODES}
    (root / 'verified.json').write_text(json.dumps(results, ensure_ascii=False) + '\n')
    print('Checked', len(results), 'reference cases,', len(results)*6, 'native packages,', len(desktop)*3, 'desktop packages')
