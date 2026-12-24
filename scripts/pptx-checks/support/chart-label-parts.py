# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent label extension specimens and checks of legacy and modern bindings."""
from collections import Counter
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import json
import re
import sys

from lxml import etree as X
sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

ns = dict(c='http://schemas.openxmlformats.org/drawingml/2006/chart',
          a='http://schemas.openxmlformats.org/drawingml/2006/main',
          c14='http://schemas.microsoft.com/office/drawing/2007/8/2/chart',
          c15='http://schemas.microsoft.com/office/drawing/2012/chart')
c, a, old, new = ['{' + uri + '}' for uri in ns.values()]
filter_uri = '{02D57815-91ED-43CB-92C2-25804820EDAC}'
label_uri = '{CE6537A1-D6FC-4F65-9D91-7224C49458BB}'
inverse_uri = '{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}'
entries = {18:'datalabelsRange', 19:'dlblFieldTable', 30:'formulaRef', 31:'fullRef', 32:'layout',
           33:'leaderLines', 34:'levelRef', 37:'showDataLabelsRange', 38:'showLeaderLines', 39:'spPr',
           40:'tx', 41:'xForSave', 42:'invertSolidFillFmt'}
digest = lambda payload: sha256(payload).hexdigest()
sub = X.SubElement


def extension(parent, name, uri=label_uri):
    ns = old if uri == inverse_uri else new
    lst = parent.find(c + 'extLst')
    if lst is None:
        lst = sub(parent, c + 'extLst')
    return sub(sub(lst, c + 'ext', uri=uri), ns + name,
               nsmap={'c14':old[1:-1]} if ns == old else {'c15':new[1:-1]})


def rich(parent, text, guid=None):
    body = sub(parent, c + 'rich')
    sub(body, a + 'bodyPr')
    paragraph = sub(body, a + 'p')
    node = sub(paragraph, a + 'fld', id=guid, type='CELLREF') if guid else sub(paragraph, a + 'r')
    sub(node, a + 't').text = text


def cache(parent, name, values):
    node = sub(parent, new + name)
    sub(node, c + 'ptCount', val=str(len(values)))
    for i, value in reversed(list(enumerate(values))):
        sub(sub(node, c + 'pt', idx=str(i)), c + 'v').text = value


def add_labels(series, index):
    for name, role in [('cat', 'strRef'), ('tx', 'strRef'), ('val', 'numRef')]:
        source = series.find(c + name + '/' + c + role)
        for key in (['formulaRef', 'fullRef'] if name == 'val' else ['levelRef', 'fullRef']):
            sub(extension(source, key, filter_uri), new + 'sqref').text = source.find(c + 'f').text
    labels = X.Element(c + 'dLbls')
    series.insert(series.index(series.find(c + 'cat')), labels)
    point = sub(labels, c + 'dLbl')
    sub(point, c + 'idx', val='1')
    guid = '{00000000-0000-4000-8000-00000000000' + str(index) + '}'
    rich(sub(point, c + 'tx'), 'B', guid)
    sub(point, c + 'showVal', val='0')
    extension(point, 'showDataLabelsRange').set('val', '0')
    entry = sub(extension(point, 'dlblFieldTable'), new + 'dlblFTEntry')
    sub(entry, new + 'txfldGUID').text = guid
    sub(entry, new + 'f').text = 'Sheet1!$A$3'
    cache(entry, 'dlblFieldTableCache', ['B'])
    defaults = sub(labels, c + 'dLbl')
    sub(defaults, c + 'idx', val='2')
    rich(sub(defaults, c + 'tx'), 'C, Team ' + str(index))
    extension(defaults, 'xForSave').set('val', '1')
    sub(labels, c + 'showVal', val='1')
    sub(labels, c + 'showLeaderLines', val='0')
    sub(sub(extension(labels, 'leaderLines'), c + 'spPr'), a + 'ln', w=str(12700 + index))
    extension(labels, 'showLeaderLines').set('val', '1')
    extension(labels, 'showDataLabelsRange').set('val', '1')
    rich(extension(labels, 'tx'), 'Team ' + str(index))
    for target in [point,labels]:
        geom = sub(extension(target, 'spPr'), a + 'prstGeom', prst='ellipse' if target is point else 'roundRect')
        sub(geom, a + 'avLst')
        manual = sub(extension(target, 'layout'), c + 'manualLayout')
        for key, val in [('x','0.2'),('y','0.3'),('w','0.15'),('h','0.07')]:
            sub(manual, c + key, val=val)
    extra = extension(series, 'datalabelsRange', filter_uri)
    sub(extra, new + 'f').text = 'Sheet1!$A$2:$A$5'
    cache(extra, 'dlblRangeCache', ['A','B','C','D'])
    inverse = extension(series, 'invertSolidFillFmt', inverse_uri)
    sub(sub(sub(inverse, old + 'spPr'), a + 'solidFill'), a + 'srgbClr', val='DB15F' + str(index))


def replace(payload, path, xml):
    output = BytesIO()
    with ZipFile(BytesIO(payload)) as pkg, ZipFile(output, 'w', compression=ZIP_DEFLATED) as target:
        for name in pkg.namelist():
            target.writestr(name, xml if name == path else pkg.read(name))
    return output.getvalue()


def plan(folder, out, tracking):
    out.mkdir(exist_ok=True)
    record = json.loads((folder / 'bar.json').read_text())
    base = (folder / 'bar.pptx').read_bytes()
    assert digest(base) == record['sha256']
    part, workbook = record['part'], record['workbook']
    with ZipFile(BytesIO(base)) as pkg:
        root = X.fromstring(pkg.read(part))
        book_bytes = pkg.read(workbook)
    sheet_path = 'xl/worksheets/sheet1.xml'
    with ZipFile(BytesIO(book_bytes)) as book:
        sheet = X.fromstring(book.read(sheet_path))
    for i, ser in enumerate(root.findall('.//' + c + 'barChart/' + c + 'ser')):
        cell = chr(ord('B') + 2*i) + '2'
        value = str(-3 - i)
        sheet.find('.//{*}c[@r="' + cell + '"]/{*}v').text = value
        ser.find('c:val/c:numRef/c:numCache/c:pt[@idx="0"]/c:v', ns).text = value
        add_labels(ser, i)
    book_bytes = replace(book_bytes, sheet_path, X.tostring(sheet))
    source = replace(replace(base, workbook, book_bytes), part, X.tostring(root))
    flag = b'chartTrackingRefBased val="1"'
    with ZipFile(BytesIO(source)) as pkg:
        props = pkg.read('ppt/presProps.xml')
    assert props.count(flag) == 1
    if not tracking:
        source = replace(source,'ppt/presProps.xml',props.replace(flag,b'chartTrackingRefBased val="0"'))
    (out / 'labels.pptx').write_bytes(source)
    # Add a sixth worksheet row before opening the overlap specimen.
    namespace = '{' + X.QName(sheet).namespace + '}'
    row = sub(sheet.find(namespace+'sheetData'),namespace+'row',r='6')
    sub(sub(row,namespace+'c',r='F6',t='n'),namespace+'v').text = '91'
    dimension = sheet.find(namespace+'dimension')
    if dimension is not None:
        dimension.set('ref','A1:H6')
    larger = replace(book_bytes,sheet_path,X.tostring(sheet))
    overlap = replace(source,workbook,larger)
    (out / 'overlap.pptx').write_bytes(overlap)
    descriptor = dict(tracking=tracking,overlap=digest(overlap),original=record['sha256'], sha256=digest(source), part=part, workbook=workbook, bookSHA=digest(book_bytes))
    (out / 'labels.json').write_text(json.dumps(descriptor) + '\n')


def schema(profile, edition):
    # Attach the tested extension declarations to the official chart and DrawingML schemas.
    xs = '{http://www.w3.org/2001/XMLSchema}'
    root = X.Element(xs + 'schema', nsmap={'xs':xs[1:-1], 'c':ns['c'], 'a':ns['a']},
                     targetNamespace=ns[edition], elementFormDefault='qualified')
    for prefix, file in [('c','dml-chart.xsd'),('a','dml-main.xsd')]:
        sub(root, xs + 'import', namespace=ns[prefix], schemaLocation=file)
    def declare(name, parent=root):
        return sub(sub(sub(parent, xs + 'element', name=name), xs + 'complexType'), xs + 'sequence')
    def field(parent, name, kind='xs:string', **other):
        sub(parent, xs + 'element', name=name, type=kind, **other)
    if edition == 'c14':
        field(declare('invertSolidFillFmt'), 'spPr', 'a:CT_ShapeProperties')
    else:
        for name, type_ in [('layout','c:CT_Layout'),('spPr','a:CT_ShapeProperties'),('leaderLines','c:CT_ChartLines'),
                            ('tx','c:CT_Tx'),('showLeaderLines','c:CT_Boolean'),('showDataLabelsRange','c:CT_Boolean'),
                            ('xForSave','c:CT_Boolean')]:
            field(root, name, type_)
        for name in ['formulaRef','levelRef','fullRef']:
            field(declare(name), 'sqref')
        data = declare('datalabelsRange')
        field(data, 'f')
        field(data, 'dlblRangeCache', 'c:CT_StrData', minOccurs='0')
        table = declare('dlblFieldTable')
        entry = declare('dlblFTEntry', table)
        table[0].attrib.update({'minOccurs':'0','maxOccurs':'unbounded'})
        field(entry, 'txfldGUID')
        field(entry, 'f')
        field(entry, 'dlblFieldTableCache', 'c:CT_StrData', minOccurs='0')
    parser, _ = profile
    return X.XMLSchema(X.fromstring(X.tostring(root),parser))


def inspect(pkg, record, validators, counts, counts_by_id, expected, kind):
    root = X.fromstring(pkg.read(record['part']))
    assert digest(pkg.read(record['workbook'])) == record['bookSHA']
    with ZipFile(BytesIO(pkg.read(record['workbook']))) as book:
        sheet = X.fromstring(book.read('xl/worksheets/sheet1.xml'))
        cells = {item.get('r'): ''.join(item.itertext()) for item in sheet.findall('.//{*}c')}
    props = X.fromstring(pkg.read('ppt/presProps.xml'))
    [flag] = props.xpath('//*[local-name()="chartTrackingRefBased"]')
    assert flag.get('val') == str(int(record['tracking']))
    seen = set()
    for el in root.findall('.//c:extLst/c:ext', ns):
        [inner] = el
        name = X.QName(inner).localname
        edition = 'c14' if name == 'invertSolidFillFmt' else 'c15'
        assert X.QName(inner).namespace == ns[edition]
        assert el.get('uri') == (inverse_uri if edition == 'c14' else filter_uri if name in ['levelRef','fullRef','formulaRef','datalabelsRange'] else label_uri)
        seen.add(name)
        counts_by_id['OX-%03d' % next(number for number, label in entries.items() if label == name)] += 1
        for validator in validators[edition]:
            validator.assertValid(inner)
            invalid = deepcopy(inner)
            invalid.set('unexpected', '1')
            assert not validator.validate(invalid)
            counts['typed-extension'] += 1
            counts['bad-extension'] += 1
    assert seen == set(entries.values())
    legacy = deepcopy(root)
    for ext in legacy.findall('.//' + c + 'extLst'):
        ext.getparent().remove(ext)
    for validator in validators['c15']:
        validator.assertValid(root)
        validator.assertValid(legacy)
        counts['xsd'] += 2
    members = root.findall('.//c:barChart/c:ser', ns)
    assert [int(ser.find(c+'idx').get('val')) for ser in members] == expected
    for order, item in enumerate(members):
        index = expected[order]
        assert int(item.find('c:order',ns).get('val')) == order
        assert item.find('.//c14:spPr/a:solidFill/a:srgbClr',ns).get('val') == 'DB15F' + str(index)
        assert item.find('c:dLbls/c:showLeaderLines',ns).get('val') == '0'
        assert item.find('.//c15:showLeaderLines',ns).get('val') == '1'
        assert item.find('.//c15:leaderLines/c:spPr/a:ln',ns).get('w') == str(12700 + index)
        assert item.find('.//c15:tx/c:rich/a:p/a:r/a:t',ns).text == 'Team ' + str(index)
        points = item.findall('c:dLbls/c:dLbl',ns)
        detached = record['tracking'] and index == 2 and kind in ('reference','label')
        ids = [p.find('c:idx',ns).get('val') for p in points]
        if detached:
            assert ids == (['2'] if kind == 'label' else [])
            assert item.find('.//c15:dlblFTEntry',ns) is None
            assert item.find('.//c15:xForSave',ns) is None
        else:
            assert ids == ['1','2']
            field = points[0].find('.//c15:dlblFTEntry',ns)
            assert field.find(new+'txfldGUID').text == points[0].find('.//a:fld',ns).get('id')
            compare(field, new, 'dlblFieldTableCache', cells, counts)
            expected_save = '0' if kind == 'label' and index == 2 else '1'
            assert points[1].find('.//c15:xForSave',ns).get('val') == expected_save
        if kind == 'label' and index == 2:
            assert points[-1].find('.//c15:showDataLabelsRange',ns).get('val') == '0'
            assert points[-1].find('c:tx/c:rich/a:p/a:r/a:t',ns).text == 'Only here'
        for role, ref in [('tx','strRef'),('cat','strRef'),('val','numRef')]:
            source = item.find('c:' + role + '/c:' + ref,ns)
            assert source.find('.//c15:fullRef/c15:sqref',ns).text == source.find('c:f',ns).text
            other = 'formulaRef' if role == 'val' else 'levelRef'
            assert source.find('.//c15:'+other+'/c15:sqref',ns).text == source.find('c:f',ns).text
            compare(source, c, 'numCache' if role == 'val' else 'strCache', cells, counts)
        compare(item.find('.//c15:datalabelsRange',ns), new, 'dlblRangeCache', cells, counts)
        counts['series'] += 1


def compare(node, prefix, cache, cells, counts):
    formula = node.find(prefix+'f').text
    col, start, end = re.fullmatch(r'Sheet1!\$([A-Z]+)\$(\d+)(?::\$\1\$(\d+))?', formula).groups()
    records = node.find(prefix+cache)
    pts = records.findall(c+'pt')
    assert len(pts) == int(end or start) - int(start) + 1 == int(records.find(c+'ptCount').get('val'))
    for pt in pts:
        cell = col + str(int(start) + int(pt.get('idx')))
        assert pt.find(c+'v').text == cells[cell]
        counts['cells'] += 1
    counts['formulas'] += 1


def verify(out, installed, alternate):
    schemas = Schemas(installed, alternate, 'T')
    validators = {name:[schema(schemas.profiles[mode], name) for mode in 'EI'] for name in ('c14','c15')}
    report = json.loads((out / 'labels-result.json').read_text())
    assert [step['kind'] for step in report['steps']] == ['move','delete','reference','label']
    assert all(len(step['outputs']) == 2 for step in report['steps'])
    counts, seen = Counter(), Counter()
    baseline = dict(file='labels.pptx', sha256=report['sha256'])
    for step in [dict(order=[0,1,2,3], outputs=[baseline]), *report['steps']]:
        for output in step['outputs']:
            path = out / output['file']
            assert digest(path.read_bytes()) == output['sha256']
            with ZipFile(path) as pkg:
                inspect(pkg, report, validators, counts, seen, step['order'], step.get('kind'))
            counts['files'] += 1
    overlap = json.loads((out / 'overlap.json').read_text())
    assert overlap['tracking'] == report['tracking'] and len(overlap['writes']) == 2
    with ZipFile(out / 'overlap.pptx') as seed:
        expected = seed.read(report['workbook'])
    for item in overlap['writes']:
        path = out / item['file']
        assert digest(path.read_bytes()) == item['sha256']
        with ZipFile(path) as pkg:
            assert pkg.read(report['workbook']) == expected
            root = X.fromstring(pkg.read(report['part']))
        for validator in validators['c15']:
            validator.assertValid(root)
        series = root.findall('.//c:barChart/c:ser',ns)[2]
        assert series.find('c:val/c:numRef/c:f',ns).text == 'Sheet1!$F$3:$F$6'
        ids = [p.get('val') for p in series.findall('c:dLbls/c:dLbl/c:idx',ns)]
        assert ids == (['0','1'] if report['tracking'] else ['1','2'])
        assert series.find('.//c15:dlblFTEntry/c15:f',ns).text == 'Sheet1!$A$3'
        counts['overlap'] += 1
    print('Tracking',report['tracking'],counts)
    (out / 'standard-chart-label-extensions.json').write_text(json.dumps(dict(archives=schemas.archives,totals=counts, accepted=seen, **report), indent=1)+'\n')


if __name__ == '__main__':
    if sys.argv[1] == 'plan':
        plan(Path(sys.argv[2]), Path(sys.argv[3]), sys.argv[4]=='true')
    else:
        assert sys.argv[1] == 'verify'
        verify(*map(Path,sys.argv[2:]))
