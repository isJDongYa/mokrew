#!/usr/bin/env python3
"""Independent AB-04 readback. Input JSON maps labels to [original, External copy].

Usage: python3 scripts/check-pptx-external-nested.py manifest.json report.json
Never launches Office or follows an external relationship. Run only on test
packages. The workbook inspector reads OOXML declaratively, without evaluating
formulas, invoking OLE or activating connections.
"""
import argparse
from collections import Counter
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import posixpath
import runpy
from xml.etree import ElementTree as ET
from zipfile import ZipFile, is_zipfile

helper = runpy.run_path(str(Path(__file__).with_name('check-pptx-external-control-parts.py')))
Package, rid = helper['Package'], helper['relation_id']


def digest(data):
    return sha256(data).hexdigest()


def fingerprint(value):
    return digest(json.dumps(value, sort_keys=True, ensure_ascii=False).encode())


def tag(element):
    return element.tag.rsplit('}', 1)[-1]


def related(package):
    links = {}
    for part, _ in package.files.values():
        if not part.endswith('.rels'):
            continue
        parent = '' if part == '_rels/.rels' else package.resolve(part.replace('/_rels/', '/')[:-5])
        for rel in ET.fromstring(package.read(part)):
            key = (parent, rel.attrib['Id'])
            if key in links:
                raise ValueError('Duplicate relationship')
            external = rel.get('TargetMode') == 'External'
            raw = rel.attrib['Target']
            target = digest(raw.encode()) if external else package.resolve(posixpath.normpath(
                posixpath.join(posixpath.dirname(parent), raw)).lstrip('/'))
            links[key] = (rel.attrib['Type'].split('/')[-1], target, external)
    return links


def office(links):
    [main] = [part for (owner, _), (kind, part, external) in links.items()
              if not owner and kind == 'officeDocument' and not external]
    return main


def workbook(data):
    with ZipFile(BytesIO(data)) as archive:
        pkg = Package(archive)
        links = related(pkg)
        main = office(links)
        content = ET.fromstring(pkg.read(main))
        relations = {name: part for (owner, _), (name, part, external) in links.items()
                     if owner == main and not external}
        strings = []
        if 'sharedStrings' in relations:
            strings = [''.join(t.text or '' for t in s.iterfind('.//{*}t'))
                       for s in ET.fromstring(pkg.read(relations['sharedStrings'])).findall('{*}si')]
        sheets = []
        for sheet in content.findall('./{*}sheets/{*}sheet'):
            kind, part, external = links[main, rid(sheet)]
            if external or kind != 'worksheet':
                raise ValueError('Unexpected workbook sheet role')
            tree = ET.fromstring(pkg.read(part))
            cells = []
            for cell in tree.findall('./{*}sheetData/{*}row/{*}c'):
                val = cell.find('{*}v')
                formula = cell.find('{*}f')
                value = val.text if val is not None else None
                code = cell.get('t', 'n')
                if code == 's':
                    value = strings[int(value)]
                elif code == 'inlineStr':
                    value = ''.join(t.text or '' for t in cell.findall('./{*}is//{*}t'))
                cells.append(dict(address=cell.get('r'), storage=code, style=cell.get('s', '0'),
                                  value=value, hasValueTag=val is not None,
                                  formula=None if formula is None else [formula.attrib, formula.text]))
            sheets.append(dict(name=sheet.get('name'), part=part, cellCount=len(cells),
                               formulas=sum(cell['formula'] is not None for cell in cells),
                               cached=sum(cell['formula'] is not None and cell['value'] is not None for cell in cells),
                               cells=cells))
        parts = {part: digest(pkg.read(part)) for part, _ in pkg.files.values()}
        return dict(sha256=digest(data), parts=parts, sheets=sheets,
                    styles=parts.get(relations.get('styles')), textTable=parts.get(relations.get('sharedStrings')),
                    externalCount=sum(link[2] for link in links.values()),
                    missing=[part for _, part, external in links.values() if not external and part.lower() not in pkg.files])


def cache_slots(xml):
    records = []
    for series in xml.findall('.//{*}ser'):
        values = []
        for field in series:
            if tag(field) not in ('tx', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize'):
                continue
            values.append(dict(role=tag(field), literal=field.findtext('{*}v'), ranges=[f.text for f in field.findall('.//{*}f')],
                               formats=[node.text for node in field.findall('.//{*}formatCode')],
                               points=[[pt.get('idx'), pt.findtext('{*}v')] for pt in field.findall('.//{*}pt')]))
        records.append(values)
    return records


def inspect(path):
    data = path.read_bytes()
    with ZipFile(BytesIO(data)) as archive:
        pkg = Package(archive)
        links = related(pkg)
        main = office(links)
        parts = sorted(part for part, _ in pkg.files.values())
        books, attachments, charts, routes = {}, {}, {}, []
        for part in parts:
            if '/embeddings/' not in part.lower():
                continue
            raw = pkg.read(part)
            if part.lower().endswith(('.xlsx', '.xlsm')) and is_zipfile(BytesIO(raw)):
                books[part] = workbook(raw)
            else:
                attachments[part] = digest(raw)
        refs = ET.fromstring(pkg.read(main)).findall('./{*}sldIdLst/{*}sldId')
        for page, ref in enumerate(refs, 1):
            _, slide, external = links[main, rid(ref)]
            if external or slide.lower() not in pkg.files:
                raise ValueError('Unresolved slide')
            for frame in ET.fromstring(pkg.read(slide)).findall('.//{*}graphicFrame'):
                name = frame.find('./{*}nvGraphicFramePr/{*}cNvPr')
                for target in frame.iter():
                    if tag(target) not in ('chart', 'oleObj') or not rid(target):
                        continue
                    key = rid(target)
                    route = dict(page=page, slideId=ref.get('id'), shapeId=name.get('id') if name is not None else None,
                                 role=tag(target), relationship=key)
                    routes.append(route)
                    if (slide, key) not in links:
                        route['missing'] = True
                        continue
                    kind, part, external = links[slide, key]
                    route.update(target=part, kind=kind, external=external)
                    if external or part.lower() not in pkg.files:
                        continue
                    if kind != 'chart':
                        route['sha256'] = digest(pkg.read(part))
                        continue
                    xml = ET.fromstring(pkg.read(part))
                    charts[part] = cache_slots(xml)
                    route['cache'] = fingerprint(charts[part])
                    references = []
                    for link in xml.findall('.//{*}externalData'):
                        address = (part, rid(link))
                        if address not in links:
                            references.append(dict(missing=True))
                            continue
                        role, book, is_external = links[address]
                        references.append(dict(relationship=rid(link), kind=role, external=is_external, target=book,
                                               sha256=books.get(book, {}).get('sha256')))
                    route['data'] = references
        # Alias classes describe the identity of referenced parts, not just
        # equality of their bytes. Keep duplicate and unreferenced workbooks.
        def group(name):
            return sorted([i for i, row in enumerate(routes)
                           if (row.get('target') == part if name == 'chart' else
                               any(entry.get('target') == part for entry in row.get('data', [])))]
                          for part in (charts if name == 'chart' else books))
        return dict(sha256=digest(data), partCount=len(parts), workbooks=books, attachments=attachments,
                    routes=routes, charts=charts, chartBindings=group('chart'), bookBindings=group('book'))


def compare(a, b):
    def nested(record):
        return Counter(fingerprint(book) for book in record['workbooks'].values())

    def bindings(record):
        return [[row['page'], row['shapeId'], row['role'], row.get('sha256'),
                 [entry.get('sha256') for entry in row.get('data', [])]] for row in record['routes']]

    def cache(record):
        return [row.get('cache') for row in record['routes'] if row['role'] == 'chart']

    return dict(identicalNested=nested(a) == nested(b),
                attachmentHashes=Counter(a['attachments'].values()) == Counter(b['attachments'].values()),
                sameChartSharing=a['chartBindings'] == b['chartBindings'],
                sameWorkbookSharing=a['bookBindings'] == b['bookBindings'],
                sameSlideBindings=bindings(a) == bindings(b), sameChartFields=cache(a) == cache(b),
                sameExternalLinks=Counter(row['target'] for row in a['routes'] if row.get('external')) ==
                Counter(row['target'] for row in b['routes'] if row.get('external')))


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('pairs', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    report = {}
    for key, paths in json.loads(args.pairs.read_text()).items():
        left, right = (inspect(Path(path)) for path in paths)
        report[key] = dict(source=left, result=right, compare=compare(left, right))
    args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n')
