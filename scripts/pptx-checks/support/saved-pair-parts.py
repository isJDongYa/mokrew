# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent file and nested workbook census for saved presentation pairs."""
from base64 import b64decode
from collections import Counter
from io import BytesIO
import gzip
import json
from pathlib import Path
import posixpath
import runpy
import sys
from xml.etree import ElementTree as ET
from zipfile import is_zipfile

# Share the existing OPC piece assembler, URI handling and ASCII case rules.
opc = runpy.run_path(str(Path(__file__).with_name('visibility-parts.py')))
digest, signature, part_key = (opc[key] for key in ('digest', 'signature', 'part_key'))


class Package(opc['Package']):
    def __init__(self, data):
        super().__init__(data, {})
        self.digest = digest(data)
        self.links = {}
        self.missing = []
        for part in sorted(self.names.values()):
            if not part.endswith('.rels'):
                continue
            owner = '' if part == '_rels/.rels' else self.resolve(part.replace('/_rels/', '/')[:-5])
            for rel in ET.fromstring(self.read(part)):
                key = rel.attrib['Id']
                if (owner, key) in self.links:
                    raise ValueError(f'Duplicate relationship {owner} {key}')
                kind = rel.attrib['Type'].rsplit('/', 1)[-1]
                target = rel.get('Target', '')
                external = rel.get('TargetMode') == 'External'
                if external:
                    if not target:
                        self.missing.append([owner, key, 'empty external target'])
                    target = digest(target.encode())
                else:
                    name = opc['resolve'](owner, target)
                    fallback = posixpath.normpath(posixpath.join(posixpath.dirname(owner), target)).lstrip('/')
                    target = self.names.get(name, fallback)
                    if name not in self.parts:
                        self.missing.append([owner, key, target])
                self.links[owner, key] = (kind, target, external)
        self.main, = [target for (owner, _), (kind, target, external) in self.links.items()
                      if not owner and kind == 'officeDocument' and not external]

    def read(self, name):
        return self.parts[part_key(name)]

    def resolve(self, name):
        return self.names.get(part_key(name), name)


def rid(element):
    return next((value for key, value in element.attrib.items() if key.endswith('/relationships}id')), None)


def text_digest(root):
    paragraphs = []
    for paragraph in root.findall('.//{*}p'):
        runs = paragraph.findall('.//{*}t')
        if runs:
            paragraphs.append(''.join(run.text or '' for run in runs))
    return digest('\n'.join(paragraphs).encode())


def creation_ids(page):
    """Preserve both the numeric object association and extension identity."""
    numeric = '{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId'
    drawing = '{http://schemas.microsoft.com/office/drawing/2014/main}creationId'
    return dict(
        page=[node.get('val') for node in page.iter(numeric)],
        drawing=[[shape.get('id'), node.get('id')]
                 for shape in page.findall('.//{*}cNvPr') for node in shape.iter(drawing)],
    )


def package_census(archive, parts, relations):
    # Retain a minimum loss count even if a relationship or part was renamed.
    # Payload differences with the same extension name need a separate review.
    counts = Counter()
    content = ET.fromstring(archive.read('[Content_Types].xml'))
    defaults = {e.get('Extension').lower(): e.get('ContentType') for e in content.findall('{*}Default')}
    overrides = {archive.resolve(e.get('PartName').lstrip('/')): e.get('ContentType') for e in content.findall('{*}Override')}
    no_type = []
    types = Counter()
    bindings = Counter()
    dangling = []
    for part in sorted(parts):
        if part != '[Content_Types].xml':
            mime = overrides.get(part, defaults.get(part.rsplit('.', 1)[-1].lower()))
            if mime:
                types[mime] += 1
            else:
                no_type.append(part)
        if not part.endswith('.xml') or part.startswith('docProps/'):
            continue
        xml = ET.fromstring(archive.read(part))
        for element in xml.iter():
            for attr, value in element.attrib.items():
                if not value or '/relationships}' not in attr:
                    continue
                if (part, value) in relations:
                    kind, _, _ = relations[part, value]
                    bindings[kind] += 1
                else:
                    dangling.append([part, attr.rsplit('}', 1)[-1], value])
        for ext in xml.findall('.//{*}ext'):
            uri = ext.get('uri')
            if uri:
                for child in ext:
                    counts[uri + ' ' + child.tag] += 1
    return dict(extensions=counts, contentTypes=types, missingTypes=no_type,
                unmatchedOverrides=sorted(set(overrides) - parts), references=bindings, danglingIds=dangling)


def inspect_parts(archive):
    parts = set(archive.names.values())
    relations, main = archive.links, archive.main
    external = [[kind, target] for kind, target, outside in relations.values() if outside]
    kinds = Counter(kind for kind, _, _ in relations.values())

    def destinations(owner, kind):
        return [target for (path, _), (name, target, outside) in relations.items()
                if not outside and owner == path and name == kind]

    presentation = ET.fromstring(archive.read(main))
    ids = presentation.findall('./{*}sldIdLst/{*}sldId')
    sequence = [(e.get('id'), relations[main, rid(e)][1]) for e in ids]
    lookup = {target: key for key, target in sequence}
    slides = []
    for key, part in sequence:
        page = ET.fromstring(archive.read(part))
        notes = [text_digest(ET.fromstring(archive.read(q))) for q in destinations(part, 'notesSlide')]
        counts = Counter(element.tag.rsplit('}', 1)[-1] for element in page.iter())
        slides.append(dict(
            id=key, show=page.get('show', '1') not in ('0', 'false'),
            text=text_digest(page), notes=notes, timing=[counts['cTn'], counts['spTgt']],
            objects=[counts[i] for i in ('sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame')],
            name=page.find('{*}cSld').get('name'),
            commentRefs=[counts['commentRel'], len(destinations(part, 'comments'))],
            math=counts['oMath'], alternate=counts['AlternateContent'],
            creation=creation_ids(page),
        ))
    schemes = [dict(
        name=show.get('name'), id=show.get('id'),
        slides=[lookup[relations[main, rid(s)][1]] for s in show.findall('./{*}sldLst/{*}sld')],
    ) for show in presentation.findall('./{*}custShowLst/{*}custShow')]
    sections = [dict(
        name=item.get('name'), id=item.get('id'),
        slides=[s.get('id') for s in item.findall('./{*}sldIdLst/{*}sldId')],
    ) for item in presentation.findall('.//{*}section')]
    linked_assets = {p for name, p, outside in relations.values() if not outside and name in (
        'image', 'audio', 'video', 'media', 'font', 'package', 'oleObject', 'model3d', 'caption',
    ) and p in parts}
    assets = {p: digest(archive.read(p)) for p in sorted(parts)
              if p in linked_assets or p.startswith(('ppt/media/', 'ppt/fonts/', 'ppt/embeddings/'))}
    return dict(
        sha256=archive.digest, files=len(parts), slides=slides, schemes=schemes,
        sections=sections, assets=assets, external=sorted(external), missing=archive.missing, relationships=kinds,
        **package_census(archive, parts, relations),
    )


def compare(a, b):
    changes = {}
    for field in a['slides'][0] if a['slides'] else ():
        pages = [i for i, (s, t) in enumerate(zip(a['slides'], b['slides']), 1) if s[field] != t[field]]
        if pages:
            changes[field] = pages
    available = Counter(b['assets'].values())
    lost = []
    for part, value in a['assets'].items():
        if available[value]:
            available[value] -= 1
        else:
            lost.append(part)
    return dict(
        count=[len(a['slides']), len(b['slides'])], byPage=changes, shows=a['schemes'] == b['schemes'],
        sections=a['sections'] == b['sections'], external=a['external'] == b['external'],
        assetsLost=lost, brokenTargets=b['missing'],
        fewerExtensions=Counter(a['extensions']) - Counter(b['extensions']),
        moreExtensions=Counter(b['extensions']) - Counter(a['extensions']),
        fewerReferences=Counter(a['references']) - Counter(b['references']),
        moreReferences=Counter(b['references']) - Counter(a['references']),
        fewerTypes=Counter(a['contentTypes']) - Counter(b['contentTypes']),
        moreTypes=Counter(b['contentTypes']) - Counter(a['contentTypes']),
    )


def fingerprint(value):
    return digest(json.dumps(value, sort_keys=True, ensure_ascii=False).encode())


def tag(element):
    return element.tag.rsplit('}', 1)[-1]


def workbook(data):
    pkg = Package(data)
    links, main = pkg.links, pkg.main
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
    parts = {part: digest(pkg.read(part)) for part in pkg.names.values()}
    return dict(sha256=digest(data), parts=parts, sheets=sheets,
                styles=parts.get(relations.get('styles')), textTable=parts.get(relations.get('sharedStrings')),
                externalCount=sum(link[2] for link in links.values()),
                missing=[part for _, part, external in links.values() if not external and part_key(part) not in pkg.parts])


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



def nested(pkg):
    links, main = pkg.links, pkg.main
    parts = sorted(pkg.names.values())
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
        if external or part_key(slide) not in pkg.parts:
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
                if external or part_key(part) not in pkg.parts:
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
    return dict(sha256=pkg.digest, partCount=len(parts), workbooks=books, attachments=attachments,
                routes=routes, charts=charts, chartBindings=group('chart'), bookBindings=group('book'))


def compare_nested(a, b):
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



def audit(pair, source, control):
    packages = [Package(data) for data in (source, control)]
    assert [p.digest for p in packages] == pair['sha']
    result = {}
    for name, read, diff in [('package', inspect_parts, compare), ('nested', nested, compare_nested)]:
        before, after = map(read, packages)
        row = result[name] = dict(source=before, result=after, compare=diff(before, after))
        assert signature(row) == pair[name + 'Digest'], (name, signature(row), pair[name + 'Digest'])
    assert result['package']['compare']['count'] == [pair['slides']] * 2
    return result


def main(manifest, fixtures, controls, archive, destination):
    pairs = json.loads(manifest.read_bytes())
    catalog = json.loads(gzip.decompress(archive.read_bytes()))['pptxBySHA256']
    report = {}
    for key, pair in pairs.items():
        for name in (pair['source'], pair['file']):
            if name:
                assert not Path(name).is_absolute() and '..' not in Path(name).parts
        source = (fixtures / pair['source']).read_bytes()
        saved = ((controls / pair['file']).read_bytes() if pair['file']
                 else b64decode(catalog[pair['sha'][1]], validate=True))
        record = report[key] = audit(pair, source, saved)
        parts = record['package']['compare']
        tables = [record['nested'][k] for k in ('source', 'result')]
        print(key, 'pages', parts['count'], 'broken', len(parts['brokenTargets']),
              'charts', sum(len(t['charts']) for t in tables), 'books', sum(len(t['workbooks']) for t in tables))
    with gzip.open(destination, 'xt', encoding='utf-8') as output:
        json.dump(report, output, ensure_ascii=False, separators=(',', ':'))


if __name__ == '__main__':
    main(*map(Path, sys.argv[1:]))
