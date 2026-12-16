#!/usr/bin/env python3
"""Offline AB-03 audit of the 94 saved External controls. No product parser or Office automation.

Usage: python3 scripts/check-pptx-handoff-text.py handoff-controls-external.json \
       "$MOKREW_TEST1_DIR/__echoink_document_fixtures__/pptx" tmp/core-validation/external135 result.json.gz
The only file written is a new report. No extraction, linked-file access or formula evaluation.
"""
import argparse
from collections import Counter, defaultdict
from decimal import Decimal
import gzip
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import posixpath
import re
import runpy
from xml.etree import ElementTree as ET
from zipfile import ZipFile

parts = runpy.run_path(str(Path(__file__).with_name('check-pptx-external-control-parts.py')))
Package, relation_id = parts['Package'], parts['relation_id']
SHAPES = {'sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame'}
UNSCOPED = {'extLst', 'AlternateContent'}
FORMATS = {}


def dump(obj):
    return json.dumps(obj, sort_keys=True, separators=(',', ':'), ensure_ascii=False).encode()


def digest(data):
    return sha256(data).hexdigest()


def ref(value):
    if value is None:
        return None
    code = digest(dump(value))
    FORMATS.setdefault(code, value)
    return code


def local(qname):
    return qname.rsplit('}', 1)[-1]


def tag(e):
    return local(e.tag)


def get(e, path):
    return None if e is None else e.find('/'.join('{*}' + name for name in path.split('/')))


def many(e, name):
    return [] if e is None else e.findall('{*}' + name)


def attr(e, key, default=None):
    return default if e is None else e.get(key, default)


def flag(e, key, default='0'):
    return attr(e, key, default) in ('1', 'true', 'on')


def txt(e):
    return None if e is None else (e.text or '')


def prune(e, excluded):
    for c in list(e):
        if tag(c) in UNSCOPED:
            excluded[tag(c)] += 1
            e.remove(c)
        else:
            prune(c, excluded)


def alias(name):
    if name.startswith('{http://purl.oclc.org/ooxml/'):
        # Strict and Transitional DrawingML/PresentationML use the same local style vocabulary here.
        for kind, path in [('drawingml', 'drawingml/2006'), ('presentationml', 'presentationml/2006'),
                           ('spreadsheetml', 'spreadsheetml/2006')]:
            name = name.replace('{http://purl.oclc.org/ooxml/' + kind + '/',
                                '{http://schemas.openxmlformats.org/' + path + '/')
    return name


def canon(e, skip=()):
    """Declaration comparison, not computed appearance. Ignore prefixes, ID values of rels and indentation."""
    if e is None:
        return None
    props = {k: ('(relationship)' if '/relationships}' in k else v) for k, v in e.items()}
    children = [canon(child, skip) for child in e if tag(child) not in skip]
    raw = e.text if e.text and (not len(e) or e.text.strip()) else None
    return [alias(e.tag), props, raw, children]


def style(e, skip=()):
    return ref(canon(e, skip))


def number(v):
    """Exact finite decimal with no context-dependent rounding. Never parse dates, groupings or units."""
    if v is None or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?', v):
        return None
    sign, digits, exp = Decimal(v).as_tuple()
    mantissa = ''.join(map(str, digits))
    if not mantissa.strip('0'):
        return '0'
    significand = mantissa.rstrip('0')
    return ('-' if sign else '') + significand + 'e' + str(exp + len(mantissa) - len(significand))


def body(node, body):
    node['bodyDeclared'] = body is not None
    paragraphs, literal, spans, fields, math, other = [], [], [], [], [], []
    for i, paragraph in enumerate(many(body, 'p')):
        visible = plain = ''
        runs = []
        for child in paragraph:
            kind = tag(child)
            if kind in ('pPr', 'endParaRPr'):
                continue
            if kind not in ('r', 'fld', 'br'):
                entry = [i, len(visible), kind, style(child)]
                if kind in ('m', 'oMath', 'oMathPara'):
                    math.append(entry)
                else:
                    other.append(entry)
                continue
            content = '\n' if kind == 'br' else txt(get(child, 't')) or ''
            if kind == 'fld':
                fields.append([i, len(visible), child.get('type'), content])
            else:
                plain += content
            run = style(get(child, 'rPr'))
            if content:
                if runs and runs[-1][1:] == [kind, run] and kind == 'r':
                    runs[-1][0] += len(content)
                else:
                    runs.append([len(content), kind, run])
            visible += content
        paragraphs.append(visible)
        literal.append(plain)
        spans.append([style(get(paragraph, 'pPr')), runs, style(get(paragraph, 'endParaRPr'))])
    node.update(text=paragraphs, literal=literal, fields=fields, math=math, otherInline=other)
    # Also keep the actual decimal values at paragraph boundaries, regardless of run fragmentation.
    node['numbers'] = [[i, n] for i, text in enumerate(paragraphs) if (n := number(text)) is not None]
    node['format'].update(body=style(get(body, 'bodyPr')), lists=style(get(body, 'lstStyle')),
                          ranges=ref(spans) if body is not None else None)


class Archive:
    def __init__(self, raw):
        self.zip = ZipFile(BytesIO(raw))
        self.opc = Package(self.zip)
        self.rels = {}
        self.cache = {}
        self.skipped = defaultdict(Counter)

    def xml(self, part):
        if part not in self.cache:
            root = ET.fromstring(self.opc.read(part))
            prune(root, self.skipped[part])
            self.cache[part] = root
        return self.cache[part]

    def links(self, owner):
        if owner not in self.rels:
            parent, base = posixpath.split(owner)
            part = posixpath.join(parent, '_rels', base + '.rels')
            links = {}
            if part.lower() in self.opc.files:
                for r in self.xml(part):
                    typ = r.get('Type').rsplit('/', 1)[-1]
                    if r.get('TargetMode') == 'External':
                        target = None
                    else:
                        name = posixpath.normpath(posixpath.join(parent, r.get('Target'))).lstrip('/')
                        target = self.opc.resolve(name)
                    key = r.get('Id')
                    if key in links:
                        raise ValueError('Duplicate relationship')
                    links[key] = typ, target
            self.rels[owner] = links
        return self.rels[owner]

    def linked(self, owner, kind):
        return [p for t, p in self.links(owner).values() if t == kind and p]

    def one(self, owner, kind):
        paths = self.linked(owner, kind)
        if len(paths) > 1:
            raise ValueError(f'Ambiguous {kind} for {owner}')
        return paths[0] if paths else None

    def by_id(self, owner, key, kind):
        typ, path = self.links(owner)[key]
        if typ != kind:
            raise ValueError(f'Wrong relationship {owner} {key} {typ} != {kind}')
        return path

    def sources(self, owner, notes=False):
        """Follow the local style chain without treating a renamed part as a declaration change."""
        chain = ['notesMaster', 'theme'] if notes else ['slideLayout', 'slideMaster', 'theme']
        names, values = [], {}
        for kind in chain:
            owner = self.one(owner, kind)
            if not owner:
                break
            names.append(owner)
            root = self.xml(owner)
            if kind == 'theme':
                values[kind] = style(get(root, 'themeElements'))
            else:
                values[kind] = ref({
                    'type': root.get('type'),
                    'showMasterSp': flag(root, 'showMasterSp', '1'),
                    'colorMap': style(get(root, 'clrMap')),
                    'override': style(get(root, 'clrMapOvr')),
                    'styles': style(get(root, 'txStyles')),
                    'notesStyle': style(get(root, 'notesStyle')),
                    'placeholders': [source_template(s) for s in get(root, 'cSld/spTree')
                                     if tag(s) in SHAPES and ph(s) is not None],
                })
        return names, values


def ph(e):
    return e.find('./*/{*}nvPr/{*}ph')


def source_template(e):
    return [canon(ph(e)), canon(get(e, 'style')), canon(get(e, 'spPr'), {'xfrm'}),
            canon(get(e, 'txBody/bodyPr')), canon(get(e, 'txBody/lstStyle'))]


def item(kind, key=None, **kwargs):
    return dict(kind=kind, key=key, format={}, children=[], **kwargs)


def table(obj, tab):
    obj['format']['table'] = style(get(tab, 'tblPr'))
    obj['grid'] = [c.get('w') for c in many(get(tab, 'tblGrid'), 'gridCol')]
    obj['rows'] = []
    for i, row in enumerate(many(tab, 'tr'), 1):
        obj['rows'].append(row.get('h'))
        for j, c in enumerate(many(row, 'tc'), 1):
            cell = item('tableCell', f'R{i}C{j}', merge=[int(c.get('rowSpan', 1)), int(c.get('gridSpan', 1)),
                                                        flag(c, 'vMerge'), flag(c, 'hMerge')])
            body(cell, get(c, 'txBody'))
            cell['format']['cell'] = style(get(c, 'tcPr'))
            obj['children'].append(cell)


def bind(obj, role, part, archive):
    obj.setdefault('bindings', {})[role] = dict(part=part, sha256=digest(archive.opc.read(part)))


def diagram(obj, root):
    for pt in many(get(root, 'ptLst'), 'pt'):
        if get(pt, 't') is None:
            continue
        node = item('diagramText', pt.get('modelId').strip('{}').lower(), role=pt.get('type', 'node'))
        body(node, get(pt, 't'))
        node['format'].update(properties=style(get(pt, 'prSet')), drawing=style(get(pt, 'spPr')))
        obj['children'].append(node)


def xlsx_text(e):
    """Text nodes in order, excluding phonetic annotations."""
    return ''.join(txt(c) if tag(c) == 't' else txt(get(c, 't')) or ''
                   for c in e if tag(c) in ('t', 'r'))


def workbook(chart, raw):
    book = Archive(raw)
    main = book.one('', 'officeDocument')
    strings = book.one(main, 'sharedStrings')
    shared = many(book.xml(strings), 'si') if strings else []
    styles = book.one(main, 'styles')
    root = book.xml(styles) if styles else None
    palette = {p.get('numFmtId'): p.get('formatCode') for p in many(get(root, 'numFmts'), 'numFmt')}
    xfs = []
    for fmt in many(get(root, 'cellXfs'), 'xf'):
        fmt_id = fmt.get('numFmtId', '0')
        xf = [palette.get(fmt_id, 'builtin' + fmt_id)]
        for prop in ('font', 'fill', 'border'):
            values = many(get(root, prop + 's'), prop)
            xf.append(style(values[int(fmt.get(prop + 'Id', '0'))]) if values else None)
        xf.append({k: v for k, v in fmt.items() if not k.endswith('Id')})
        xf.extend(canon(c) for c in fmt)
        xfs.append(ref(xf))
    chart['date1904'] = flag(get(book.xml(main), 'workbookPr'), 'date1904')
    for entry in many(get(book.xml(main), 'sheets'), 'sheet'):
        sheet = item('sheet', entry.get('name'), state=entry.get('state', 'visible'))
        chart['children'].append(sheet)
        owner = book.by_id(main, relation_id(entry), 'worksheet')
        sheet['part'] = owner
        ws = book.xml(owner)
        sheet['hiddenColumns'] = [[v.get('min'), v.get('max')] for group in many(ws, 'cols')
                                  for v in many(group, 'col') if flag(v, 'hidden')]
        for row in many(get(ws, 'sheetData'), 'row'):
            for c in many(row, 'c'):
                f = get(c, 'f')
                value = txt(get(c, 'v'))
                typ = c.get('t', 'n')
                rich = None
                if typ in ('s', 'inlineStr', 'str'):
                    if typ != 'str':
                        rich = shared[int(value)] if typ == 's' else get(c, 'is')
                        value = xlsx_text(rich)
                    typ = 'string'
                node = item('sheetCell', c.get('r'), value=value, type=typ, formula=txt(f),
                            formulaAttrs={} if f is None else f.attrib, rowHidden=flag(row, 'hidden'))
                if typ == 'n':
                    node['decimal'] = number(value)
                node['format'].update(style=xfs[int(c.get('s', 0))] if xfs else None,
                                      rich=ref([style(get(r, 'rPr')) for r in many(rich, 'r')]) if rich is not None else None)
                sheet['children'].append(node)
    book.zip.close()


def chart_data(obj, key, e):
    if e is None:
        return
    src = next((choice for choice in e if tag(choice) in ('numRef', 'strRef', 'numLit', 'strLit')), None)
    if src is None:
        if get(e, 'v') is not None:
            obj['children'].append(item('channel', key, source='v', label=txt(get(e, 'v')), cachePresent=False))
        elif get(e, 'rich') is not None:
            label = item('chartLabel', key)
            body(label, get(e, 'rich'))
            obj['children'].append(label)
        else:
            obj.setdefault('unsupportedChannels', []).append(key)
        return
    numeric = tag(src).startswith('num')
    cache = src if tag(src).endswith('Lit') else get(src, 'numCache' if numeric else 'strCache')
    channel = item('channel', key, source=tag(src), formula=txt(get(src, 'f')),
                   count=attr(get(cache, 'ptCount'), 'val'), cachePresent=cache is not None)
    channel['format']['code'] = txt(get(cache, 'formatCode'))
    for pt in many(cache, 'pt'):
        value = txt(get(pt, 'v'))
        val = item('cachePoint', pt.get('idx'), value=value)
        if numeric:
            val['decimal'] = number(value)
        val['format']['code'] = pt.get('formatCode')
        channel['children'].append(val)
    if key == 'tx' and len(channel['children']) == 1:
        channel['label'] = channel['children'][0].get('value')
    obj['children'].append(channel)


def chart(obj, archive, owner):
    bind(obj, 'chart', owner, archive)
    root = archive.xml(owner)
    plot_area = get(root, 'chart/plotArea')
    obj['format'].update(chartStyle=style(get(root, 'style')), chartArea=style(get(root, 'spPr')),
                         plot=style(get(plot_area, 'spPr')))
    chart_data(obj, 'title', get(root, 'chart/title/tx'))
    for ordinal, plot in enumerate((e for e in plot_area if tag(e).endswith('Chart')), 1):
        sub = item('plot', str(ordinal), type=tag(plot))
        for e in many(plot, 'ser'):
            series = item('series', attr(get(e, 'idx'), 'val'), order=attr(get(e, 'order'), 'val'))
            series['format'].update(paint=style(get(e, 'spPr')), marker=style(get(e, 'marker')),
                                    points=ref([canon(p) for p in many(e, 'dPt')]))
            for channel in ('tx', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize'):
                chart_data(series, channel, get(e, channel))
            sub['children'].append(series)
        obj['children'].append(sub)
    external = get(root, 'externalData')
    if external is not None:
        kind, part = archive.links(owner)[relation_id(external)]
        obj['dataLink'] = [kind, 'internal' if part else 'external']
        if part and part.lower().endswith('.xlsx'):
            bind(obj, 'book', part, archive)
            workbook(obj, archive.opc.read(part))


def drawing(archive, owner, root, parent, visible):
    """Direct spTree children only. Never count a nested group's child text on the parent."""
    for e in root:
        if tag(e) not in SHAPES:
            if tag(e) not in ('nvGrpSpPr', 'grpSpPr'):
                parent.setdefault('unsupported', []).append(e.tag)
            continue
        nv = e.find('./*/{*}cNvPr')
        properties = get(e, 'grpSpPr' if tag(e) == 'grpSp' else 'spPr')
        identity = ph(e)
        hidden = flag(nv, 'hidden')
        transform = get(e, 'xfrm') if tag(e) == 'graphicFrame' else get(properties, 'xfrm')
        obj = item('object', nv.get('id'), type=tag(e), name=nv.get('name'), hidden=hidden,
                   visible=visible and not hidden, transform=style(transform))
        obj['format'].update(placeholder=style(identity), references=style(get(e, 'style')),
                             direct=style(properties, {'xfrm', 'prstGeom', 'custGeom'}),
                             picture=style(get(e, 'blipFill')))
        body(obj, get(e, 'txBody'))
        data = get(e, 'graphic/graphicData')
        if data is not None:
            obj['content'] = data.get('uri', '').rsplit('/', 1)[-1]
            if get(data, 'tbl') is not None:
                table(obj, get(data, 'tbl'))
            elif get(data, 'relIds') is not None:
                key = next(v for k, v in get(data, 'relIds').items() if local(k) == 'dm')
                diagram_part = archive.by_id(owner, key, 'diagramData')
                bind(obj, 'diagram', diagram_part, archive)
                diagram(obj, archive.xml(diagram_part))
            elif get(data, 'chart') is not None and obj['content'] == 'chart':
                chart(obj, archive, archive.by_id(owner, relation_id(get(data, 'chart')), 'chart'))
            else:
                obj['unsupported'] = [c.tag for c in data]
        if tag(e) == 'grpSp':
            drawing(archive, owner, e, obj, obj['visible'])
        parent['children'].append(obj)


def snapshot(raw):
    archive = Archive(raw)
    main = archive.one('', 'officeDocument')
    presentation = archive.xml(main)
    doc = item('document')
    doc['format']['defaultText'] = style(get(presentation, 'defaultTextStyle'))
    tables = archive.one(main, 'tableStyles')
    if tables:
        root = archive.xml(tables)
        doc['format']['tableDefault'] = root.get('def')
        doc['format']['tableDefinitions'] = ref({t.get('styleId'): canon(t) for t in many(root, 'tblStyle')})
    for entry in many(get(presentation, 'sldIdLst'), 'sldId'):
        owner = archive.by_id(main, relation_id(entry), 'slide')
        root = archive.xml(owner)
        page = item('page', entry.get('id'), part=owner, name=attr(get(root, 'cSld'), 'name'),
                    show=flag(root, 'show', '1'), showMasterSp=flag(root, 'showMasterSp', '1'))
        doc['children'].append(page)
        for target in [owner] + archive.linked(owner, 'notesSlide'):
            notes = target != owner
            layer = page
            if notes:
                layer = item('notes', 'notes', part=target)
                page['children'].append(layer)
            layer['sourceParts'], sources = archive.sources(target, notes)
            layer['format'].update(sources, colorOverride=style(get(archive.xml(target), 'clrMapOvr')),
                                   background=style(get(archive.xml(target), 'cSld/bg')))
            drawing(archive, target, get(archive.xml(target), 'cSld/spTree'), layer,
                    True if notes else page['show'])
    doc['excluded'] = {p: counts for p, counts in archive.skipped.items() if counts}
    archive.zip.close()
    return doc



def semantics(node):
    """Order-independent anchors. Physical IDs, part names, colors and z-order are deliberately excluded."""
    return [node['kind'], node.get('type'), node.get('content'), node.get('text'), node.get('value'),
            sorted(digest(dump(semantics(c))) for c in node['children'])]


def match(left, right):
    """Do not pair ambiguous matches by list index. Named addresses are scoped by their matched parent."""
    paired = {}
    taken = set()

    def take(label, kinds, fn):
        def index(seq, done):
            result = defaultdict(list)
            for i, n in enumerate(seq):
                if i in done or n['kind'] not in kinds:
                    continue
                value = fn(n)
                if value is not None:
                    result[n['kind'], n.get('type') if n['kind'] == 'object' else None, value].append(i)
            return result
        a, b = index(left, paired), index(right, taken)
        for key, ids in a.items():
            mates = b.get(key, [])
            if len(ids) == len(mates) == 1:
                paired[ids[0]] = mates[0], label
                taken.add(mates[0])

    structural = {x['kind'] for x in left} - {'page', 'object', 'diagramText'}
    take('address', structural, lambda n: n['key'])
    take('unique-body', {'page'}, lambda n: digest(dump(semantics(n))) if n['children'] else None)
    take('id-and-body', {'page'}, lambda n: (n['key'], digest(dump(semantics(n)))) if n['children'] else None)
    take('id-and-part', {'page'}, lambda n: (n['key'], n['part']))
    take('unique-named-body', {'object'}, lambda n: (n['name'], digest(dump(semantics(n)))))
    take('unique-visible-text', {'object', 'diagramText'},
         lambda n: tuple(n['text']) if any(n.get('text', [])) else None)
    take('compound-and-id', {'object'}, lambda n: (n['key'], digest(dump(semantics(n)))) if n['children'] else None)
    take('name-and-frame', {'object'}, lambda n: (n['name'], n['transform']) if n['transform'] and n['name'] else None)
    take('name-and-id', {'object'}, lambda n: (n['name'], n['key']) if n['name'] else None)
    take('frame-and-id', {'object'}, lambda n: (n['transform'], n['key']) if n['transform'] else None)
    take('diagram-model-id', {'diagramText'}, lambda n: n['key'])
    return paired


def census(node):
    counts = Counter([node['kind']])
    for child in node['children']:
        counts.update(census(child))
    return counts


def leaf(n):
    return {k: v for k, v in n.items() if k not in ('children', 'excluded')}


def compare(a, b, method, stats, path=''):
    kind = a['kind']
    row = stats[kind]
    row['paired'] += 1
    left, right = leaf(a), leaf(b)
    changes = sorted(k for k in set(left) | set(right) if k != 'format' and left.get(k) != right.get(k))
    fields = sorted(k for k in set(left['format']) | set(right['format'])
                    if left['format'].get(k) != right['format'].get(k))
    row.update('different.' + field for field in changes)
    row.update('format.' + field for field in fields)
    if fields:
        row['formatChanges'] += 1
    for k in ('text', 'fields', 'math', 'formula', 'numbers'):
        if left.get(k) or right.get(k):
            row['with.' + k] += 1
    if left.get('formula'):
        row['sourceFormula'] += 1
    if right.get('formula'):
        row['resultFormula'] += 1
    if (left.get('decimal') or right.get('decimal')) is not None:
        row['numeric'] += 1
    if any(left.get('text', [])) or any(right.get('text', [])):
        row['nonemptyText'] += 1
    if kind == 'object':
        row['fieldSlots.source'] += len(left.get('fields', []))
        row['fieldSlots.result'] += len(right.get('fields', []))
        row['offShow.source'] += int(not left['visible'])
        row['offShow.result'] += int(not right['visible'])
    if 'value' in changes and left.get('decimal') is not None and left.get('decimal') == right.get('decimal'):
        row['decimalSpelling'] += 1
    if 'text' in changes and not any(left.get('text', []) + right.get('text', [])):
        row['emptyTextStructure'] += 1

    src, dst = a['children'], b['children']
    links = match(src, dst)
    dest = sorted(links[i][0] for i in links)
    pairs = []
    for rank, i in enumerate(sorted(links)):
        j, how = links[i]
        pair = compare(src[i], dst[j], how, stats, path + '/' + str(i + 1))
        pair.update(position=[i + 1, j + 1], relativeOrderChanged=j != dest[rank])
        if i != j and src[i]['kind'] != 'notes':
            stats[src[i]['kind']]['slotChanges'] += 1
        if j != dest[rank]:
            stats[src[i]['kind']]['orderChanges'] += 1
        pairs.append(pair)
    unmatched = {}
    for side, nodes, used in (('source', src, links), ('result', dst, set(dest))):
        for i, n in enumerate(nodes):
            if i in used:
                continue
            unmatched.setdefault(side, []).append(dict(position=i + 1, node=n))
            for name, count in census(n).items():
                stats[name][side + 'Only'] += count
    return dict(path=path, method=method, source=left, result=right,
                different=changes, formatChanges=fields, children=pairs, unmatched=unmatched)


def self_check():
    def parse(s):
        n = item('object', '1', type='sp', name='one', transform=None, visible=True)
        body(n, ET.fromstring(f'<txBody><p>{s}</p></txBody>'))
        return n
    a = parse('<r><t>4</t></r><r><t>2</t></r>')
    b = parse('<r><t>42</t></r>')
    assert a == b and number('42.00') == number('4.20E1') == number('42')
    c = parse('<r><rPr b="1"/><t>43</t></r>')
    c.update(key='2', name='two')
    d = {**b, 'key': '3', 'hidden': True}
    assert match([a, a], [b, b]) == {}
    group = item('page')
    diff = compare({**group, 'children': [a, c]}, {**group, 'children': [c, d]}, 'selfCheck', defaultdict(Counter))
    assert all(n['relativeOrderChanged'] for n in diff['children'])
    assert diff['children'][0]['different'] == ['hidden', 'key']
    delta = compare(a, c, 'selfCheck', defaultdict(Counter))
    assert 'numbers' in delta['different'] and delta['formatChanges'] == ['ranges']
    assert number('0.100000000000000000000000000001') != number('0.1')
    assert number('1000') == number('1.000e3') and number('12/2/2026') is None
    fld = parse('<fld type="slidenum"><t>42</t></fld>')
    assert fld['text'] == a['text'] and fld['literal'] != a['literal']
    FORMATS.clear()


def check(path, base, expected):
    path = path.resolve()
    relative = path.relative_to(base.resolve()).as_posix()
    raw = path.read_bytes()
    if digest(raw) != expected['sha256']:
        raise ValueError(f'Unexpected package SHA-256: {relative}')
    node = snapshot(raw)
    actual = [(n['key'], n['show']) for n in node['children']]
    if actual != [(s['id'], s['show']) for s in expected['slides']]:
        raise ValueError(f'Unexpected slide IDs or visibility: {relative}')
    return node, dict(path=relative, sha256=digest(raw), counts=census(node), excluded=node['excluded'])


def main():
    self_check()
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('manifest', 'source', 'saved', 'report'):
        parser.add_argument(arg, type=Path)
    args = parser.parse_args()
    if args.report.exists():
        raise FileExistsError(args.report)
    raw = args.manifest.read_bytes()
    manifest = json.loads(raw)
    if len(manifest) != 94:
        raise ValueError('Expected 94 pairs')
    totals = defaultdict(Counter)
    audit = {}
    for key, record in sorted(manifest.items()):
        if not re.fullmatch(r'P[0-9]{3}', key) or Path(record['name']).name != record['name']:
            raise ValueError('Invalid manifest name')
        paths = [path for path in args.source.rglob(record['name'])
                 if path.resolve().is_relative_to(args.source.resolve()) and path.is_file()
                 and digest(path.read_bytes()) == record['source']['sha256']]
        if len(paths) != 1:
            raise ValueError(f'{key} source match count {len(paths)}')
        candidate = (args.saved / 'controls' / key / record['session']['file']
                     if record.get('session') else args.saved / ('991216' + key[1:] + '.pptx'))
        source, before = check(paths[0], args.source, record['source'])
        saved, after = check(candidate, args.saved, record['result'])
        stats = defaultdict(Counter)
        tree = compare(source, saved, 'locked-pair', stats)
        audit[key] = dict(source=before, result=after, stats=stats, tree=tree)
        for kind, counts in stats.items():
            if counts['paired'] + counts['sourceOnly'] != before['counts'][kind]:
                raise ValueError(f'{key} source accounting {kind}')
            if counts['paired'] + counts['resultOnly'] != after['counts'][kind]:
                raise ValueError(f'{key} result accounting {kind}')
            totals[kind].update(counts)
    report = dict(manifestSha256=digest(raw), auditorSha256=digest(Path(__file__).read_bytes()),
                  packageReaderSha256=digest(Path(parts['__file__']).read_bytes()),
                  totals=totals, pairs=audit, declarations=FORMATS)
    blob = gzip.compress(dump(report), compresslevel=7, mtime=0)
    if json.loads(gzip.decompress(blob)) != report:
        raise ValueError('Report differs on readback')
    with args.report.open('xb') as f:
        f.write(blob)
    print(digest(blob), len(blob), len(audit), len(FORMATS))
    print(json.dumps(totals, indent=2, sort_keys=True))


if __name__ == '__main__':
    main()

