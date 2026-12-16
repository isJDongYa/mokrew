#!/usr/bin/env python3
"""AB-05: locate extension and native-object differences in locked PPTX pairs.

Usage: python3 scripts/check-pptx-handoff-extensions.py CONTROL.json FIXTURES EXTERNAL_ROOT OUT.json.gz
Requires lxml. CONTROL is the original handoff-controls-external.json. A replay
can also use EXTERNAL_ROOT/Pxxx.pptx. Inputs are read-only; links are never opened.
"""
import argparse
from collections import Counter, defaultdict
from functools import lru_cache
import gzip
from hashlib import sha256
import json
from pathlib import Path
import posixpath
import re
import os
import runpy
from zipfile import ZipFile

from lxml import etree as ET

# Reuse only the package reader (physical case and OPC interleaved fragments).
# Neither the earlier counters nor the presentation editor resolve our matches.
Package = runpy.run_path(str(Path(__file__).with_name('check-pptx-external-control-parts.py')))['Package']
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
R = {'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
     'http://purl.oclc.org/ooxml/officeDocument/relationships'}
P = {'http://schemas.openxmlformats.org/presentationml/2006/main',
     'http://purl.oclc.org/ooxml/presentationml/main'}
XML = 'http://www.w3.org/XML/1998/namespace'
AC = '{' + MC + '}AlternateContent'
SHAPES = {'sp', 'grpSp', 'pic', 'cxnSp', 'graphicFrame', 'contentPart'}
KINDS = ('extension', 'attribute', 'alternate', 'branch', 'object')
XML_PARSER = ET.XMLParser(resolve_entities=False, load_dtd=False, no_network=True,
                          remove_comments=False, remove_pis=False, collect_ids=False)


def sha(data):
    return sha256(data).hexdigest()


def dump(data):
    return json.dumps(data, sort_keys=True, ensure_ascii=False, separators=(',', ':')).encode()


def guard(ok, message):
    if not ok:
        raise ValueError(message)


@lru_cache(maxsize=8192)
def qname(tag):
    n = ET.QName(tag)
    return n.namespace, n.localname


def local(node):
    return qname(node.tag)[1] if isinstance(node.tag, str) else ''


def attr_rid(node):
    return next((v for a, v in node.attrib.items() if qname(a)[0] in R and qname(a)[1] == 'id'), None)


def prefix_list(node, value):
    return [node.nsmap.get(p, 'unbound:' + p) for p in value.split()]


def normalized_attr(node, key, value):
    if (node.tag == '{' + MC + '}Choice' and key == 'Requires') or key in (
            '{' + MC + '}Ignorable', '{' + MC + '}MustUnderstand'):
        return prefix_list(node, value)
    return value


def payload(node):
    """Expanded names, sorted attributes, retained child order and text."""
    if not isinstance(node.tag, str):
        return [ET.tostring(node, encoding='unicode', with_tail=False)]
    attrs = [(key, normalized_attr(node, key, value)) for key, value in sorted(node.attrib.items())]
    text = node.text
    if len(node) and text and text.isspace() and node.get('{' + XML + '}space') != 'preserve':
        text = None
    children = [[payload(c), c.tail if c.tail and not c.tail.isspace() else None] for c in node]
    return node.tag, attrs, text, children


def resolve_pairs(manifest, fixtures, external):
    by_name = defaultdict(list)
    for path in fixtures.rglob('*.pptx'):
        by_name[path.name].append(path)
    for key, info in sorted(manifest.items()):
        guard(re.fullmatch(r'P\d{3}', key), key)
        original = [p for p in by_name[info['name']] if sha(p.read_bytes()) == info['source']['sha256']]
        explicit = external / (key + '.pptx')
        if explicit.is_file():
            saved = explicit
        elif 'session' in info:
            file = info['session']['file']
            guard(Path(file).name == file, 'Unexpected session filename')
            saved = external / 'controls' / key / file
        else:
            saved = external / ('991216' + key[1:] + '.pptx')
        guard(len(original) == 1 and sha(saved.read_bytes()) == info['result']['sha256'],
              key + ': missing or ambiguous source or wrong resave')
        yield key, original[0], saved


def shape_attr(node, attr):
    if local(node) in SHAPES:
        for nv in node:
            if local(nv).startswith('nv'):
                for child in nv:
                    if local(child) == 'cNvPr':
                        return child.get(attr)
    return None


def shape_id(node):
    return shape_attr(node, 'id')


def native_kind(node):
    kind = local(node)
    if kind == 'graphicFrame':
        data = node.find('./{*}graphic/{*}graphicData')
        return 'graphicFrame:' + (data.get('uri', '').rsplit('/', 1)[-1] if data is not None else '?')
    if kind == 'pic':
        for child in node.iter():
            if local(child) in ('audioFile', 'videoFile', 'wavAudioFile', 'svgBlip'):
                return 'pic:' + local(child)
    if kind == 'sp' and next(node.iterfind('.//{*}oMath'), None) is not None:
        return 'sp:math'
    return kind


def address_name(node):
    # P084 is Strict on input and Transitional in the External output. Only
    # structural host addresses use aliases. Actual extension keys, XML
    # hashes, attributes and choice namespaces remain fully qualified.
    ns, name = qname(node.tag)
    aliases = {
        'http://purl.oclc.org/ooxml/presentationml/main': 'http://schemas.openxmlformats.org/presentationml/2006/main',
        'http://purl.oclc.org/ooxml/drawingml/main': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'http://purl.oclc.org/ooxml/drawingml/chart': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    }
    return '{' + aliases[ns] + '}' + name if ns in aliases else node.tag


def vendor_attr(node, key):
    ns, _ = qname(key)
    if ns in R or ns == XML:
        return False
    owner = qname(node.tag)[0]
    # Track qualified foreign attributes and unqualified values on non-core
    # elements, including VML, External, test-specific namespaces and mc:Choice.
    scope = ns or owner
    if scope == MC:
        return 'mc'
    if scope and scope.startswith(('http://schemas.microsoft.com/', 'urn:schemas-microsoft-com:',
                                   *filter(None, os.getenv('MOKREW_EXTENSION_NAMESPACES','').split(',')))):
        return 'vendor'
    if scope and not scope.startswith(('http://schemas.openxmlformats.org/', 'http://purl.oclc.org/ooxml/')):
        return 'other'
    return None


def part_roots(package):
    overrides, defaults = {}, {}
    for child in ET.fromstring(package.read('[Content_Types].xml'), XML_PARSER):
        if local(child) == 'Override':
            overrides[package.resolve(child.get('PartName').lstrip('/'))] = child.get('ContentType')
        elif local(child) == 'Default':
            defaults[child.get('Extension').lower()] = child.get('ContentType')
    relations, roots = defaultdict(dict), {}
    paths = {name for name, _ in package.files.values()}
    for part in sorted(paths):
        mime = overrides.get(part, defaults.get(part.rsplit('.', 1)[-1].lower(), ''))
        if not (part.lower().endswith(('.xml', '.vml', '.rels', '.inkml')) or mime.endswith('+xml')):
            continue
        root = ET.fromstring(package.read(part), XML_PARSER)
        guard(not root.getroottree().docinfo.doctype, 'Unexpected DTD in ' + part)
        if part.lower().endswith('.rels'):
            source = '' if part == '_rels/.rels' else package.resolve(part.replace('/_rels/', '/')[:-5])
            for rel in root:
                if local(rel) != 'Relationship':
                    continue
                rid, target = rel.get('Id'), rel.get('Target', '')
                guard(rid not in relations[source], 'Duplicate relationship in ' + part)
                if rel.get('TargetMode') == 'External':
                    # Preserve only the hash and presence of an external address.
                    value = dict(mode='external' if target else 'empty-external', hash=sha(target.encode()))
                else:
                    candidate = re.split('[?#]', target, maxsplit=1)[0]
                    name = posixpath.normpath(posixpath.join(posixpath.dirname(source), candidate)).lstrip('/')
                    name = package.resolve(name)
                    value = dict(mode='internal' if name in paths else 'missing', part=name)
                relations[source][rid] = dict(type=rel.get('Type'), **value)
        elif part != '[Content_Types].xml':
            roots[part] = root
    return roots, relations


def inspect(path, known):
    with ZipFile(path) as archive:
        package = Package(archive)
        roots, relations = part_roots(package)
        owners = defaultdict(set)
        pages = []
        external = []
        children = defaultdict(list)
        for source, items in relations.items():
            for rid, rel in items.items():
                if 'part' in rel:
                    children[source, rel['type'].rsplit('/', 1)[-1]].append(rel['part'])
                else:
                    external.append([source, rid, rel])
        [main] = children['', 'officeDocument']
        owners[main].add('presentation')
        for t in ['presProps', 'viewProps', 'tableStyles', 'notesMaster', 'handoutMaster', 'authors',
                  'commentAuthors', 'core-properties', 'extended-properties', 'custom-properties']:
            for origin in ['', main]:
                targets = children[origin, t]
                if len(targets) == 1:
                    owners[targets[0]].add(t)
        for decl in roots[main].findall('./{*}sldIdLst/{*}sldId'):
            sid = decl.get('id')
            part = relations[main][attr_rid(decl)]['part']
            guard(local(roots[part]) == 'sld', 'Non-slide in page list')
            owners[part].add('slide:' + sid)
            for notes in children[part, 'notesSlide']:
                owners[notes].add('notes:' + sid)
            pages.append(dict(id=sid, part=part, layouts=children[part, 'slideLayout']))
        ids = [page['id'] for page in pages]
        guard(len(set(ids)) == len(ids) and ids == [p['id'] for p in known['slides']], 'Page identity mismatch')
        for decl in roots[main].findall('./{*}sldMasterIdLst/{*}sldMasterId'):
            part = relations[main][attr_rid(decl)]['part']
            base = 'master:' + decl.get('id')
            owners[part].add(base)
            for layout in roots[part].findall('./{*}sldLayoutIdLst/{*}sldLayoutId'):
                target = relations[part][attr_rid(layout)]['part']
                owners[target].add(base + '/layout:' + layout.get('id'))
        for page in pages:
            page['layoutKeys'] = [sorted(owners[p]) for p in page['layouts']]
            page['masterKeys'] = [sorted(owners[m]) for p in page['layouts'] for m in children[p, 'slideMaster']]
            page['transitions'] = [dict(
                branch=local(t.getparent()), effects=[c.tag for c in t if local(c) not in ('sndAc', 'extLst')],
                timing={qname(a)[1]: v for a, v in t.attrib.items()
                        if qname(a)[1] in ('dur', 'advTm', 'advClick', 'spd')})
                for t in roots[page['part']].findall('.//{*}transition')]
        for part, anchors in list(owners.items()):
            for kind in ['theme', 'themeOverride', 'comments', 'vmlDrawing']:
                for target in children[part, kind]:
                    for anchor in anchors:
                        owners[target].add(anchor + '/' + kind)
        for source, root in roots.items():
            if local(root) != 'sld':
                continue
            for obj in root.iter():
                sid = shape_id(obj)
                if sid is None or not owners[source]:
                    continue
                for item in obj.iter():
                    for key, value in item.attrib.items():
                        if qname(key)[0] not in R:
                            continue
                        rel = relations[source].get(value)
                        if not rel or 'part' not in rel or rel['type'].rsplit('/', 1)[-1] not in {
                            'chart', 'chartEx', 'diagramData', 'diagramColors', 'diagramLayout', 'diagramQuickStyle',
                            'image', 'ink', 'model3d', 'oleObject', 'package', 'video', 'audio', 'media'}:
                            continue
                        if item is not obj and next((p for p in item.iterancestors() if shape_id(p) is not None), None) is not obj:
                            continue
                        for anchor in owners[source]:
                            owners[rel['part']].add(anchor + '/object:' + sid + '/' + rel['type'].rsplit('/', 1)[-1])
        for part, anchors in list(owners.items()):
            for kind in ['chartStyle', 'chartColorStyle', 'diagramDrawing']:
                for target in children[part, kind]:
                    for anchor in anchors:
                        owners[target].add(anchor + '/' + kind)

        @lru_cache(maxsize=None)
        def digest(part):
            return sha(package.read(part))

        def references(part, node):
            result = []
            for child in node.iter():
                for key, value in child.attrib.items():
                    if qname(key)[0] not in R:
                        continue
                    rel = relations[part].get(value, {'mode': 'unbound'})
                    item = dict(key=key, id=value, **rel)
                    if rel['mode'] == 'internal':
                        target = rel['part']
                        item['hash'] = digest(target)
                        if rel['type'].rsplit('/', 1)[-1] in {'chart', 'chartEx', 'diagramData'}:
                            item['assets'] = [dict(id=rid, **link,
                                **({'hash': digest(link['part'])} if link['mode'] == 'internal' else {}))
                                for rid, link in sorted(relations[target].items())]
                        target_xml = roots.get(target)
                        if target_xml is not None and rel['type'].endswith('/diagramData'):
                            # The extension refers back to the owning SLIDE's
                            # relationships, including when data parts are shared.
                            caches = []
                            for ext in target_xml.findall('.//{*}dataModelExt'):
                                rid = ext.get('relId')
                                cache = relations[part].get(rid, {'mode': 'unbound'})
                                caches.append(dict(id=rid, **cache, **(
                                    {'hash': digest(cache['part'])} if cache['mode'] == 'internal' else {})))
                            item['drawingCaches'] = caches
                        if target_xml is not None and rel['type'].endswith(('/chart', '/chartEx')):
                            tags = Counter(local(x) for x in target_xml.iter())
                            item['chart'] = dict(
                                plots=[local(x) for x in target_xml.iter() if local(x).endswith('Chart')],
                                axes=sum(tags[k] for k in ['valAx', 'catAx', 'dateAx', 'serAx', 'axis']),
                                series=tags['ser'] + tags['series'], formulae=tags['f'],
                                caches=tags['numCache'] + tags['strCache'] + tags['multiLvlStrCache'],
                                literals=tags['numLit'] + tags['strLit'],
                                externalData=[attr_rid(x) for x in target_xml.findall('.//{*}externalData')])
                    result.append(item)
            return result

        records = {name: [] for name in KINDS}
        groups = {}
        census = Counter()
        for part, root in sorted(roots.items()):
            tree = root.getroottree()
            bindings = sorted(owners[part])
            scope = dict(root=root.tag, owners=bindings)
            groups[part] = scope
            scope['hash'] = digest(part)

            def store(category, node, host, key, **values):
                records[category].append(dict(part=part, xpath=tree.getpath(node), host=host, key=key, **values))

            def walk(node, base, ordinal, group, preview=False):
                name = local(node)
                if not name:
                    return
                sid = shape_id(node)
                in_shape = sid is not None and qname(node.tag)[0] in P | {
                    'http://schemas.microsoft.com/office/powerpoint/2010/main'}
                segment = address_name(node) + '[' + str(ordinal) + ']'
                if in_shape:
                    segment = '#' + sid
                if node.tag == AC:
                    # Identify an object wrapper by its direct branch members.
                    # Use the enclosing slot for transition/style wrappers.
                    object_slots = sorted({shape_id(obj) for branch in node for obj in branch if shape_id(obj)})
                    if object_slots:
                        segment = 'AlternateContent(' + ','.join(object_slots) + ')'
                host = base + '/' + segment
                if in_shape:
                    object_name = shape_attr(node, 'name')
                    store('object', node, host, 'object', id=sid, kind=native_kind(node), groups=group,
                          nameHash=sha(object_name.encode()) if object_name else None,
                          placeholder=[dict(x.attrib) for nv in node if local(nv).startswith('nv')
                                       for x in nv.findall('.//{*}ph')],
                          nestedPreview=preview, branch=any(a.tag == AC for a in node.iterancestors()),
                          payload=sha(dump(payload(node))), refs=references(part, node))
                    group = [*group, sid]
                if node.tag == AC:
                    store('alternate', node, host, 'wrapper', payload=sha(dump(payload(node))),
                          branches=[local(branch) for branch in node if local(branch)])
                if node.getparent() is not None and node.getparent().tag == AC:
                    required = prefix_list(node, node.get('Requires', ''))
                    store('branch', node, host, name, requires=required, lexical=node.get('Requires'),
                          children=[c.tag for c in node if local(c)], payload=sha(dump(payload(node))),
                          shapes=[[shape_id(obj), native_kind(obj)] for obj in node.iter() if shape_id(obj)],
                          refs=references(part, node))
                if name == 'ext' and (node.get('uri') or (node.getparent() is not None and local(node.getparent()) == 'extLst')):
                    uri = node.get('uri', '')
                    # The extension's position among *other* URIs can change.
                    # Match on the owning XML path and complete URI/QName.
                    host = base + '/ext(' + uri + ')'
                    contents = [child for child in node if local(child)]
                    for child in contents or [node]:
                        tag = child.tag if contents else '<empty>'
                        store('extension', child, base, [uri, tag], uri=uri, qname=tag,
                              payload=sha(dump(payload(child))), wrapper=sha(dump(payload(node))),
                              refs=references(part, child))
                        if uri and contents and part.endswith('.xml') and not part.startswith('docProps/'):
                            census[uri + ' ' + tag] += 1
                for attr, value in sorted(node.attrib.items()):
                    scope_type = vendor_attr(node, attr)
                    if scope_type:
                        store('attribute', node, host, attr, element=node.tag, scopeType=scope_type,
                              payload=sha(dump(normalized_attr(node, attr, value))))
                seen = Counter()
                for child in node:
                    if not local(child):
                        continue
                    seen[address_name(child)] += 1
                    walk(child, host, seen[address_name(child)], group, preview or name == 'oleObj')

            walk(root, '', 1, [])
        guard(census == Counter(known['extensions']), 'Extension census differs from locked control ' + path.name)
        return dict(pages=pages, scopes=groups, records=records, external=external)


def aligned(left, right, category):
    rows = []
    lhs, rhs = left['records'][category], right['records'][category]
    by_scope, per_key, keys = [], [], []
    for side, items in [(left, lhs), (right, rhs)]:
        scope_counts = Counter(tuple(s['owners']) for s in side['scopes'].values())
        by_scope.append(scope_counts)
        index = defaultdict(list)
        for num, item in enumerate(items):
            scope = tuple(side['scopes'][item['part']]['owners'])
            index[scope, item['host'], dump(item['key'])].append(num)
        per_key.append(index)
        keys.append(Counter(dump(item['key']) for item in items))

    for address in sorted(set(per_key[0]) | set(per_key[1])):
        scope, host, key = address
        aa, bb = [ix.get(address, []) for ix in per_key]
        one = len(aa) == len(bb) == 1
        absent = not keys[1][key]
        if not scope or by_scope[0][scope] != 1 or by_scope[1][scope] != 1:
            status = 'unpairedScope'
        elif len(aa) > 1 or len(bb) > 1:
            status = 'ambiguous'
        elif not aa:
            status = 'newAtAddress'
        elif not bb:
            status = 'missingAtAddress'
        elif one:
            a, b = lhs[aa[0]], rhs[bb[0]]
            if category == 'object' and a['kind'] != b['kind']:
                status = 'kindChanged'
            elif category == 'object' and a['nameHash'] and b['nameHash'] and a['nameHash'] != b['nameHash']:
                status = 'nameMismatch'
            elif category == 'branch' and a['requires'] != b['requires']:
                status = 'requiresChanged'
            elif category == 'branch' and a['children'] != b['children']:
                status = 'childrenChanged'
            elif a['payload'] != b['payload']:
                status = 'payloadChanged'
            elif a.get('wrapper') != b.get('wrapper'):
                status = 'wrapperChanged'
            elif a.get('refs') != b.get('refs'):
                status = 'bindingChanged'
            else:
                status = 'same'
        else:
            raise AssertionError(address)
        row = dict(source=aa, result=bb, status=status)
        if one and left['scopes'][lhs[aa[0]]['part']]['root'] != right['scopes'][rhs[bb[0]]['part']]['root']:
            row['differentHostRoot'] = True
        if category in ('extension', 'attribute') and aa and absent:
            row['keyAbsentInResult'] = True
        if category == 'object' and not one and scope:
            # Cross-check reuse of an id outside its old branch/group without
            # equating a static fallback to the missing native object.
            if aa:
                ids = {lhs[n]['id'] for n in aa}
                row['candidateIds'] = [i for i, obj in enumerate(rhs)
                                       if obj['id'] in ids and tuple(right['scopes'][obj['part']]['owners']) == scope]
        rows.append(row)
    guard(sorted(i for row in rows for i in row['source']) == list(range(len(lhs))), 'Source coverage gap')
    guard(sorted(i for row in rows for i in row['result']) == list(range(len(rhs))), 'Resave coverage gap')
    return rows


def compare(source, result):
    records = {category: aligned(source, result, category) for category in KINDS}
    page_comparison = []
    for a, b in zip(source['pages'], result['pages'], strict=True):
        guard(a['id'] == b['id'], 'No stable paired page key')
        page_comparison.append(dict(id=a['id'], layoutIdentity=a['layoutKeys'] == b['layoutKeys'],
                                    masterIdentity=a['masterKeys'] == b['masterKeys']))
    return dict(source=source, result=result, matches=records, pageComparison=page_comparison)


def summarize(cases):
    output = {}
    for category in KINDS:
        entry = {}
        for side in ['source', 'result']:
            by_status = Counter()
            for pair in cases.values():
                for row in pair['matches'][category]:
                    if row[side]:
                        by_status[row['status']] += len(row[side])
            entry[side] = dict(total=sum(by_status.values()), byStatus=by_status)
        output[category] = entry
    return output


def review_index(cases):
    out = {}
    for key, case in cases.items():
        summary = {}
        for category in KINDS:
            counter = Counter()
            for row in case['matches'][category]:
                counter[row['status']] += len(row['source'])
            summary[category] = dict(source=sum(counter.values()),
                                     result=len(case['result']['records'][category]),
                                     sourceStatus={k: n for k, n in counter.items() if n})
        summary['extension']['absentPackageWide'] = sum(len(r['source']) for r in case['matches']['extension']
                                                       if r.get('keyAbsentInResult'))
        summary['changedLayoutOrMasterKeys'] = [p['id'] for p in case['pageComparison']
                                                if not p['masterIdentity'] or not p['layoutIdentity']]
        out[key] = summary
    return out


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('manifest', type=Path)
    cli.add_argument('fixtures', type=Path)
    cli.add_argument('external', type=Path)
    cli.add_argument('output', type=Path)
    options = cli.parse_args()
    manifest = json.loads(options.manifest.read_bytes())
    guard(len(manifest) == 94, 'Expected the 94 original External controls')
    pairs = {}
    locked = []
    for key, raw, resaved in resolve_pairs(manifest, options.fixtures, options.external):
        meta = manifest[key]
        left, right = inspect(raw, meta['source']), inspect(resaved, meta['result'])
        pair = compare(left, right)
        for tag, path in [('source', raw), ('result', resaved)]:
            expected = meta[tag]['sha256']
            pair[tag]['sha256'] = expected
            locked.append((path, expected))
        pair['fixture'] = raw.relative_to(options.fixtures).as_posix()
        pairs[key] = pair
    guard(all(sha(p.read_bytes()) == h for p, h in locked), 'A control changed during the scan')
    summary = dict(files=len(pairs), parts=sum(len(c[side]['scopes']) for c in pairs.values()
                                               for side in ('source', 'result')),
                   pages=sum(len(case['pageComparison']) for case in pairs.values()), categories=summarize(pairs))
    guard(summary['pages'] == 519, 'Unexpected page count')
    archive = dict(summary=summary, inputsHash=sha(options.manifest.read_bytes()),
                   scriptHash=sha(Path(__file__).read_bytes()), index=review_index(pairs), cases=pairs)
    with options.output.open('xb') as destination:
        destination.write(gzip.compress(dump(archive) + b'\n', compresslevel=6, mtime=0))
    print(json.dumps(summary, indent=2, sort_keys=True))


if __name__ == '__main__':
    main()

