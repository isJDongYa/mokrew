# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check physical package differences independently for each requested visibility edit."""
from collections import Counter, defaultdict
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import gzip
import json
import re
import sys

MODES = ('I', 'F', 'II', 'IF', 'FI', 'FF')
PML = {
    'transitional': ('http://schemas.openxmlformats.org/presentationml/2006/main',
                     'http://schemas.openxmlformats.org/officeDocument/2006/relationships'),
    'strict': ('http://purl.oclc.org/ooxml/presentationml/main',
               'http://purl.oclc.org/ooxml/officeDocument/relationships'),
}
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
FOLD = str.maketrans('ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')
PIECE = re.compile(r'(.+)/\[(0|[1-9]\d*)\](\.last)?\.piece', re.ASCII | re.I)


def digest(data):
    return sha256(data).hexdigest()


def signature(value):
    return digest(json.dumps(value, sort_keys=True, ensure_ascii=False, separators=(',', ':')).encode())


def require(ok, reason):
    if not ok:
        raise ValueError(reason)


def part_key(path):
    # ASCII case folding only. Decode UTF-8 sequences, but keep a%21b distinct
    # from a!b. Encoded unreserved characters or separators are not part names.
    if path.translate(FOLD) == '[content_types].xml':
        return '[content_types].xml'
    for segment in path.split('/'):
        require(segment and not segment.endswith('.') and not re.search(
            r'[\x00-\x20\x7f-\x9f\\?#\[\]<>^|{}\x60"]|%(?![0-9A-Fa-f]{2})', segment), 'bad OPC part: '+path)
    for octet in re.findall(r'%([0-9a-fA-F]{2})', path):
        n = int(octet, 16)
        require(n >= 32 and n != 127 and not re.fullmatch(r'[A-Za-z0-9._~/\\-]', chr(n)),
                'invalid escape in part: '+path)
    return re.sub(r'(?:%[89a-fA-F][0-9a-fA-F])+',
                  lambda m: unquote(m[0], errors='strict'), path).translate(FOLD)


def resolve(owner, target):
    path = re.split(r'[?#]', target, maxsplit=1)[0]
    require(path and ':' not in path.split('/')[0] and path.split('/')[-1] not in ('.', '..'),
            'not an internal part: '+target)
    segments = [] if path.startswith('/') else owner.split('/')[:-1]
    for piece in path.removeprefix('/').split('/'):
        if piece == '..':
            require(segments, 'relationship climbs above root: '+target)
            segments.pop()
        elif piece != '.':
            segments.append(piece)
    return part_key('/'.join(segments))


def rels(owner):
    folder, sep, name = owner.rpartition('/')
    return folder+sep+'_rels/'+name+'.rels'


class Package:
    def __init__(self, raw, proof):
        self.parts = {}
        self.names = {}
        self.sha = {}
        split = defaultdict(list)
        counts = proof['pieces'] = {}
        with ZipFile(BytesIO(raw)) as archive:
            proof['items'] = len(archive.infolist())
            for item in archive.infolist():
                if item.is_dir():
                    continue
                name = item.filename
                data = archive.read(item)  # Read each entry by its own header and verify CRC.
                match = PIECE.fullmatch(name)
                if match:
                    split[part_key(match[1])].append((int(match[2]), bool(match[3]), name, data))
                else:
                    self.add(name, data)
        for key, pieces in split.items():
            pieces.sort(key=lambda value: value[0])
            counts[key] = [{'item': p, 'bytes': len(b), 'sha256': digest(b)} for _, _, p, b in pieces]
            require(all(idx == i and end == (i == len(pieces)-1)
                        for i, (idx, end, _, _) in enumerate(pieces)), 'invalid piece sequence: '+key)
            self.add(pieces[0][2].rsplit('/', 1)[0], b''.join(p[3] for p in pieces))
        for key in self.parts:
            path = key
            while '/' in path:
                path = path.rsplit('/', 1)[0]
                require(path not in self.parts, 'part with a child item: '+path)
        proof['parts'] = len(self.parts)
        proof['partSetSha256'] = signature(sorted(self.parts))
        proof['logicalSha256'] = signature(self.sha)
        relations = {k: v for k, v in self.sha.items() if k.endswith('.rels')}
        proof['relationshipParts'] = len(relations)
        proof['relationshipsSha256'] = signature(relations)
        proof['escapedNames'] = [p for p in self.names.values() if '%' in p or not p.isascii()]

    def add(self, name, data):
        key = part_key(name)
        require(key not in self.parts, 'duplicate logical part: '+name)
        self.names[key] = name
        self.parts[key] = data
        self.sha[key] = digest(data)

    def binary_keys(self):
        types = ET.fromstring(self.parts['[content_types].xml'])
        overrides, defaults = {}, {}
        for entry in types:
            if entry.tag.endswith('}Default'):
                defaults[entry.attrib['Extension'].translate(FOLD)] = entry.attrib['ContentType']
            if entry.tag.endswith('}Override'):
                overrides[part_key(entry.attrib['PartName'].removeprefix('/'))] = entry.attrib['ContentType']
        keys = set()
        for key in self.parts:
            kind = overrides.get(key, defaults.get(key.rsplit('.', 1)[-1], '')).lower().split(';')[0]
            if key == '[content_types].xml' or kind.endswith(('+xml', '/xml')):
                continue
            if not kind and key.endswith(('.xml', '.rels')):
                continue
            keys.add(key)
        return keys

    def link(self, owner, kind, rid=None):
        path = rels(owner)
        root = ET.fromstring(self.parts[path])
        require(root.tag == REL+'Relationships', 'invalid relationships root: '+path)
        candidates = [e for e in root.findall(REL+'Relationship')
                      if e.get('Type') == kind and (rid is None or e.get('Id') == rid)]
        require(len(candidates) == 1, f'ambiguous or missing {kind} in {path}, id={rid}')
        link = candidates[0]
        require(link.get('TargetMode', 'Internal') == 'Internal', 'external slide or presentation: '+path)
        return resolve(owner, link.attrib['Target'])

    def first_slide(self, family):
        presentation_ns, rid_ns = PML[family]
        p = '{'+presentation_ns+'}'
        presentation = self.link('', rid_ns+'/officeDocument')
        root = ET.fromstring(self.parts[presentation])
        require(root.tag == p+'presentation', 'unexpected presentation namespace')
        slides = root.findall(p+'sldIdLst/'+p+'sldId')
        require(slides, 'empty slide list')
        slide_id = slides[0].attrib['id']
        require(sum(x.get('id') == slide_id for x in slides) == 1, 'non-unique slide id: '+slide_id)
        rid = slides[0].attrib['{'+rid_ns+'}id']
        target = self.link(presentation, rid_ns+'/slide', rid)
        return dict(presentation=presentation, slideId=slide_id, relationshipId=rid, target=target,
                    targetRelationships=self.sha.get(rels(target)))


def slide(data, family):
    # Expanded XML names, sorted attributes, ordered nodes/text. Preserve
    # whitespace in text-bearing runs, instructions and xml:space="preserve".
    # Resolve prefixes in MCE directives so rebinding is visible as well.
    aliases = {}
    stack = []
    pending = []
    for event, node in ET.iterparse(BytesIO(data), events=('start-ns', 'start', 'end')):
        if event == 'start-ns':
            pending.append(node)
        elif event == 'start':
            ns = stack[-1] if stack else {}
            if pending:
                ns = {**ns, **dict(pending)}
                pending.clear()
            stack.append(ns)
            for key, value in node.attrib.items():
                if key in (MC+'Ignorable', MC+'MustUnderstand') or (node.tag == MC+'Choice' and key == 'Requires'):
                    aliases[node, key] = tuple(ns.get(prefix, prefix) for prefix in value.split())
                if key in (MC+'PreserveAttributes', MC+'ProcessContent', MC+'PreserveElements'):
                    aliases[node, key] = tuple((ns.get(s.partition(':')[0], s), s.partition(':')[2]) for s in value.split())
        else:
            stack.pop()
    root = node
    require(root.tag == '{'+PML[family][0]+'}sld', 'not a slide root: '+root.tag)
    show = root.attrib.pop('show', None)
    value = show.strip() if show is not None else 'true'
    require(value in ('0', 'false', '1', 'true'), f'unknown slide show value {show!r}')

    def structure(element, inherited=False):
        keep = element.get(XML_SPACE, 'preserve' if inherited else 'default') == 'preserve'
        textual = element.tag.rsplit('}', 1)[-1] in ('t', 'instrText', 'delText', 'delInstrText')
        def text(v):
            return v if v and (v.strip() or keep or textual) else ''
        return (element.tag, {k: (v, aliases[element, k]) if (element, k) in aliases else v for k, v in element.attrib.items()},
                text(element.text), [(structure(child, keep), text(child.tail)) for child in element])

    return {'show': show, 'hidden': value in ('0', 'false')}, structure(root)


def compare_tree(left, right, path='/sld'):
    def item(at, before, after):
        return {'at': at, 'before': str(before)[:160], 'after': str(after)[:160]}
    if left[0] != right[0]:
        return item(path+'/name()', left[0], right[0])
    for attr in sorted(left[1].keys() | right[1].keys()):
        a, b = left[1].get(attr), right[1].get(attr)
        if a != b:
            return item(path+'/@'+attr, a, b)
    if left[2] != right[2]:
        return item(path+'/text()', left[2], right[2])
    if len(left[3]) != len(right[3]):
        return item(path+'/count(*)', len(left[3]), len(right[3]))
    for i, ((a, tail_a), (b, tail_b)) in enumerate(zip(left[3], right[3]), 1):
        pos = path+'/'+a[0].rsplit('}', 1)[-1]+f'[{i}]'
        delta = compare_tree(a, b, pos)
        if delta:
            return delta
        if tail_a != tail_b:
            return item(pos+'/tail()', tail_a, tail_b)
    return None


def changed_part(key, original, actual):
    before, after = original.parts.get(key), actual.parts.get(key)
    result = {'key': key, 'source': original.names.get(key), 'output': actual.names.get(key),
              'oldSha256': original.sha.get(key), 'newSha256': actual.sha.get(key)}
    # A half-open envelope of all byte changes, not an edit script.
    a, b = before or b'', after or b''
    lead = next((i for i, (x, y) in enumerate(zip(a, b)) if x != y), min(len(a), len(b)))
    tail = 0
    while tail < min(len(a), len(b))-lead and a[-1-tail] == b[-1-tail]:
        tail += 1
    result.update(oldBytes=len(a), newBytes=len(b), start=lead, oldEnd=len(a)-tail, newEnd=len(b)-tail)
    return result


def read_zip(path, proof):
    data = path.read_bytes()
    proof.update(sha256=digest(data), bytes=len(data))
    return Package(data, proof)


def inspect(pkg, family, proof):
    identity = proof['first'] = pkg.first_slide(family)
    target = identity['target']
    proof['path'] = pkg.names[target]
    visibility, tree = slide(pkg.parts[target], family)
    proof.update(visibility=visibility, slideSha256=pkg.sha[target], exceptShowSha256=signature(tree))
    return tree


def verify(row, fixtures, output):
    code, family = row['id'], row['family']
    base = {'issues': []}
    result = {'id': code, 'name': row['name'], 'family': family, 'expectedSha256': row['hash'],
              'expectedTarget': row['target'], 'source': base, 'outputs': {}}
    directory = output / code
    original = tree = None
    binaries = set()
    target = part_key(row['target'])
    try:
        src = (fixtures / row['name']).resolve()
        require(fixtures in src.parents, 'fixture outside selected directory')
        original = read_zip(src, base)
        if base['sha256'] != row['hash'] or base['bytes'] != row['bytes']:
            base['issues'].append('fixture digest or size differs from manifest')
        if (directory/'S0.pptx').exists():
            base['copySha256'] = digest((directory/'S0.pptx').read_bytes())
            if base['copySha256'] != base['sha256']:
                base['issues'].append('S0 copy differs from fixture')
        binaries = original.binary_keys()
        base['binary'] = {original.names[k]: original.sha[k] for k in sorted(binaries)}
        tree = inspect(original, family, base)
        if base['first']['target'] != target or base['visibility']['hidden'] != row['originalHidden']:
            base['issues'].append('first page or visibility differs from manifest')
    except Exception as exc:
        base['issues'].append(f'{type(exc).__name__}: {exc}')
    for mode in MODES:
        previous = base if len(mode) == 1 else result['outputs'][mode[0]]
        expected = not row['originalHidden'] if len(mode) == 1 else row['originalHidden']
        report = result['outputs'][mode] = {'from': mode[:-1] or 'S0', 'inputSha256': previous.get('sha256'),
                                          'expectedHidden': expected, 'issues': []}
        errors = report['issues']
        if base['issues']:
            errors.append('source validation failed')
        if len(mode) == 2 and previous['issues']:
            errors.append('first-round validation failed')
        try:
            pkg = read_zip(directory/(mode+'.pptx'), report)
            require(original is not None, 'source package unavailable')
            old, new = original.parts, pkg.parts
            keys = sorted(old.keys() | new.keys())
            changed = [k for k in keys if old.get(k) != new.get(k)]
            report['rawChange'] = [original.names.get(k) or pkg.names[k] for k in changed]
            report['delta'] = [changed_part(k, original, pkg) for k in changed]
            report['missing'] = sorted(old.keys() - new.keys())
            report['added'] = sorted(new.keys() - old.keys())
            report['changedBinary'] = sorted(set(changed) & (binaries | pkg.binary_keys()))
            report['changedRelationships'] = [k for k in changed if k.endswith('.rels')]
            report['spelling'] = [[original.names[k], pkg.names[k]] for k in keys
                                  if k in old and k in new and original.names[k] != pkg.names[k]]
            if report['missing'] or report['added']:
                errors.append('logical part set changed')
            if report['changedBinary']:
                errors.append('independent binary payload changed')
            if report['changedRelationships']:
                errors.append('relationship bytes changed')
            if set(changed) - {target}:
                errors.append('non-target bytes changed')
            current = inspect(pkg, family, report)
            if report['first'] != base['first']:
                errors.append('presentation, first slide identity or relationships changed')
            if report['visibility']['hidden'] != expected:
                errors.append('effective visibility mismatch')
            if report['slideSha256'] == previous.get('slideSha256'):
                errors.append('no target change relative to preceding input')
            if tree != current:
                report['firstXmlDelta'] = compare_tree(tree, current) if tree else None
                errors.append('slide structure changed outside root show')
        except Exception as exc:
            errors.append(f'{type(exc).__name__}: {exc}')
        report['ok'] = not errors
    result['ok'] = not base['issues'] and all(item['ok'] for item in result['outputs'].values())
    return result


def main():
    if len(sys.argv) != 5:
        sys.exit(__doc__)
    fixtures, manifest, output, destination = (Path(item).resolve() for item in sys.argv[1:])
    require(not destination.exists(), 'proof path must be new')
    raw = manifest.read_bytes()
    scope = json.loads(raw)['records']
    standard = [r for r in scope if r.get('done') is True]
    authorized = [r for r in scope if r['id'] in ('P213', 'P217')]
    require(all(not r.get('done') for r in authorized), 'unexpected original permissions')
    rows = standard + authorized
    ids = {r['id'] for r in scope}
    require(rows and len(ids) == len(scope) and all(re.fullmatch(r'P[0-9]{3}', k) for k in ids), 'bad case IDs')
    records = [verify(row, fixtures, output) for row in rows]
    products = [item for case in records for item in case['outputs'].values()]
    summary = dict(manifestRecords=len(scope), cases=len(rows), products=len(products),
                   authorized=len(authorized), fullScope=(len(scope), len(standard), len(authorized)) == (257, 246, 2),
                   failed=sum(not p['ok'] for p in products),
                   failedCases=[case['id'] for case in records if not case['ok']],
                   verifiedSourceCopies=sum('copySha256' in r['source'] and
                                            r['source']['copySha256'] == r['source'].get('sha256') for r in records),
                   families=dict(Counter(r['family'] for r in rows)),
                   issues=dict(Counter(e for p in products for e in p['issues'])),
                   changedParts=sum(len(p.get('delta', [])) for p in products),
                   binaryChanges=sum(len(p.get('changedBinary', [])) for p in products),
                   relationshipChanges=sum(len(p.get('changedRelationships', [])) for p in products),
                   structuralChanges=sum('firstXmlDelta' in p for p in products))
    proof = dict(manifestSha256=digest(raw), oracleSha256=digest(Path(__file__).read_bytes()),
                 python=sys.version.split()[0], modes=MODES, summary=summary, records=records)
    with gzip.open(destination, 'xt', encoding='utf-8') as stream:
        json.dump(proof, stream, ensure_ascii=False, separators=(',', ':'))
    print(json.dumps(summary, ensure_ascii=False))
    if summary['failed'] or (len(scope) == 257 and not summary['fullScope']):
        sys.exit(1)


if __name__ == '__main__':
    main()
