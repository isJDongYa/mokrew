#!/usr/bin/env python3
"""AB-04: compare 94 SHA-locked source/External packages. No external target is opened.

Arguments: control manifest, AB-05 scope evidence, test1 PPTX fixture directory,
External resave root, new .json.gz report. Requires Python 3.10+ and lxml.
"""
import argparse
from collections import Counter, defaultdict, deque
import gzip
import json
from pathlib import Path
import posixpath
import re
import runpy
from zipfile import ZipFile
from lxml import etree as ET

tools = runpy.run_path(str(Path(__file__).with_name('check-pptx-handoff-extensions.py')))
Package, resolve_pairs, part_roots = (tools[n] for n in ('Package', 'resolve_pairs', 'part_roots'))
sha, dump, guard, parser = (tools[n] for n in ('sha', 'dump', 'guard', 'XML_PARSER'))
qname, local, shape_id, r_namespaces = (tools[n] for n in ('qname', 'local', 'shape_id', 'R'))
TYPES = '[Content_Types].xml'
BINARY_ROLES = {'image', 'audio', 'video', 'media', 'font', 'package', 'oleObject',
                'model3d', 'caption', 'track', 'thumbnail', 'ink', 'hdphoto', 'printerSettings'}


def location(node):
    """Reference sites are qualified by page/part, containing object and branch."""
    result = []
    while node is not None:
        ident = shape_id(node)
        if ident is not None:
            result.append('#' + ident)
        else:
            index = sum(1 for _ in node.itersiblings(tag=node.tag, preceding=True)) + 1
            result.append(node.tag + '[' + str(index) + ']')
        node = node.getparent()
    return '/'.join(reversed(result))


def inventory(filename, expected, prior):
    package_sha = sha(filename.read_bytes())
    guard(package_sha == expected['sha256'] == prior['sha256'], 'Input hash mismatch')
    with ZipFile(filename) as zipfile:
        package = Package(zipfile)
        roots, rels = part_roots(package)
        defaults, overrides = {}, {}
        for node in ET.fromstring(package.read(TYPES), parser):
            if local(node) == 'Default':
                defaults[node.get('Extension').lower()] = node.get('ContentType')
            elif local(node) == 'Override':
                overrides[package.resolve(node.get('PartName').lstrip('/'))] = node.get('ContentType')
        parts, files = {}, {}
        for name, physical in sorted(package.files.values()):
            raw = package.read(name)
            default = None if name == TYPES else defaults.get(name.rsplit('.', 1)[-1].lower())
            kind = 'types' if name == TYPES else 'relations' if name.endswith('.rels') else 'content'
            parts[name] = dict(hash=sha(raw), size=len(raw), kind=kind,
                               declaration='override' if name in overrides else 'default' if default else None,
                               mime=overrides.get(name, default), inbound=0, explicit=0, direct=0,
                               owners=prior['scopes'].get(name, {}).get('owners', []))
            if len(physical) != 1 or physical[0] != name:
                parts[name]['pieces'] = physical
            if kind == 'relations':
                owner = '' if name == '_rels/.rels' else package.resolve(name.replace('/_rels/', '/')[:-5])
                files[owner] = name
        guard(len(parts) == expected['files'], 'Logical part count mismatch')
        guard(Counter(item['mime'] for name, item in parts.items() if name != TYPES and item['mime'])
              == expected['contentTypes'], 'Content type census mismatch')
        guard(sorted(set(overrides) - parts.keys()) == expected['unmatchedOverrides'], 'Override mismatch')
        edges, lookup, children = [], {}, defaultdict(list)
        for source, records in sorted(rels.items()):
            raw_rels = ET.fromstring(package.read(files[source]), parser)
            raw_attrs = {r.get('Id'): r.attrib for r in raw_rels if local(r) == 'Relationship'}
            for rid, rel in sorted(records.items()):
                attrs = raw_attrs[rid]
                edge = dict(source=source, id=rid, role=rel['type'].rsplit('/', 1)[-1], **rel,
                            sites=[], indirect=[], nonIdAttributes=sha(dump(sorted(
                                (k, v) for k, v in attrs.items() if k != 'Id'))))
                if 'part' in rel:
                    raw = attrs.get('Target', '')
                    edge.update(raw=raw, suffix=raw[len(re.split('[?#]', raw, maxsplit=1)[0]):])
                    if edge['mode'] == 'internal':
                        parts[edge['part']]['inbound'] += 1
                lookup[source, rid] = edge
                children[source].append(len(edges))
                edges.append(edge)
        guard(Counter(e['role'] for e in edges) == expected['relationships'], 'Relationship count mismatch')

        # Implicit links also count for OPC traversal. Relationship parts are
        # administrative records attached to the owners, not document content.
        parts[TYPES]['distance'] = 0
        todo = deque([('', 0)])
        while todo:
            source, distance = todo.popleft()
            if source in files:
                parts[files[source]]['distance'] = distance
            for idx in children[source]:
                e = edges[idx]
                if e['mode'] == 'internal' and 'distance' not in parts[e['part']]:
                    parts[e['part']]['distance'] = distance + 1
                    todo.append((e['part'], distance + 1))
        for e in edges:
            e['reachableOwner'] = not e['source'] or 'distance' in parts.get(e['source'], {})

        direct, unbound, empty = Counter(), [], []
        for source, root in sorted(roots.items()):
            for node in root.iter():
                if not local(node):
                    continue
                for attr, rid in sorted(node.attrib.items()):
                    namespace, key = qname(attr)
                    vml = namespace == 'urn:schemas-microsoft-com:office:office' and key == 'relid'
                    if namespace not in r_namespaces and not vml:
                        continue
                    edge = lookup.get((source, rid))
                    site = [location(node), attr]
                    if not rid:
                        empty.append(dict(source=source, site=site))
                        continue
                    if not edge:
                        unbound.append(dict(source=source, id=rid, site=site))
                        continue
                    edge['sites'].append(site)
                    if source.endswith('.xml') and not source.startswith('docProps/') and rid and not vml:
                        direct[edge['role']] += 1
        guard(direct == expected['references'], 'Explicit XML reference count mismatch')
        for e in edges:
            if e['role'] == 'diagramData' and e['mode'] == 'internal':
                for ext in roots[e['part']].findall('.//{*}dataModelExt'):
                    ref = lookup.get((e['source'], ext.get('relId')))
                    where = [e['part'], location(ext), 'relId']
                    if ref:
                        ref['indirect'].append(where)
                    else:
                        unbound.append(dict(source=e['source'], id=ext.get('relId'), site=where))
        for e in edges:
            if e['mode'] == 'internal':
                part = parts[e['part']]
                part['explicit'] += len(e['sites']) + len(e['indirect'])
                part['direct'] += len(e['sites'])
        candidates = defaultdict(set)
        for e in edges:
            if e['mode'] == 'internal' and e['role'] in BINARY_ROLES:
                candidates[e['part']].add(e['role'])
        for p, item in parts.items():
            if p in expected['assets']:
                guard(item['hash'] == expected['assets'][p], 'Resource hash mismatch')
                item['controlAsset'] = True
            if p.startswith(('ppt/media/', 'ppt/embeddings/', 'ppt/fonts/')) or p in expected['assets']:
                candidates[p].add('stored')
            if item['kind'] == 'content' and p not in roots:
                candidates[p].add('binary')
        guard(sum('controlAsset' in part for part in parts.values()) == len(expected['assets']), 'Missing resource')
        for name, roles in candidates.items():
            parts[name]['resource'] = sorted(roles)
        return dict(sha256=package_sha, defaults=defaults, overrides=overrides,
                    staleOverrides=sorted(set(overrides) - parts.keys()), parts=parts, relParts=files,
                    edges=edges, unbound=unbound, emptyReferenceAttributes=empty)


def sites(edge):
    return dump([edge['sites'], edge['indirect']])


def pair_parts(a, b):
    """Assign two-way unique pairs. Do not break ties using the current rId or basename."""
    matches = {'': '', TYPES: TYPES}
    reverse = dict(matches)
    evidence = {TYPES: 'types'}
    sides = a, b

    def add_unique(indexes, reason):
        for key in sorted(indexes[0].keys() & indexes[1].keys()):
            left, right = [tab[key] for tab in indexes]
            if len(left) == len(right) == 1 and left[0] not in matches and right[0] not in reverse:
                matches[left[0]], reverse[right[0]] = right[0], left[0]
                evidence[left[0]] = reason

    def table(side, criterion):
        out = defaultdict(list)
        for name, part in side['parts'].items():
            if part['kind'] != 'content':
                continue
            if key := criterion(part):
                out[key].append(name)
        return out

    add_unique([table(side, lambda p: tuple(p['owners'])) for side in sides], 'scope')
    add_unique([table(side, lambda p: p['hash']) for side in sides], 'uniqueBytes')

    def by_owner(side, owner_keys):
        incoming = defaultdict(list)
        for e in side['edges']:
            if e['mode'] != 'internal':
                continue
            reference = owner_keys.get(e['source'])
            incoming[e['part']].append((reference, e['type'], sites(e), e['suffix']))
        out = defaultdict(list)
        for name, links in incoming.items():
            if all(owner is not None for owner, *_ in links):
                out[tuple(sorted(links))].append(name)
        return out

    while True:
        size = len(matches)
        add_unique([by_owner(a, matches), by_owner(b, {name: name for name in reverse})], 'incomingSites')
        if size == len(matches):
            break
    for source, other in list(matches.items()):
        one, two = a['relParts'].get(source), b['relParts'].get(other)
        if one and two:
            matches[one], reverse[two] = two, one
            evidence[one] = 'ownerRelationships'
    guard(len(matches) == len(reverse), 'Non-bijective part map')
    pairs = []
    for p, q in sorted(matches.items()):
        if not p:
            continue
        x, y = a['parts'][p], b['parts'][q]
        pairs.append(dict(source=p, result=q, basis=evidence[p],
                          differences=[k for k in ('hash', 'mime', 'declaration', 'inbound', 'direct', 'explicit')
                                       if x[k] != y[k]],
                          reachedBoth='distance' in x and 'distance' in y,
                          reachabilityChanged=('distance' in x) != ('distance' in y)))
    return matches, reverse, pairs

def pair_edges(a, b, pairs, reverse):
    def index(side, source_ids):
        buckets = defaultdict(list)
        unmatched = []
        for idx, edge in enumerate(side['edges']):
            if edge['mode'] in ('missing', 'empty-external'):
                reason = 'broken'
            elif edge['source'] not in source_ids:
                reason = 'ownerUnpaired'
            elif edge['mode'] == 'internal' and edge['part'] not in source_ids:
                reason = 'targetUnpaired'
            else:
                target = edge.get('hash') if edge['mode'] == 'external' else source_ids[edge['part']]
                key = (source_ids[edge['source']], edge['type'], edge['mode'], target, edge.get('suffix', ''))
                buckets[key].append(idx)
                continue
            unmatched.append(dict(index=idx, reason=reason))
        return buckets, unmatched

    one, unresolved_a = index(a, pairs)
    two, unresolved_b = index(b, {k: k for k in reverse})
    records = []
    for key in sorted(one.keys() | two.keys()):
        x, y = one[key], two[key]
        if len(x) <= 1 and len(y) <= 1:
            groups = [(x, y)]
        else:
            # Repeated relationships to the same part require unique reference sites.
            m, n = defaultdict(list), defaultdict(list)
            for indexes, side, group in [(x, a, m), (y, b, n)]:
                for idx in indexes:
                    group[sites(side['edges'][idx])].append(idx)
            groups = [(m[k], n[k]) for k in sorted(m.keys() | n.keys())]
        for aa, bb in groups:
            if len(aa) != 1 or len(bb) != 1:
                reason = 'ambiguous' if x and y else 'noEquivalentEdge'
                for seq, dst in [(aa, unresolved_a), (bb, unresolved_b)]:
                    dst.extend(dict(index=i, reason=reason) for i in seq)
                continue
            i, j = aa[0], bb[0]
            p, q = a['edges'][i], b['edges'][j]
            internal = p['mode'] == 'internal'
            same_sites = sites(p) == sites(q)
            role = 'externalDigest'
            same_payload = same_mime = True
            if internal:
                old, new = a['parts'][p['part']], b['parts'][q['part']]
                same_payload = old['hash'] == new['hash']
                same_mime = old['mime'] == new['mime']
                role = 'internalPart'
            id_changed = p['id'] != q['id']
            same_count = len(p['sites']) + len(p['indirect']) == len(q['sites']) + len(q['indirect'])
            reached = p['reachableOwner'] and q['reachableOwner']
            only_id = (id_changed and reached and same_sites and same_payload and same_mime
                       and p['source'] == q['source'] and p.get('part') == q.get('part')
                       and p['nonIdAttributes'] == q['nonIdAttributes'])
            records.append(dict(source=i, result=j, target=role, idChanged=id_changed,
                                samePayload=same_payload, sameMime=same_mime, sameSites=same_sites,
                                sameReferenceCount=same_count, reachableOwners=reached, onlyIdOnEdge=only_id))
    for label, side, others in [('source', a, unresolved_a), ('result', b, unresolved_b)]:
        covered = sorted([r[label] for r in records] + [r['index'] for r in others])
        guard(covered == list(range(len(side['edges']))), 'Edge coverage gap/duplicate')
    return dict(pairs=records, source=unresolved_a, result=unresolved_b)


def summary_one(side):
    parts = side['parts']
    edges = side['edges']
    return dict(parts=len(parts), content=sum(p['kind'] == 'content' for p in parts.values()),
                unreachable=sum('distance' not in p for p in parts.values()),
                unreachableContent=sum('distance' not in p and p['kind'] == 'content' for p in parts.values()),
                noType=sum(p != TYPES and not item['mime'] for p, item in parts.items()),
                staleOverrides=len(side['staleOverrides']), relations=len(edges),
                direct=sum(len(e['sites']) for e in edges), indirect=sum(len(e['indirect']) for e in edges),
                unbound=len(side['unbound']), emptyAttributes=len(side['emptyReferenceAttributes']),
                resources=sum('resource' in p for p in parts.values()),
                **Counter(e['mode'] for e in edges))


def match_resources(a, b, mode):
    aa, bb = [Counter(row['hash'] for row in side['parts'].values() if mode in row) for side in (a, b)]
    return dict(source=sum(aa.values()), result=sum(bb.values()), matched=sum((aa & bb).values()),
                sourceUnmatched=sum((aa - bb).values()), resultUnmatched=sum((bb - aa).values()))


def coincidences(a, b):
    resources, external = defaultdict(lambda: [[], []]), defaultdict(lambda: [[], []])
    for side, graph in enumerate([a, b]):
        for name, item in graph['parts'].items():
            if 'resource' in item:
                resources[item['hash']][side].append(name)
        for i, edge in enumerate(graph['edges']):
            if edge['mode'] == 'external':
                external[edge['hash']][side].append(i)
    return dict(resourcePaths=resources, externalEdges=external)


def compare(a, b):
    forward, backward, part_records = pair_parts(a, b)
    edge_records = pair_edges(a, b, forward, backward)
    matched = edge_records['pairs']
    part_match = dict(paired=len(part_records), renamed=sum(e['source'] != e['result'] for e in part_records),
                      sourceUnpaired=len(a['parts']) - len(part_records),
                      resultUnpaired=len(b['parts']) - len(part_records),
                      reachabilityChanged=sum(e['reachabilityChanged'] for e in part_records),
                      **Counter(key for p in part_records for key in p['differences']))
    edge_match = dict(paired=len(matched), external=sum(e['target'] == 'externalDigest' for e in matched),
                      changedId=sum(e['idChanged'] for e in matched),
                      onlyIdOnEdge=sum(e['onlyIdOnEdge'] for e in matched),
                      sameIdPayloadChanged=sum(not e['idChanged'] and not e['samePayload'] for e in matched),
                      changedPayload=sum(not e['samePayload'] for e in matched),
                      changedSites=sum(not e['sameSites'] for e in matched),
                      changedCount=sum(not e['sameReferenceCount'] for e in matched))
    index = dict(source=summary_one(a), result=summary_one(b), parts=part_match, edges=edge_match,
                 sourceUnresolved=Counter(u['reason'] for u in edge_records['source']),
                 resultUnresolved=Counter(u['reason'] for u in edge_records['result']),
                 resources=match_resources(a, b, 'resource'), controlAssets=match_resources(a, b, 'controlAsset'))
    return index, dict(source=a, result=b, partMap=part_records, edgeMap=edge_records,
                       unpairedParts=dict(source=sorted(set(a['parts']) - forward.keys()),
                                          result=sorted(set(b['parts']) - backward.keys())))


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    for name in ('control', 'extensions', 'fixtures', 'external', 'output'):
        cli.add_argument(name, type=Path)
    opts = cli.parse_args()
    manifest = json.loads(opts.control.read_bytes())
    with gzip.open(opts.extensions) as f:
        previous = json.load(f)
    guard(previous['inputsHash'] == sha(opts.control.read_bytes()), 'Wrong scope control file')
    guard(len(manifest) == 94 and manifest.keys() == previous['cases'].keys(), 'Expected 94 controls')
    report = dict(inputs=previous['inputsHash'], scopes=sha(opts.extensions.read_bytes()),
                  script=sha(Path(__file__).read_bytes()), index={}, cases={}, totals=defaultdict(Counter))
    for key, source, saved in resolve_pairs(manifest, opts.fixtures, opts.external):
        prev = previous['cases'][key]
        a = inventory(source, manifest[key]['source'], prev['source'])
        b = inventory(saved, manifest[key]['result'], prev['result'])
        index, case = compare(a, b)
        case['fixture'] = source.relative_to(opts.fixtures).as_posix()
        case['byDigest'] = coincidences(a, b)
        report['cases'][key] = case
        report['index'][key] = index
        for k, v in index.items():
            report['totals'][k].update(v)
        for file, side in [(source, a), (saved, b)]:
            guard(sha(file.read_bytes()) == side['sha256'], 'Control changed on disk')
    with opts.output.open('xb') as out:
        out.write(gzip.compress(dump(report) + b'\n', compresslevel=6, mtime=0))
    print(json.dumps(report['totals'], sort_keys=True, indent=2))


if __name__ == '__main__':
    main()

