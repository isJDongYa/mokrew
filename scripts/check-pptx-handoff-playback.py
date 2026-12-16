#!/usr/bin/env python3
"""AB-07. Compare existing External control packages offline. No playback or external resolution."""
import argparse
from collections import Counter
import gzip
import json
from pathlib import Path
import posixpath
import runpy
from xml.etree import ElementTree as ET

helpers = runpy.run_path(str(Path(__file__).with_name('check-pptx-handoff-text.py')))
tag, local, get, many, flag, attr, relation_id, digest, dump = (
    helpers[name] for name in ('tag', 'local', 'get', 'many', 'flag', 'attr', 'relation_id', 'digest', 'dump'))
SHAPES = helpers['SHAPES']


class Archive(helpers['Archive']):
    """Keep AlternateContent variants, media extensions and WebVTT bindings."""
    def xml(self, part):
        if part not in self.cache:
            self.cache[part] = ET.fromstring(self.opc.read(part))
        return self.cache[part]

    def target(self, owner, key):
        if not key:
            return None
        link = self.links(owner).get(key)
        if not link:
            return {'missing': key}
        role, path = link
        if not path:
            folder, base = posixpath.split(owner)
            rels = self.xml(posixpath.join(folder, '_rels', base + '.rels'))
            return dict(role=role, external=next(r.get('Target') for r in rels if r.get('Id') == key))
        if role == 'slide':
            return dict(role=role, page=self.pages.get(path), missing=path not in self.pages)
        if path.lower() not in self.opc.files:
            return dict(role=role, missing=path)
        raw = self.opc.read(path)
        target = dict(role=role, sha256=digest(raw), bytes=len(raw))
        if role == 'track' and path.lower().endswith('.vtt'):
            target['vtt'] = raw.decode('utf-8-sig')
        return target

    def props(self, e):
        return {local(k) if '/relationships}' in k else k: self.target(self.owner, v)
                if '/relationships}' in k else v for k, v in e.items()
                if local(k) != 'Ignorable'}

    def tree(self, e):
        if e is None:
            return None
        return [helpers['alias'](e.tag), self.props(e), e.text if e.text and e.text.strip() else None,
                [self.tree(c) for c in e]]


def collect_keys(row, side):
    result = {}
    for child in row['children']:
        if child[side]['kind'] != 'object':
            continue
        result[child[side]['key']] = child['source']['key']
        result.update(collect_keys(child, side))
    return result


def timing(arc, root, keys):
    nodes, edges, targets, media, builds = [], [], [], [], []
    def visit(e, path, parent=None, owner=None, behavior=None):
        typ = tag(e)
        if typ == 'cTn':
            owner = e.get('id')
            nodes.append(dict(id=owner, parent=parent, path=path, properties=arc.props(e), behavior=behavior))
            parent = owner
        elif typ in ('cBhvr', 'cMediaNode'):
            owner = attr(get(e, 'cTn'), 'id')
            if typ == 'cMediaNode':
                media.append(dict(id=owner, behavior=behavior, attributes=arc.props(e),
                                  targets=[keys.get(c.get('spid')) for c in e.iter() if tag(c) == 'spTgt']))
        elif typ in ('cond', 'endSync'):
            edges.append(dict(to=owner, condition=path, settings=arc.props(e),
                              fromInk=[n.get('spid') for n in e.iter() if tag(n) == 'inkTgt'],
                              fromTimes=[n.get('val') for n in e.iter() if tag(n) == 'tn'],
                              fromShapes=[keys.get(n.get('spid')) for n in e.iter() if tag(n) == 'spTgt'],
                              raw=arc.tree(e)))
        elif typ in ('spTgt', 'sndTgt', 'sldTgt', 'inkTgt'):
            targets.append(dict(time=owner, path=path, kind=typ, shape=keys.get(e.get('spid')),
                                condition='/cond/' in path or '/endSync/' in path, raw=arc.tree(e)))
        elif typ in ('bldP', 'bldGraphic', 'bldDgm', 'bldOleChart'):
            builds.append(dict(kind=typ, shape=keys.get(e.get('spid')), properties=arc.props(e)))
        if typ in ('par', 'seq', 'excl', 'set', 'cmd', 'audio', 'video') or typ.startswith('anim'):
            behavior = [typ, arc.props(e)]
            if get(e, 'cTn') is not None:
                owner = get(e, 'cTn').get('id')
        for i, child in enumerate(e, 1):
            visit(child, path + '/' + tag(child) + '/' + str(i), parent, owner, behavior)
    visit(root, 'timing')
    ids = Counter(n['id'] for n in nodes)
    return dict(nodes=nodes, conditions=edges, targets=targets, media=media, builds=builds,
                badTimeRefs=[v for edge in edges for v in edge['fromTimes'] if ids[v] != 1],
                unresolvedShapes=[t for t in targets if t['kind'] == 'spTgt' and t['shape'] is None],
                raw=arc.tree(root))


def transition(arc, e, branch):
    actions = [c for c in e if tag(c) not in ('sndAc', 'extLst')]
    duration = next((v for k, v in e.items() if local(k) == 'dur'), None)
    return dict(branch=branch, click=flag(e, 'advClick', '1'), advance=e.get('advTm'),
                duration=duration, speed=e.get('spd', 'fast'), effects=[tag(c) for c in actions],
                attributes=[arc.props(c) for c in actions], sound=arc.tree(get(e, 'sndAc')), raw=arc.tree(e))


def page(arc, owner, correspondence):
    arc.owner = owner
    root = arc.xml(owner)
    custom = []
    parents = {child: e for e in root.iter() for child in e}

    def anchor(e):
        row = {'parent': tag(parents[e])}
        while e in parents:
            parent = parents[e]
            if tag(e) in ('r', 'fld'):
                row['text'] = attr(e, 'type') if get(e, 't') is None else get(e, 't').text
            if tag(e) in ('tc', 'tr', 'p', 'r', 'fld'):
                row[tag(e)] = many(parent, tag(e)).index(e) + 1
            if tag(e) in SHAPES:
                break
            e = parent
        return row
    actions, media, timeline, effects = [], [], [], []
    def visit(e, obj=None, source_id=None, branch='direct'):
        k = tag(e)
        if k in ('Choice', 'Fallback'):
            branch = k + (' ' + e.get('Requires') if e.get('Requires') else '')
        if k in SHAPES:
            nv = e.find('./*/{*}cNvPr')
            obj = attr(nv, 'id')
            source_id = correspondence.get(obj)
        if k in ('hlinkClick', 'hlinkHover', 'hlinkMouseOver'):
            actions.append(dict(shape=source_id, id=obj, event=k, branch=branch,
                                anchor=anchor(e), props=arc.props(e), sound=arc.tree(get(e, 'snd'))))
        elif k in ('audioFile', 'videoFile', 'wavAudioFile', 'audioCd', 'media', 'track', 'snd', 'sndTgt'):
            media.append(dict(shape=source_id, id=obj, branch=branch, kind=k, raw=arc.tree(e)))
        elif k == 'transition':
            effects.append(transition(arc, e, branch))
        elif k == 'timing':
            timeline.append(timing(arc, e, correspondence))
        elif 'zoom' in k.lower() and k != 'zoom':
            custom.append(arc.tree(e))
        for child in e:
            visit(child, obj, source_id, branch)
    visit(root)
    primary = next((e for e in effects if e['branch'] == 'direct' or e['branch'].startswith('Choice')), None)
    uses = Counter(v for e in root.iter() for k, v in e.items() if '/relationships}' in k)
    relation_table = {key: dict(path=path, resolved=arc.target(owner, key), explicitReferences=uses[key])
                      for key, (kind, path) in arc.links(owner).items()
                      if kind in ('media', 'video', 'audio', 'track', 'slide', 'hyperlink')}
    return dict(part=owner, show=flag(root, 'show', '1'), actions=actions, media=media, timing=timeline,
                relations=relation_table,
                transitions=effects, primary=primary, zoom=custom)


def snapshot(raw, record, side, manifest):
    arc = Archive(raw)
    main = arc.one('', 'officeDocument')
    doc = arc.xml(main)
    seq = [(s.get('id'), arc.by_id(main, relation_id(s), 'slide')) for s in many(get(doc, 'sldIdLst'), 'sldId')]
    arc.pages = {part: i for i, (_, part) in enumerate(seq, 1)}
    if len(arc.pages) != len(seq):
        raise ValueError('Ambiguous slide locations')
    pages, ids, ordinary, hidden = [], [], [], []
    mapped = {p['position'][0 if side == 'source' else 1]: p for p in record['tree']['children']}
    if len(seq) != len(mapped):
        raise ValueError('Unmatched slides')
    for i, (key, owner) in enumerate(seq, 1):
        row = mapped[i]
        ids.append(key)
        item = page(arc, owner, collect_keys(row, side))
        if (row[side]['key'], row[side]['part'], row[side]['show']) != (key, owner, item['show']):
            raise ValueError('Page mapping changed')
        pages.append(item)
        (ordinary if item['show'] else hidden).append(i)
    shows = []
    for show in many(get(doc, 'custShowLst'), 'custShow'):
        indices = [arc.pages[arc.by_id(main, relation_id(s), 'slide')] for s in many(get(show, 'sldLst'), 'sld')]
        shows.append(dict(id=show.get('id'), name=show.get('name'), pages=indices,
                          hidden=[i for i in indices if i in hidden]))
    if [dict(name=s['name'], id=s['id'], slides=[ids[i-1] for i in s['pages']]) for s in shows] != manifest['schemes']:
        raise ValueError('Mismatch with independent scheme census')
    props = arc.one(main, 'presProps')
    arc.owner = props
    settings = get(arc.xml(props), 'showPr') if props else None
    switches = {name: flag(settings, name, default) for name, default in
                [('loop', '0'), ('showNarration', '1'), ('showAnimation', '1'), ('useTimings', '1')]}
    if settings is not None:
        for child in settings:
            if tag(child) in ('sldRg', 'custShow', 'browse', 'kiosk'):
                switches[tag(child)] = arc.props(child)
    subtitles = {path: digest(arc.opc.read(path)) for path, _ in arc.opc.files.values()
                 if path.lower().endswith('.vtt')}
    normalized = arc.tree(settings)
    arc.zip.close()
    return dict(ids=ids, webvtt=subtitles, ordinary=ordinary, hidden=hidden, shows=shows, switches=switches,
                settings=normalized, pages=pages)


def tally(c, doc):
    c.update(files=1, pages=len(doc['pages']), hidden=len(doc['hidden']), ordinary=len(doc['ordinary']),
             custom=len(doc['shows']), slots=sum(len(s['pages']) for s in doc['shows']),
             hiddenSlots=sum(len(s['hidden']) for s in doc['shows']), explicitSettings=int(doc['settings'] is not None))
    c['webvttFiles'] += len(doc['webvtt'])
    for p in doc['pages']:
        c['trackRelations'] += sum(r['resolved'].get('role') == 'track' for r in p['relations'].values())
        c['timedPages'] += bool(p['timing'])
        c['primaryEffects'] += bool((p['primary'] or {}).get('effects'))
        c['transitionPages'] += bool(p['transitions'])
        c['transitionVariants'] += len(p['transitions'])
        if p['primary']:
            c['disallowClick'] += not p['primary']['click']
            c['automatic'] += p['primary']['advance'] is not None
            c['transitionSounds'] += p['primary']['sound'] is not None
        for t in p['timing']:
            for name in ('nodes', 'conditions', 'targets', 'builds', 'badTimeRefs', 'unresolvedShapes', 'media'):
                c['timing.' + name] += len(t[name])
            for e in t['conditions']:
                c['event.' + str(e['settings'].get('evt', 'delay'))] += 1
                c['conditionShapes'] += len(e['fromShapes'])
                c['conditionTimes'] += len(e['fromTimes'])
                c['conditionInk'] += len(e['fromInk'])
            c['spTgt'] += sum(tgt['kind'] == 'spTgt' for tgt in t['targets'])
        c.update('media.' + v['kind'] for v in p['media'])
        for rel in p['relations'].values():
            if rel['resolved'].get('role') == 'track':
                c['trackUses'] += rel['explicitReferences']
        for action in p['actions']:
            target = action['props'].get('id') or {}
            c['action.' + action['event']] += 1
            c['target.' + target.get('role', 'other')] += 1
            c['action.unmatchedHost'] += action['shape'] is None
            c['anchor.' + action['anchor']['parent']] += 1


def difference(left, right):
    differences = dict(document=[], pages={})
    for field in ('ids', 'ordinary', 'hidden', 'shows', 'switches', 'settings', 'webvtt'):
        if left[field] != right[field]:
            differences['document'].append(field)
    for i, (a, b) in enumerate(zip(left['pages'], right['pages'], strict=True), 1):
        changed = [field for field in ('show', 'actions', 'timing', 'media', 'zoom', 'transitions')
                   if a[field] != b[field]]
        for field in ('click', 'advance', 'duration', 'speed', 'effects', 'attributes', 'sound'):
            if (a['primary'] or {}).get(field) != (b['primary'] or {}).get(field):
                changed.append('primary.' + field)
        def schedule(p):
            t = p['primary'] or {}
            return (t.get('click', True), t.get('advance'), t.get('duration'), t.get('speed', 'fast'),
                    t.get('effects', []))
        if schedule(a) != schedule(b):
            changed.append('schedule')

        def destinations(p, internal):
            return [[act['shape'], act['event'], act['anchor'], act['props']] for act in p['actions']
                    if act['anchor']['parent'] != 'endParaRPr'
                    and ((act['props'].get('id') or {}).get('role') == 'slide') == internal]
        for scope, internal in [('slideLinks', True), ('otherLinks', False)]:
            if destinations(a, internal) != destinations(b, internal):
                changed.append(scope)
        if changed:
            differences['pages'][str(i)] = changed
    return differences


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    for name in ('controls', 'correspondence', 'source', 'result', 'output'):
        cli.add_argument(name, type=Path)
    args = cli.parse_args()
    manifest, links = args.controls.read_bytes(), args.correspondence.read_bytes()
    controls, mapping = json.loads(manifest), json.loads(gzip.decompress(links))
    if (len(controls) != 94 or controls.keys() != mapping['pairs'].keys()
            or digest(manifest) != mapping['manifestSha256']
            or digest(Path(helpers['__file__']).read_bytes()) != mapping['auditorSha256']
            or digest(Path(helpers['parts']['__file__']).read_bytes()) != mapping['packageReaderSha256']):
        raise ValueError('The frozen corpus or mapping has changed')
    counts = {side: Counter() for side in ('source', 'result')}
    reports = {}
    for key in sorted(controls):
        identity = mapping['pairs'][key]
        row = {}
        for side in counts:
            home = getattr(args, side).resolve()
            path = (home / identity[side]['path']).resolve()
            relative = path.relative_to(home)
            raw = path.read_bytes()
            locked = digest(raw)
            if not locked == controls[key][side]['sha256'] == identity[side]['sha256']:
                raise ValueError(f'{key} {side} hash mismatch')
            row[side] = snapshot(raw, identity, side, controls[key][side])
            row[side].update(path=str(relative), sha256=locked)
            tally(counts[side], row[side])
        row['difference'] = difference(row['source'], row['result'])
        for side in counts:
            t = row[side]['pages']
            expected = [s['timing'] for s in controls[key][side]['slides']]
            actual = [[sum(len(x['nodes']) for x in p['timing']),
                       sum(v['kind'] == 'spTgt' for x in p['timing'] for v in x['targets'])]
                      for p in t]
            if expected != actual:
                raise ValueError(f'{key} {side} timing differs from independent scan')
        reports[key] = row
    data = dict(script=digest(Path(__file__).read_bytes()), controls=digest(manifest), mapping=digest(links),
                counts=counts, files=reports)
    payload = gzip.compress(dump(data), mtime=0)
    if json.loads(gzip.decompress(payload)) != data:
        raise ValueError('Roundtrip mismatch')
    with args.output.open('xb') as f:
        f.write(payload)
    print(digest(payload), len(payload))
    print(json.dumps(counts, indent=2, sort_keys=True))


if __name__ == '__main__':
    main()

