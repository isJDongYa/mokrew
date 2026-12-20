"""Reconstruct recorded group transformations from original ZIP members, in EMUs."""
from base64 import b64decode
from collections import Counter
from copy import deepcopy
import gzip
from io import BytesIO
import json
import math
from pathlib import Path
import runpy
import sys
from zipfile import ZipFile

from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from typed_hosts import digest as sha, write
from typed_probes import parse

saved = runpy.run_path(str(Path(__file__).with_name('saved-pair-parts.py')))
GROUP = '258/8'
CHILDREN = ('258/8/5', '258/8/6')
SLIDE = 'http://schemas.openxmlformats.org/presentationml/2006/main'
DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'


def local(node):
    return xml.QName(node).localname


def differences(before, after):
    return sorted(k for k in before.keys() | after.keys() if before.get(k) != after.get(k))


def canonical(value):
    return sha(json.dumps(value, sort_keys=True, ensure_ascii=False, separators=(',', ':')).encode())


def normalized(node, key, value):
    if key in (MC + 'Ignorable', MC + 'MustUnderstand') or (node.tag == MC + 'Choice' and key == 'Requires'):
        return [node.nsmap[prefix] for prefix in value.split()]
    return value


def payload(node):
    attributes = [(k, normalized(node, k, v)) for k, v in sorted(node.attrib.items())]
    text = node.text
    if len(node) and text and text.isspace() and node.get('{http://www.w3.org/XML/1998/namespace}space') != 'preserve':
        text = None
    children = [[payload(c), c.tail if c.tail and not c.tail.isspace() else None] for c in node]
    return node.tag, attributes, text, children


def fingerprint(node):
    return canonical(payload(node))


def subtract(p, q):
    return [p[0]-q[0], p[1]-q[1]]


def add(p, q):
    return [p[0]+q[0], p[1]+q[1]]


def rotate(p, center, angle):
    r = math.radians(angle)
    c, s = math.cos(r), math.sin(r)
    x, y = subtract(p, center)
    return add(center, [c*x-s*y, s*x+c*y])


def read_xfrm(element):
    props = element.find('p:grpSpPr' if local(element)=='grpSp' else 'p:spPr', dict(p=SLIDE))
    t = props.find('{'+DRAWING+'}xfrm')
    def values(name, x='x', y='y'):
        node = t.find('{'+DRAWING+'}'+name)
        return [int(node.get(x)), int(node.get(y))]
    off, size = values('off'), values('ext','cx','cy')
    result = dict(off=off, size=size, rotation=int(t.get('rot','0'))/60000,
                  flip=[t.get(k) in ('1','true') for k in ['flipH','flipV']],
                  center=add(off,[v/2 for v in size]))
    if local(element)=='grpSp':
        result.update(childOff=values('chOff'),childSize=values('chExt','cx','cy'))
        assert all(v > 0 for v in result['childSize']), 'Degenerate group transform'
    return result


def apply(t, point, *, from_child):
    if from_child:
        point = add(t['off'], [(point[i]-t['childOff'][i])*t['size'][i]/t['childSize'][i] for i in (0,1)])
    reflected = [2*t['center'][i]-point[i] if t['flip'][i] else point[i] for i in (0,1)]
    return rotate(reflected, t['center'], t['rotation'])


def frame(t, parents):
    def world(p):
        p = apply(t, p, from_child=False)
        for parent in reversed(parents):
            p = apply(parent, p, from_child=True)
        return p
    x, y = t['off']
    w, h = t['size']
    corners = [world(p) for p in [[x,y],[x+w,y],[x+w,y+h],[x,y+h]]]
    return dict(center=world(t['center']),corners=corners,
                width=math.dist(*corners[:2]),height=math.dist(*corners[1:3]))


def separation(a, b):
    # Separating-axis test on the actual transformed rectangular bounds.
    gaps = []
    for vertices in (a,b):
        for p,q in zip(vertices,vertices[1:]+vertices[:1]):
            length = math.dist(p,q)
            if not length:
                continue
            dx,dy = subtract(p,q)
            def project(points):
                return [(x*dy-y*dx)/length for x,y in points]
            u,v = project(a),project(b)
            gaps.append(max(min(u)-max(v),min(v)-max(u)))
    return max(gaps)


def walk(parent, scope, index, order, parents=()):
    order[scope] = []
    for obj in parent:
        if obj.tag in ('{'+SLIDE+'}nvGrpSpPr','{'+SLIDE+'}grpSpPr'):
            continue
        assert obj.tag in ('{'+SLIDE+'}sp','{'+SLIDE+'}grpSp'), obj.tag
        nv = obj.find('./*/{*}cNvPr')
        key = scope+'/'+nv.get('id')
        assert key not in index, key
        transform = read_xfrm(obj)
        own = deepcopy(obj)
        if local(obj)=='grpSp':
            for child in list(own):
                if local(child) not in ('nvGrpSpPr','grpSpPr'):
                    own.remove(child)
        own_hash = fingerprint(own)
        for xfrm in own.findall('./*/{'+DRAWING+'}xfrm'):
            xfrm.getparent().remove(xfrm)
        without_frame = fingerprint(own)
        for item in own.findall('.//{*}extLst'):
            item.getparent().remove(item)
        geom = own.find('./*/{*}prstGeom')
        body = own.find('{*}txBody')
        body_details = {}
        if body is not None:
            body_details = dict(xml=fingerprint(body),panose=sum(n.get('panose') is not None for n in body.iter()),
                                paragraphEnds=len(body.findall('.//{*}endParaRPr')))
            stripped = deepcopy(body)
            for end in stripped.findall('.//{*}endParaRPr'):
                end.getparent().remove(end)
            for font in stripped.iter():
                font.attrib.pop('panose',None)
            body_details['withoutPanoseAndParagraphEnds'] = fingerprint(stripped)
        rec = dict(body=body_details,name=nv.get('name'),kind=local(obj),geometry=geom.get('prst') if geom is not None else None,
                   local=transform,world=frame(transform,parents),own=own_hash,withoutFrame=without_frame,
                   withoutFrameOrExt=fingerprint(own),text=[s.text for s in own.findall('.//{'+DRAWING+'}t')])
        order[scope].append(nv.get('id'))
        index[key] = rec
        if local(obj)=='grpSp':
            walk(obj,key,index,order,parents+(transform,))


def measure(a,b,angle,translation):
    # angle and translation are relative to a's on-slide group, not its child union.
    center = a['objects'][GROUP]['world']['center']
    old = a['objects'][GROUP]['local']
    new = b['objects'][GROUP]['local']
    observations = {}
    for key in (GROUP,*CHILDREN):
        x,y = [state['objects'][key]['world'] for state in (a,b)]
        def expected(point):
            return add(rotate(point,center,angle),translation)
        residuals = [subtract(final,expected(initial)) for initial,final in zip(x['corners'],y['corners'])]
        observations[key] = dict(beforeCenter=x['center'],afterCenter=y['center'],
                                 expectedCenter=expected(x['center']),motion=subtract(y['center'],x['center']),
                                 cornerResiduals=residuals,maximumErrorEmu=max(math.hypot(*p) for p in residuals))
    return dict(center=center,angle=angle,translation=translation,rotationChange=new['rotation']-old['rotation'],
                frameFieldsChanged=differences(old,new),frames=observations,
                allFramesMatch=max(t['maximumErrorEmu'] for t in observations.values())<.0001,
                childFramesMatch=max(observations[k]['maximumErrorEmu'] for k in CHILDREN)<.0001)


def expected_remainder(tree, action):
    # Compare expanded names after normalizing *only* the intended field.
    # The XML tree here is a temporary parse. No package is ever serialized.
    root = deepcopy(tree)
    [group] = [obj for obj in root.findall('{*}cSld/{*}spTree/{*}grpSp') if obj.find('./*/{*}cNvPr').get('id')=='8']
    xfrm = group.find('{*}grpSpPr/{*}xfrm')
    if action in ('A','ABC'):
        xfrm.attrib.pop('rot',None)
    if action in ('C','ABC'):
        xfrm.find('{*}off').attrib.pop('x',None)
    if action in ('B','ABC'):
        positions = [i for i,e in enumerate(group) if local(e)=='sp']
        assert len(positions) == 2
        if group[positions[0]].find('./*/{*}cNvPr').get('id')=='6':
            left,right = positions
            tmp = deepcopy(group[left])
            group[left] = deepcopy(group[right])
            group[right] = tmp
    return fingerprint(root)


def visual_motion(a,b):
    # Solve for the rigid transformation of the two child shapes from actual
    # vertex coordinates. Distinguish an offset origin from an altered pivot.
    def centers(s):
        return [s['objects'][k]['world']['center'] for k in CHILDREN]
    p,q = centers(a)
    u,v = centers(b)
    vector0 = subtract(q,p)
    vector1 = subtract(v,u)
    angle = math.atan2(vector1[1],vector1[0])-math.atan2(vector0[1],vector0[0])
    theta = math.degrees(angle)
    offset = subtract(u,rotate(p,[0,0],theta))
    offset_error = []
    for key in CHILDREN:
        src,dst = [s['objects'][key]['world']['corners'] for s in (a,b)]
        for original,actual in zip(src,dst,strict=True):
            offset_error.append(math.dist(add(offset,rotate(original,[0,0],theta)),actual))
    c,s = 1-math.cos(angle),math.sin(angle)
    det = c*c+s*s
    pivot = None
    if det>1e-12:
        pivot = [(c*offset[0]-s*offset[1])/det,(s*offset[0]+c*offset[1])/det]
    return dict(rotation=theta,pivot=pivot,translation=offset if pivot is None else None,
                maxDistanceFromRigidFitEmu=max(offset_error),centerSpacing=[math.dist(p,q),math.dist(u,v)])


def address(node):
    parts = []
    for item in [node, *node.iterancestors()]:
        if local(item) in ('sp', 'grpSp', 'pic', 'graphicFrame', 'cxnSp'):
            nv = item.find('./*/{*}cNvPr')
            parts.append('#' + nv.get('id'))
        else:
            ordinal = 1 + sum(1 for _ in item.itersiblings(tag=item.tag, preceding=True))
            parts.append(f'{item.tag}[{ordinal}]')
    return '/'.join(reversed(parts))


def checked_edges(package, reference):
    sites = {k: [] for k in package.links}
    attributes = {}
    for part in package.names.values():
        if part.endswith('.rels'):
            owner = '' if part == '_rels/.rels' else part.replace('/_rels/', '/')[:-5]
            for link in parse(package.read(part)):
                attributes[owner, link.get('Id')] = link.attrib
        elif part.endswith('.xml'):
            root = parse(package.read(part))
            for node in root.iter():
                for key, value in sorted(node.attrib.items()):
                    if '/relationships}' in key:
                        sites[part, value].append([address(node), key])
    reachable = {''}
    while True:
        discovered = {part for (owner, _), (_, part, _) in package.links.items() if owner in reachable}
        if discovered <= reachable:
            break
        reachable.update(discovered)
    expected = reference['opc']['edges']
    assert len(attributes) == len(expected) == len(package.links)
    results = []
    for edge in expected:
        key = edge['source'], edge['id']
        assert edge['source'] in reachable and edge['reachableOwner']
        assert package.links[key] == (edge['role'], edge['part'], False)
        attrs = attributes[key]
        assert attrs['Type'] == edge['type'] and attrs['Target'] == edge['raw']
        assert canonical(sorted((k, v) for k, v in attrs.items() if k != 'Id')) == edge['nonIdAttributes']
        assert sites[key] == edge['sites'] and not edge['indirect']
        results.append(dict(source=key[0], id=key[1], type=attrs['Type'], part=edge['part'], sites=sites[key]))
    return results


def edge_checks(a, b):
    def addresses(state):
        result = {(edge['source'], edge['type'], edge['part']): edge for edge in state['edges']}
        assert len(result) == len(state['edges'])
        return result
    left, right = addresses(a), addresses(b)
    common = left.keys() & right.keys()
    owners = a['themeLinks'].keys() | b['themeLinks'].keys()
    return dict(paired=len(common), removed=sorted(map(list, left.keys() - common)),
                added=sorted(map(list, right.keys() - common)),
                idChanges=sum(left[k]['id'] != right[k]['id'] for k in common),
                siteChanges=sorted(list(k) for k in common if left[k]['sites'] != right[k]['sites']),
                themeDeltas={k: differences(a['themeLinks'].get(k, {}), b['themeLinks'].get(k, {}))
                             for k in sorted(owners)})


def check_payloads(package, reference):
    # Resolve the actual elements from the same part. Prefix declarations
    # can be local to descendants, so use the parser's own absolute paths.
    locations = {}
    counts = Counter()
    extensions = []
    for category, records in reference['extensions']['records'].items():
        for item in records:
            name = item['part']
            if name not in locations:
                root = parse(package.read(name))
                tree = root.getroottree()
                locations[name] = {tree.getpath(node): node for node in root.iter()}
            node = locations[name][item['xpath']]
            if category == 'attribute':
                key = item['key']
                assert node.tag == item['element']
                assert canonical(normalized(node, key, node.attrib[key])) == item['payload']
            else:
                assert fingerprint(node) == item['payload'], (category, name, item['xpath'])
                if category == 'extension':
                    parent = node.getparent()
                    assert node.tag == item['qname'] and parent.get('uri') == item['uri']
                    assert fingerprint(parent) == item['wrapper']
                    host = '/' + address(parent.getparent())
                    assert host == item['host']
                    extensions.append([name, host, [parent.get('uri'), node.tag]])
                if category == 'object':
                    nv = node.find('./*/{*}cNvPr')
                    assert nv.get('id') == item['id'] and local(node) == item['kind']
                    assert sha(nv.get('name').encode()) == item['nameHash']
                    assert [dict(n.attrib) for child in node if local(child).startswith('nv')
                            for n in child.findall('.//{*}ph')] == item['placeholder']
            counts[category] += 1
    return counts, extensions


def check_visible(tree, expected, parent_visible):
    objects = [obj for obj in tree if local(obj) in ('grpSp', 'sp')]
    items = [obj for obj in expected['children'] if obj['kind'] == 'object']
    assert len(objects) == len(items)
    for obj, item in zip(objects, items):
        nv = obj.find('./*/{*}cNvPr')
        assert (nv.get('id'), local(obj), nv.get('name')) == (item['key'], item['type'], item['name'])
        hidden = nv.get('hidden') in ('1', 'true')
        visible = parent_visible and not hidden
        assert (hidden, visible) == (item['hidden'], item['visible'])
        if local(obj) == 'grpSp':
            check_visible(obj, item, visible)


def inspect(data, reference):
    package = saved['Package'](data)
    assert package.digest == reference['sha']
    census = saved['inspect_parts'](package)
    assert census == reference['census'], differences(census, reference['census'])
    assert not package.missing and not census['missingTypes'] and not census['danglingIds']
    edges = checked_edges(package, reference)
    with ZipFile(BytesIO(data)) as archive:
        assert archive.testzip() is None and len(set(archive.namelist())) == len(archive.namelist())
        members = {n: sha(archive.read(n)) for n in archive.namelist()}
    files = {k: v for k, v in members.items() if not k.endswith('/')}
    assert files == reference['files']

    def target(source, kind):
        [name] = [part for (owner, _), (role, part, external) in package.links.items()
                  if not external and source == owner and kind == role]
        return name

    def root(part):
        return parse(package.read(part))

    main = root(package.main)
    size = [int(main.find('{*}sldSz').get(k)) for k in ('cx', 'cy')]
    index, order, pages = {}, {}, []
    for entry in main.findall('{*}sldIdLst/{*}sldId'):
        sid, rid = entry.get('id'), saved['rid'](entry)
        role, part, outside = package.links[package.main, rid]
        assert role == 'slide' and not outside
        layout = target(part, 'slideLayout')
        master = target(layout, 'slideMaster')
        theme = target(master, 'theme')
        notes = target(part, 'notesSlide')
        assert target(notes, 'slide') == part
        slide = root(part)
        tree = slide.find('{*}cSld/{*}spTree')
        transform = tree.find('{*}grpSpPr/{*}xfrm')
        assert transform is None or not (len(transform) or transform.attrib)
        doc = reference['doc']['children'][len(pages)]
        assert (doc['key'], doc['part']) == (sid, part)
        assert doc['show'] == (slide.get('show') not in ('0', 'false'))
        assert doc['showMasterSp'] == (slide.get('showMasterSp') not in ('0', 'false'))
        check_visible(tree, doc, doc['show'])
        walk(tree, sid, index, order)
        pages.append(dict(id=sid, rid=rid, part=part, xml=fingerprint(slide),
                          lfHash=sha(package.read(part).replace(b'\r\n', b'\n')),
                          layout=layout, master=master, theme=theme, notes=notes, back=part,
                          show=slide.get('show', '1') not in ('0', 'false'), name=slide.find('{*}cSld').get('name')))
    assert [p['id'] for p in pages] == ['256', '257', '258']
    assert len(index) == 21 and all(index[key]['geometry'] == 'rect' for key in CHILDREN)
    neighbors = {}
    for key in CHILDREN:
        neighbors[key] = {k: dict(gapEmu=separation(index[key]['world']['corners'], index['258/' + k]['world']['corners']),
                                  above=order['258'].index('8') > order['258'].index(k))
                          for k in order['258'] if k != '8'}
    gap = separation(*(index[key]['world']['corners'] for key in CHILDREN))
    page = root(pages[2]['part'])
    remainder = {op: expected_remainder(page, op) for op in ('A', 'B', 'C', 'ABC')}
    themes = {}
    for (owner, _), (kind, name, _) in package.links.items():
        if kind == 'theme':
            assert owner not in themes
            theme = root(name)
            themes[owner] = dict(target=name, name=theme.get('name'), xml=fingerprint(theme),
                                 components={local(n): fingerprint(n) for n in theme.find('{*}themeElements')})
    props = root(target(package.main, 'presProps'))
    properties = {n.tag: n.get('val') for n in props.findall('{*}extLst/{*}ext/*')}
    state = dict(size=size, objects=index, order=order, gap=gap, neighbors=neighbors, remainder=remainder,
                 pages=pages, themeLinks=themes, properties=properties, sha=sha(data), files=files)
    for key, value in state.items():
        assert value == reference[key], (state['sha'], key)
    counts, extensions = check_payloads(package, reference)
    state.update(members=members, payloads=counts, extensions=extensions, edges=edges)
    return state


def check_step(source, before, after, step, angle, delta):
    stage = step['step']
    keys = {tuple(x[2]) for x in after['extensions']}
    lost = sorted(x for x in before['extensions'] if tuple(x[2]) not in keys)
    assert lost == step['lost']
    edges = edge_checks(before, after)
    assert edges == step['edgeChecks']
    assert (before['sha'], after['sha']) == (step['before'], step['after'])
    for key, view in [('before', before), ('after', after)]:
        assert step['physical'][key] == view['members']
    changed = differences(before['files'], after['files'])
    assert changed == step['physical']['changed']
    expected_extra = [key for key in changed if stage == 'control' or key != before['pages'][2]['part']]
    assert expected_extra == step['unexpectedParts']
    assert before['size'] == after['size']
    objects = {key: differences(before['objects'][key], after['objects'][key])
               for key in differences(before['objects'], after['objects'])}
    assert objects == step['objectDeltas']
    assert [k for k, diff in objects.items() if 'withoutFrame' in diff] == step['styleOrBodyOrExtensions']
    assert {k: differences(before['objects'][k]['body'], after['objects'][k]['body'])
            for k, diff in objects.items() if 'body' in diff} == step['bodyDifferences']
    assert not any('world' in diff for k, diff in objects.items() if k not in (GROUP, *CHILDREN))
    orders = {k: [before['order'][k], after['order'][k]] for k in differences(before['order'], after['order'])}
    assert orders == step['orderDeltas'] == ({GROUP: [['5', '6'], ['6', '5']]} if stage == 'B' else {})
    frames = measure(before, after, angle, delta)
    assert frames == step['frameChecks'] and frames['allFramesMatch'] and frames['childFramesMatch']
    actual = visual_motion(before, after)
    assert actual == step['observedMotion']
    if stage != 'control':
        assert (before['remainder'][stage] == after['remainder'][stage]) == step['sameRemainder']
        assert (source['remainder']['ABC'] == after['remainder']['ABC']) == step['sourceRemainderEqual']
        assert measure(source, after, 27, delta) == step['fromSource']
        assert after['order'][GROUP] == step['expectedChildren']
        assert [k for k in differences(source['objects'], after['objects'])
                if k not in (GROUP, *CHILDREN)] == step['sourceNonTargetDeltas']
    return dict(stage=stage, prior=before['sha'], output=after['sha'], frames=frames, motion=actual,
                changes=objects, ordering=orders, changedParts=changed, additionalParts=expected_extra,
                lost=lost, edges=edges)


def check_trace(trace, reference, files):
    assert sha(files.read_bytes()) == trace['outputsZipSha256']
    frames = {row['label']: row for row in trace['frames']}
    assert len(frames) == len(trace['frames']) == 122 and len(reference['steps']) == 57
    for recorded in reference['steps']:
        frame = frames[recorded['label']]
        assert recorded['digest'] == frame['sha256']
        for key in ('slot', 'start', 'end'):
            assert recorded[key] == frame[key]
        actions = [op if op[0] != 'type' or op[1] in ('0.42', '27', '0.42cm')
                   else ['type', 'omitted'] for op in frame['actions']]
        assert actions == recorded['actions']


def main(files, baseline, peers_file, pairs, captures, source, out):
    def report(filename):
        return json.loads(gzip.decompress(filename.read_bytes()))

    reference = report(baseline)
    agent = report(peers_file)['pptxBySHA256']
    controls = report(pairs)['pptxBySHA256']
    trace = report(captures)
    check_trace(trace, reference, files)
    states = {}

    def get(data, digest):
        assert sha(data) == digest
        if digest not in states:
            states[digest] = inspect(data, reference['states'][digest])
        return states[digest]

    original = get(source.read_bytes(), reference['original'])
    digest = reference['control']['after']
    control = get(b64decode(controls[digest], validate=True), digest)
    unchanged = check_step(original, original, control, reference['control'], 0, [0, 0])
    routes, peers = [], 0
    with ZipFile(files) as archive:
        outputs = {n: sha(archive.read(n)) for n in archive.namelist() if n.endswith('.pptx')}
        assert len(outputs) == 18 and outputs == trace['outputHashes']
        assert len(trace['equalToAgent']) == 6
        assert sha(archive.read('plan.txt')) == reference['planHash']
        assert archive.read('S0.pptx') == source.read_bytes()
        for name, steps in sorted(reference['routes'].items()):
            assert [r['step'] for r in steps] == list('ABC')
            movement = 152400 if 'agent' in steps[0] else 151200
            before, path = original, []
            for i, step in enumerate(steps, 1):
                data = archive.read(f'{name}/s{i}.pptx')
                after = get(data, step['after'])
                if 'agent' in step:
                    peers += 1
                    peer = step['agent']['sha']
                    assert trace['equalToAgent'][f'{name}/s{i}.pptx'] == peer
                    assert peer == step['after'] and b64decode(agent[peer]['file'], validate=True) == data
                    assert step['agentGeometryEqual'] and not step['agentMemberDifferences']
                row = check_step(original, before, after, step, 27 if i == 1 else 0,
                                 [movement if i == 3 else 0, 0])
                different = differences(control['files'], after['files'])
                assert different == step['versusControl']['fileDeltas']
                row['againstControl'] = different
                path.append(row)
                before = after
            routes.append(path)
    assert len(routes) == 4 and peers == 6 and len(states) == 13
    assert states.keys() == reference['states'].keys()
    write(out / 'independent.json', dict(states=states, control=unchanged, routes=routes, peers=peers))
    print('Group replay: 4 routes, 12 stages, 6 matched peers, 13 unique packages')


if __name__ == '__main__':
    main(*map(Path, sys.argv[1:]))
