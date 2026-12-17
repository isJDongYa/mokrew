#!/usr/bin/env python3
"""Read-only P047 file audit. Python 3.10+ and lxml. No editor or network.
All geometry is in EMUs. Compare pre/post frames and the intended S0 path
separately. Never use the output frame or child centroid to define the target.
"""
import argparse
from collections import Counter, defaultdict
from copy import deepcopy
import gzip
import json
import math
from pathlib import Path
import runpy
from zipfile import ZipFile

library = runpy.run_path(str(Path(__file__).with_name('check-pptx-handoff-custom-show-files.py')))
common, ext, nodes, opc, parts, ET, sha, guard, dump, links = (
    library[k] for k in ('common','ext','nodes','opc','parts','ET','sha','guard','dump','links'))
ROUTES = ('wm-save','wm-copy','mw-save','mw-copy')
GROUP = '258/8'
CHILDREN = ('258/8/5', '258/8/6')
UNIT = 12700
SLIDE = 'http://schemas.openxmlformats.org/presentationml/2006/main'
DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main'


def local(node):
    return ET.QName(node).localname


def fingerprint(node):
    return sha(dump(ext['payload'](node)))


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
        guard(all(v>0 for v in result['childSize']),'Degenerate group transform')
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
        guard(obj.tag in ('{'+SLIDE+'}sp','{'+SLIDE+'}grpSp'), 'Unexpected P047 object '+obj.tag)
        nv = obj.find('./*/{*}cNvPr')
        key = scope+'/'+nv.get('id')
        guard(key not in index, 'Ambiguous shape '+key)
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


def inspect(path):
    raw = path.read_bytes()
    census = parts['inspect_parts'](path)
    guard(census['sha256']==sha(raw),'Input changed')
    view = ext['inspect'](path,census)
    view['sha256'] = census['sha256']
    graph = opc['inventory'](path,census,view)
    doc = nodes['snapshot'](raw)
    with ZipFile(path) as z:
        guard(z.testzip() is None and len(set(z.namelist()))==len(z.namelist()),'Malformed ZIP')
        [owner] = links(graph,'','officeDocument').values()
        main = ET.fromstring(z.read(owner),parser=opc['parser'])
        size = main.find('{*}sldSz')
        slide_map = links(graph,owner,'slide')
        index, order, pages = {}, {}, []
        for entry,row in zip(main.findall('{*}sldIdLst/{*}sldId'),doc['children'],strict=True):
            sid, rid = entry.get('id'),ext['attr_rid'](entry)
            part = slide_map[rid]
            guard(row['key']==sid and row['part']==part,'Conflicting slide binding')
            [layout] = links(graph,part,'slideLayout').values()
            [master] = links(graph,layout,'slideMaster').values()
            [theme] = links(graph,master,'theme').values()
            [notes] = links(graph,part,'notesSlide').values()
            [back] = links(graph,notes,'slide').values()
            guard(back==part and [layout,master,theme]==row['sourceParts'],'Conflicting page relationships')
            root = ET.fromstring(z.read(part),parser=opc['parser'])
            tree = root.find('{*}cSld/{*}spTree')
            root_transform = tree.find('{*}grpSpPr/{*}xfrm')
            guard(root_transform is None or not (len(root_transform) or root_transform.attrib),
                  'Unaccounted root transformation')
            walk(tree,sid,index,order)
            pages.append(dict(id=sid,rid=rid,part=part,xml=fingerprint(root),
                              lfHash=sha(z.read(part).replace(b'\r\n',b'\n')),
                              layout=layout,master=master,theme=theme,
                              notes=notes,back=back,show=row['show'],name=row['name']))
        guard([p['id'] for p in pages]==['256','257','258'] and len(slide_map)==3,'Unexpected page list')
        guard(len({p['part'] for p in pages})==3,'Duplicate target slide')
        guard(all(k in index for k in (GROUP,*CHILDREN)), 'Missing or reparented target group or child')
        guard(all(index[k]['geometry']=='rect' for k in CHILDREN),'Unexpected child geometry')
        neighbors = {}
        for key in CHILDREN:
            before = order['258'].index('8')
            neighbors[key] = {k:dict(
                gapEmu=separation(index[key]['world']['corners'],index['258/'+k]['world']['corners']),
                above=before>order['258'].index(k)) for k in order['258'] if k!='8'}
        gap = separation(*(index[k]['world']['corners'] for k in CHILDREN))
        third = ET.fromstring(z.read(pages[2]['part']),parser=opc['parser'])
        remainder = {op:expected_remainder(third,op) for op in ('A','B','C','ABC')}
        theme_links = {}
        for edge in graph['edges']:
            if edge['role']!='theme':
                continue
            theme = ET.fromstring(z.read(edge['part']),parser=opc['parser'])
            guard(edge['source'] not in theme_links, 'Multiple theme targets on same owner')
            theme_links[edge['source']] = dict(
                target=edge['part'],name=theme.get('name'),xml=fingerprint(theme),
                components={local(n):fingerprint(n) for n in theme.find('{*}themeElements')})
        build = []
        properties = {}
        for part in links(graph,owner,'presProps').values():
            settings = ET.fromstring(z.read(part),parser=opc['parser'])
            for entry in settings.findall('{*}extLst/{*}ext/*'):
                properties[entry.tag] = entry.get('val')
        if 'docProps/custom.xml' in z.namelist():
            custom = ET.fromstring(z.read('docProps/custom.xml'),parser=opc['parser'])
            build = [prop[0].text for prop in custom if prop.get('name')=='KSOProductBuildVer']
        members = {n:sha(z.read(n)) for n in z.namelist() if not n.endswith('/')}
    guard(sha(path.read_bytes())==sha(raw),'Input changed while indexing')
    return dict(sha=sha(raw),size=[int(size.get(k)) for k in ('cx','cy')],pages=pages,files=members,
                objects=index,order=order,gap=gap,neighbors=neighbors,extensions=view,opc=graph,doc=doc,census=census,
                remainder=remainder,build=build,properties=properties,themeLinks=theme_links)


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
                frameFieldsChanged=library['differences'](old,new),frames=observations,
                allFramesMatch=max(t['maximumErrorEmu'] for t in observations.values())<.0001,
                childFramesMatch=max(observations[k]['maximumErrorEmu'] for k in CHILDREN)<.0001)


def edge_checks(a,b):
    # Pair literal internal targets separately from theme settings. A shared
    # theme and two duplicated ones can have the same font/color/format data.
    def addresses(state):
        indexed = {}
        for edge in state['opc']['edges']:
            guard('part' in edge,'Unbound or nonlocal P047 edge')
            key = (edge['source'],edge['type'],edge['part'])
            guard(key not in indexed,'Repeated P047 edge address')
            indexed[key] = edge
        return indexed
    aa,bb = addresses(a),addresses(b)
    paired = aa.keys() & bb.keys()
    owners = a['themeLinks'].keys() | b['themeLinks'].keys()
    return dict(paired=len(paired),removed=sorted(aa.keys()-paired),added=sorted(bb.keys()-paired),
                idChanges=sum(aa[k]['id']!=bb[k]['id'] for k in paired),
                siteChanges=sorted(k for k in paired if aa[k]['sites']!=bb[k]['sites']),
                themeDeltas={key:library['differences'](a['themeLinks'].get(key,{}),b['themeLinks'].get(key,{}))
                             for key in owners})


def compare(a,b,p,q,step,writer,angle,delta):
    physical = common['paths'](p,q)
    page = a['pages'][2]['part']
    extra = [k for k in physical['changed'] if k!=page or step=='control']
    stats = defaultdict(Counter)
    hierarchy = nodes['compare'](a['doc'],b['doc'],'P047',stats)
    changes = library['object_changes'](hierarchy)
    ediff = ext['compare'](a['extensions'],b['extensions'])
    ei = ext['review_index']({'case':ediff})['case']
    oi, odiff = opc['compare'](a['opc'],b['opc'])
    for diff in (ediff,odiff):
        diff.pop('source')
        diff.pop('result')
    objects, orders = {}, {}
    for k in library['differences'](a['objects'],b['objects']):
        objects[k] = library['differences'](a['objects'].get(k,{}),b['objects'].get(k,{}))
    for k in library['differences'](a['order'],b['order']):
        orders[k] = [a['order'].get(k),b['order'].get(k)]
    unplanned_frames = [k for k,v in objects.items() if 'world' in v and k not in (GROUP,*CHILDREN)]
    content_fields = [k for k,v in objects.items() if any(key in v for key in ('geometry','kind','name','text'))]
    movement = measure(a,b,angle,delta)
    expected_order = {GROUP:[['5','6'],['6','5']]} if step=='B' else {}
    content_changes = [k for k,v in objects.items() if 'withoutFrame' in v]
    bodies = {k:library['differences'](a['objects'].get(k,{}).get('body',{}),
                                       b['objects'].get(k,{}).get('body',{}))
              for k,v in objects.items() if 'body' in v}
    guard(sha(p.read_bytes())==a['sha'] and sha(q.read_bytes())==b['sha'], 'File changed during comparison')
    return dict(step=step,writer=writer,before=a['sha'],after=b['sha'],physical=physical,
                unexpectedParts=extra,stats=stats,tree=hierarchy,objectDeltas=objects,orderDeltas=orders,
                frameChecks=movement,styleOrBodyOrExtensions=content_changes,bodyDifferences=bodies,
                observedMotion=visual_motion(a,b),
                sameRemainder=step!='control' and a['remainder'][step]==b['remainder'][step],
                otherFramesChanged=unplanned_frames,orderMatches=orders==expected_order,changes=changes,
                changedTextKindNameGeometry=content_fields,slideSizePreserved=a['size']==b['size'],
                lost=library['lost'](a['extensions'],ediff),extensionIndex=ei,extensions=ediff,
                opcIndex=oi,opc=odiff,edgeChecks=edge_checks(a,b))


def capture_steps(path):
    # Guest evidence is corroborating data only. A screenshot checksum cannot
    # stand in for a closed package, and no relationship target is ever opened.
    rows = []
    for line in path.read_bytes().splitlines():
        if not line.strip():
            continue
        item = json.loads(line)
        label = item['label']
        if not label.startswith(('wm-', 'mw-')):
            continue
        guard(Path(label).name==label and item['end']>=item['start'],'Malformed guest step')
        picture = path.parent/(label+'.png')
        rows.append(dict(label=label,slot=item['slot'],start=item['start'],end=item['end'],digest=item['sha256'],
                         screenshotMatches=picture.is_file() and sha(picture.read_bytes())==item['sha256'],
                         actions=[action if action[0]!='type' or action[1] in ('0.42','27','0.42cm')
                                  else ['type','omitted'] for action in item['actions']]))
    return rows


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
        guard(len(positions)==2, 'Additional group element')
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


def compare_to_control(old,now):
    # Editors may consistently regenerate styles and identifiers. Record any
    # divergence from the known no-edit output; do not bless it as intended.
    changed = library['differences'](old['files'],now['files'])
    props = {}
    for key in old['objects'].keys() | now['objects'].keys():
        aa,bb = old['objects'].get(key,{}),now['objects'].get(key,{})
        other = [name for name in library['differences'](aa,bb) if name not in ('world','local','own')]
        if other:
            props[key]=other
    return dict(fileDeltas=changed,otherObjectFields=props,
                sameSlideRemainder=old['remainder']['ABC']==now['remainder']['ABC'],
                extensionLoss=summary_loss(old,now))


def summary_loss(a,b):
    diff = ext['compare'](a['extensions'],b['extensions'])
    return ext['review_index']({'compare':diff})['compare']['extension']


def identity(path,base):
    return dict(path=str(path.relative_to(base)),sha=sha(path.read_bytes()))




def summarize(rows,states):
    """Separate geometric results from preservation. No checklist verdict."""
    summaries=[]
    for r in rows:
        a,b=states[r['before']],states[r['after']]
        co = r['stats']['object']
        target = (r['frameChecks']['allFramesMatch'] and r['fromSource']['allFramesMatch']
                  and r['orderMatches'] and r['expectedOrderIntact']
                  and r['slideSizePreserved'] and not r['otherFramesChanged']
                  and a['objects'][GROUP]['local']['flip']==b['objects'][GROUP]['local']['flip']
                  and b['objects'][GROUP]['local']['rotation']==27)
        retained = (co.get('paired')==30 and not co.get('sourceOnly') and not co.get('resultOnly')
                    and not r['changedTextKindNameGeometry'] and not co.get('different.text')
                    and not co.get('different.hidden') and not co.get('different.visible'))
        package = (r['sameRemainder'] and not r['unexpectedParts'] and
                   r['physical']['changed']==[a['pages'][2]['part']])
        structure = r['opcIndex']['result']
        reachable = all(not structure[k] for k in
                        ('unbound','unreachable','emptyAttributes','noType','staleOverrides'))
        summaries.append(dict(step=r['step'],writer=r['writer'],expectedFrameAndStack=target,
                              textNamesKindsVisibility=retained,onlyPlannedPageField=package,
                              packageLinksResolved=reachable,lostExtensions=len(r['lost']),
                              extensionCount=len(b['extensions']['records']['extension']),
                              agentOutputIdentical=(r['agent']['sha']==r['after']) if r.get('agent') else None))
    return summaries


def audit(args):
    raw = args.manifest.read_bytes()
    row = json.loads(raw)['P047']
    source = args.fixtures / row['name']
    control = args.external135 / '991216047.pptx'
    states = {}
    def read(path, pin=None):
        key = sha(path.read_bytes())
        guard(pin is None or key==pin,'Unexpected input '+path.name)
        if key not in states:
            states[key] = inspect(path)
        return states[key]
    original = read(source,row['source']['sha256'])
    old = read(control,row['result']['sha256'])
    guard(original['order'][GROUP]==['5','6'] and original['objects'][GROUP]['local']['rotation']==0
          and len(original['objects'])==21,'Unexpected original')
    plan = (args.root/'plan.txt').read_bytes()
    guard(original['sha'].encode() in plan and b'12pt for MW, +0.42cm for WM' in plan and
          '27°'.encode() in plan, 'Plan mismatch')
    results = dict(plan=plan.decode(),planHash=sha(plan),steps=capture_steps(args.steps) if args.steps else [],
                   partial=args.partial,schema='P047-group-1',script=sha(Path(__file__).read_bytes()),manifest=sha(raw),
                   units='EMU',original=original['sha'],control=compare(original,old,source,control,
                   'control','External reader',0,[0,0]),routes={},states=states)
    for route in args.routes:
        before, prior = original, source
        group = results['routes'][route] = []
        rotation = 27
        dx = 151200 if route.startswith('wm') else 12*UNIT
        for i,step in enumerate('ABC',1):
            writer = 'external' if route[(i-1)%2]=='w' else 'ui'
            path = args.root / writer / route / f's{i}.pptx'
            if args.partial and not path.is_file():
                break
            after = read(path)
            angle, delta = rotation if i==1 else 0, [dx if i==3 else 0,0]
            record = compare(before,after,prior,path,step,writer,angle,delta)
            record.update(file=identity(path,args.root),
                          fromSource=measure(original,after,rotation,delta),
                          expectedChildren=['5','6'] if i==1 else ['6','5'])
            record['versusControl'] = compare_to_control(old,after)
            record['sourceRemainderEqual'] = original['remainder']['ABC']==after['remainder']['ABC']
            record['expectedOrderIntact'] = after['order'][GROUP]==record['expectedChildren']
            if writer=='ui':
                peer = args.root / 'agent' / route / path.name
                if not args.partial or peer.is_file():
                    alternate = read(peer)
                    differences = common['paths'](path,peer)
                    record.update(agent=identity(peer,args.root),
                                  agentMemberDifferences=differences['changed'],
                                  agentGeometryEqual=alternate['objects']==after['objects'] and
                                                     alternate['order']==after['order'])
            record['beforeCenterPt'] = [x/UNIT for x in before['objects'][GROUP]['world']['center']]
            record['afterCenterPt'] = [x/UNIT for x in after['objects'][GROUP]['world']['center']]
            record['sourceNonTargetDeltas'] = [k for k in library['differences'](original['objects'],after['objects'])
                                               if k not in (GROUP,*CHILDREN)]
            group.append(record)
            before, prior = after, path
    results['findings'] = {name:summarize(rows,states) for name,rows in results['routes'].items()}
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('root','manifest','fixtures','external135','out'):
        parser.add_argument(arg,type=Path)
    parser.add_argument('--routes',choices=ROUTES,nargs='*',default=ROUTES)
    parser.add_argument('--partial',action='store_true',help='Development only. Stop each route at its first missing output.')
    parser.add_argument('--steps',type=Path,help='Optional guest A steps.jsonl for independent screenshot checks')
    args = parser.parse_args()
    results = audit(args)
    for route,steps in [('control',[results['control']]),*results['routes'].items()]:
        for r in steps:
            s = results['states'][r['after']]
            print(route,r['step'],r['writer'],r['after'][:12],'expected motion',r['frameChecks']['allFramesMatch'],
                  'child motion',r['frameChecks']['childFramesMatch'],'order',s['order'][GROUP],
                  'rotation',s['objects'][GROUP]['local']['rotation'],'center',s['objects'][GROUP]['world']['center'],
                  'changed',len(r['physical']['changed']),'lost',len(r['lost']),'extra',len(r['unexpectedParts']))
    with args.out.open('xb') as handle:
        handle.write(gzip.compress(dump(results),mtime=0))


if __name__=='__main__':
    main()
