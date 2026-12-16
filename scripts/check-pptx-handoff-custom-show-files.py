#!/usr/bin/env python3
"""Read-only offline P054 handoff audit. Uses existing closed files and session receipts.

Python 3.10+, lxml. Arguments: shows232, handoff-controls-external.json, fixtures,
external135, new .json.gz, optional --routes WM-in WM-as MW-in MW-as.
"""
import argparse
from collections import Counter, defaultdict
import gzip
import json
from pathlib import Path
import runpy
from zipfile import ZipFile

common = runpy.run_path(str(Path(__file__).with_name('check-pptx-handoff-chart-audit.py')))
opc, ext, nodes, parts, ET, sha, dump, guard = (
    common[k] for k in ['opc', 'ext', 'nodes', 'parts', 'ET', 'sha', 'dump', 'guard'])
play = common['load']('handoff-playback')
ROUTES = {
    'WM-in': ('locate', 'wiB', 'wm-in-c'),
    'WM-as': ('wm-as-a', 'waB', 'wm-as-c'),
    'MW-in': ('miA', 'mw-in-b', 'miC'),
    'MW-as': ('maA', 'mw-as-b', 'maC'),
}


def read(path):
    raw = path.read_bytes()
    return json.loads(raw), sha(raw)


def checked_file(folder, name):
    candidate = folder / name
    guard(name == Path(name).name and name.endswith('.pptx') and
          candidate.resolve().parent == folder.resolve(), 'Unexpected file name')
    return candidate


def external_save(folder, before, mode):
    receipt, digest = read(folder / 'complete.json')
    session = receipt['opened']
    guard(receipt['source'] == before and session['quit'], 'Wrong External input or incomplete close')
    original = checked_file(folder, session['file'])
    guard(sha(original.read_bytes()) == receipt['inplace'], 'Stale External file')
    if mode == 'saveAs':
        target = checked_file(folder, session['outputFile'])
        guard(original != target and receipt['inplace'] == before, 'Save As overwrote input')
        guard(sha(target.read_bytes()) == receipt['saved'], 'Wrong External output file')
    else:
        target = original
        guard(receipt['saved'] is None, 'In-place log also records export')
    return target, dict(label=folder.name, receipt=digest, start=session['start'], end=session['end'],
                        opened=original.name, output=target.name, inplace=receipt['inplace'], saved=receipt['saved'])


def expected(plan, route, stage):
    heading = plan['B']['old'] if stage in ['S0', 'A'] else plan['B']['titles'][list(ROUTES).index(route)]
    order = plan['A' if stage == 'B' else stage]
    return dict(order=list(map(str, plan['slideIds'])), show=plan['show'],
                route=list(map(str, order)), heading=heading)


def mokrew_save(folder, before, mode, route, stage, prior, goal):
    agent, agent_hash = read(folder / 'agent.pptx.json')
    directory = folder / 'desktop' / 'P054' / mode
    desktop, desk_hash = read(directory / 'desktop.json')
    guard((route[:2], mode, stage) == (agent['direction'], agent['mode'], agent['step']), 'Agent scope')
    guard(desktop['code'] == 'P054' and desktop['mode'] == mode and
          agent['input'] == desktop['source'] == before and desktop['tree'] == agent['tree'], 'Input mismatch')
    verify = stage == 'verify'
    if verify:
        target = None
        guard(not desktop['stages'] and agent['output'] == before and not agent['parts'], 'Unexpected save')
        guard(desktop['verification']['observed'] == goal, 'Wrong desktop verification')
    else:
        [record] = desktop['stages']
        target = directory / (stage + '.pptx')
        guard(record['prior'] == before and record['step'] == stage and record['observed'] == goal,
              'Desktop target')
        guard(record['parts'] == agent['parts'] and not record['referenceDelta'], 'Mokrew change set mismatch')
        guard(sha((folder / 'agent.pptx').read_bytes()) == agent['output'] ==
              sha(target.read_bytes()) == record['output'] == record['reopened']['version'], 'Mokrew output')
        history = [(record[key]['dirty'], record[key]['cursor'])
                   for key in ('start','live','undo','redo','saved','reopened')]
        guard(history == [(False,0), (True,1), (False,0), (True,1), (False,1), (False,0)], 'Desktop history')
    expected_labels = ['before','reopen'] if verify else ['before','live','undo','redo','reopen']
    for state, key in zip(agent['states'], expected_labels, strict=True):
        wanted = prior if key in ('before','undo') else goal
        guard(state['label'] == key and all(state[k] == v for k,v in wanted.items()), 'Agent readback')
    playback = [dict(title='range', seen=['257','259'], returned='257'),
                dict(title=goal['show'], seen=goal['route'], returned='257')]
    guard(desktop['playback'] == playback, 'Wrong desktop sequence or return')
    return target, dict(label=folder.name, desktopReceipt=desk_hash, agentReceipt=agent_hash,
                        tree=agent['tree'], parts=agent['parts'], playback=desktop['playback'],
                        agentHistory=[[s['label'],s['revision']] for s in agent['states']])


def links(graph, source, role):
    return {edge['id']:edge['part'] for edge in graph['edges']
            if edge['source'] == source and edge['role'] == role and 'part' in edge}


def bind_pages(z, graph, doc, plan):
    [owner] = links(graph, '', 'officeDocument').values()
    root = ET.fromstring(z.read(owner), parser=opc['parser'])
    slide_targets = links(graph, owner, 'slide')
    pages = []
    rid_to_id = {}
    for node, page in zip(root.findall('{*}sldIdLst/{*}sldId'), doc['children'], strict=True):
        rid = ext['attr_rid'](node)
        sid = node.get('id')
        part = slide_targets[rid]
        guard(sid == page['key'] and part == page['part'], 'Page correspondence')
        [layout] = links(graph, part, 'slideLayout').values()
        [master] = links(graph, layout, 'slideMaster').values()
        [theme] = links(graph, master, 'theme').values()
        [notes] = links(graph, part, 'notesSlide').values()
        [back] = links(graph, notes, 'slide').values()
        guard(back == part and [layout,master,theme] == page['sourceParts'], 'Wrong owner')
        [note] = [c for c in page['children'] if c['kind']=='notes']
        guard(note['part'] == notes, 'Wrong notes page')
        rid_to_id[rid] = sid
        pages.append(dict(id=sid, rId=rid, part=part, layout=layout, master=master, theme=theme, notes=notes,
                          notesToSlide=back, show=page['show']))
    guard(len(slide_targets) == len(rid_to_id) == len(set(slide_targets.values())) == 5, 'Slide mapping')
    [show] = root.findall('{*}custShowLst/{*}custShow')
    show_keys = [ext['attr_rid'](n) for n in show.findall('{*}sldLst/{*}sld')]
    guard(show.get('id') == '1', 'Unexpected scheme ID')
    [title_page] = [p for p in doc['children'] if p['key'] == str(plan['B']['slide'])]
    [shape] = [n for n in title_page['children'] if n['kind']=='object' and n['key']==str(plan['B']['shape'])]
    [title] = shape['text']
    title_xml = ET.fromstring(z.read(title_page['part']), parser=opc['parser'])
    [body] = [s.find('{*}txBody') for s in title_xml.findall('{*}cSld/{*}spTree/{*}sp')
              if s.find('{*}nvSpPr/{*}cNvPr').get('id') == shape['key']]
    title_ranges = [[ext['local'](n),dict(n.attrib),n.text]
                    for n in body.iter()]
    def signature(node):
        return [node.tag, sorted(node.attrib.items()),
                None if ext['local'](node)=='t' else node.text, [signature(child) for child in node]]
    skeleton = sha(dump(signature(body)))
    observed = dict(order=[p['id'] for p in pages], show=show.get('name'),
                    route=[rid_to_id[k] for k in show_keys], heading=title)
    return dict(pages=pages, titleRanges=title_ranges, titleStructureWithoutText=skeleton, actual=observed, schemeId=show.get('id'), memberRIds=show_keys,
                presentation=owner, titlePart=title_page['part'])


def properties(z, graph, owner):
    [path] = links(graph, owner, 'presProps').values()
    root = ET.fromstring(z.read(path), parser=opc['parser'])
    print_raw = dict(root.find('{*}prnPr').attrib)
    # CT_PrintProperties uses false as the default for scaleToFitPaper.
    normalized = dict(print_raw)
    for name in ('frameSlides','hiddenSlides','scaleToFitPaper'):
        normalized[name] = normalized.get(name,'0') in ('1','true')
    pen = root.find('{*}showPr/{*}penClr')
    values = {ext['local'](n):n.get('val') for n in root.iter() if ext['local'](n) in
              ('showMediaCtrls','defaultImageDpi','discardImageEditData','chartTrackingRefBased')}
    metadata = {}
    for path in z.namelist():
        if path.startswith('docProps/') and path.endswith('.xml'):
            metadata[path] = [[node.tag,sha(dump(ext['payload'](node)))]
                              for node in ET.fromstring(z.read(path), parser=opc['parser'])]
    return dict(printRaw=print_raw, printing=normalized, pen=ext['payload'](pen) if pen is not None else None,
                extensionSettings=values, metadata=metadata)


def inspect(path, plan, wanted):
    raw = path.read_bytes()
    census = parts['inspect_parts'](path)
    guard(sha(raw) == census['sha256'], 'Input changed during read')
    view = ext['inspect'](path, census)
    view['sha256'] = census['sha256']
    graph = opc['inventory'](path, census, view)
    doc = nodes['snapshot'](raw)
    with ZipFile(path) as z:
        bound = bind_pages(z, graph, doc, plan)
        settings = properties(z, graph, bound['presentation'])
    guard(bound['actual'] == wanted, 'Wrong slide list, scheme or title '+path.name)
    self_tree = common['compare_nodes'](doc,doc,'identity',defaultdict(Counter))
    playback = play['snapshot'](raw, dict(tree=self_tree), 'source', census)
    guard(playback['shows'][0]['pages']==[wanted['order'].index(k)+1 for k in wanted['route']],
          'Independent playback list mismatch')
    return dict(hash=sha(raw), census=census, doc=doc, opc=graph, extensions=view,
                bound=bound, settings=settings, playback=playback)


def differences(a,b):
    return sorted(k for k in a.keys()|b.keys() if a.get(k)!=b.get(k))


def object_changes(tree):
    rows = []
    def visit(node, sid=None, notes=False):
        left = node['source']
        if left['kind'] == 'page':
            sid = left['key']
        if left['kind'] == 'notes':
            notes = True
        if left['kind']=='object' and (node['different'] or node['formatChanges']):
            rows.append(dict(page=sid, notes=notes, id=left['key'], path=node['path'],
                             content=node['different'], style=node['formatChanges']))
        for child in node['children']:
            visit(child,sid,notes)
    visit(tree)
    return rows


def lost(view, comp):
    return sorted([view['records']['extension'][i][k] for k in ('part','host','key')]
                  for row in comp['matches']['extension'] if row.get('keyAbsentInResult')
                  for i in row['source'])


def compare(a,b,p,q,writer,stage):
    stats = defaultdict(Counter)
    tree = common['compare_nodes'](a['doc'],b['doc'],'locked-parent',stats)
    changes = object_changes(tree)
    text_changes = [[n['page'],n['id'],n['notes']] for n in changes if 'text' in n['content']]
    physical = common['paths'](p,q)
    expected_paths = {'A':[a['bound']['presentation']], 'B':[a['bound']['titlePart']],
                      'C':[a['bound']['presentation']], 'control':[]}[stage]
    ext_diff = ext['compare'](a['extensions'],b['extensions'])
    ext_index = ext['review_index']({'case':ext_diff})['case']
    ix, rel = opc['compare'](a['opc'],b['opc'])
    for d in (rel,ext_diff):
        d.pop('source')
        d.pop('result')
    extension_loss = lost(a['extensions'],ext_diff)
    extra = sorted(set(physical['changed'])-set(expected_paths))
    metadata_changes = {}
    for path in differences(a['settings']['metadata'], b['settings']['metadata']):
        def indexed(state):
            result = defaultdict(list)
            for key,value in state['settings']['metadata'].get(path,[]):
                result[key].append(value)
            return result
        metadata_changes[path] = differences(indexed(a),indexed(b))
    # The packed document can be valid even if a stage introduced unrelated changes.
    residual = []
    if text_changes != ([['257','2',False]] if stage=='B' else []):
        residual.append('textOutsidePlan')
    if extra:
        residual.append('additionalPhysicalParts')
    if extension_loss:
        residual.append('extensionLoss')
    title_skeleton_same = a['bound']['titleStructureWithoutText'] == b['bound']['titleStructureWithoutText']
    # An edited run can have a different span length. Scope this classification
    # to one physical character-data diff and identical surrounding markup.
    title_part = a['bound']['titlePart']
    fields = physical['xml'].get(title_part, [])
    text_only = (stage=='B' and title_skeleton_same and len(fields)==1 and
                 fields[0][0].endswith('}t[1]') and list(fields[0][1])==['#text'] and
                 text_changes==[['257','2',False]])
    reordered = physical['xml'].get(a['bound']['presentation'], [])
    positions = {'A':['1','2'], 'C':['2','3']}
    swap_only = (stage in positions and len(reordered)==2 and
                 all(path.endswith('}sld['+index+']') and '}custShowLst[' in path
                     and len(fields)==1 and next(iter(fields)).endswith('/relationships}id')
                     for (path,fields),index in zip(reordered,positions[stage],strict=True)))
    if not (swap_only or text_only) and stage!='control':
        residual.append('additionalFieldsInTargetPart')
    if any(n['style'] and not (text_only and n['page']=='257' and n['id']=='2' and not n['notes']
                              and n['style']==['ranges']) for n in changes):
        residual.append('objectStyle')
    if any(n['content'] and ([n['page'],n['id'],n['notes']]!=['257','2',False] or stage!='B'
           or set(n['content'])-{'text','literal','numbers'}) for n in changes):
        residual.append('objectOutsidePlan')
    if [item['notes'] for item in a['census']['slides']] != [item['notes'] for item in b['census']['slides']]:
        residual.append('changedNoteText')
    if a['playback']['switches'] != b['playback']['switches']:
        residual.append('changedShowSwitches')
    for key in ('sections','schemes'):
        if a['census'][key]!=b['census'][key] and not (key=='schemes' and stage in ('A','C')):
            residual.append(key)
    for key in ('printing','pen','extensionSettings'):
        if a['settings'][key]!=b['settings'][key]:
            residual.append(key)
    playback = play['difference'](a['playback'],b['playback'])
    if playback['pages'] or set(playback['document'])-{'shows'}:
        residual.append('playbackMarkup')
    for key in ('unreachable','noType','unbound'):
        if ix['result'][key]:
            residual.append(key)
    return dict(targetTextOnly=text_only, targetSwapOnly=swap_only, titleMarkupUnchanged=title_skeleton_same,
                stage=stage,writer=writer,source=a['hash'],result=b['hash'],physical=physical,
                expectedPaths=expected_paths,extraPaths=extra,residual=residual,objectChanges=changes,
                changesToMetadata=metadata_changes,settingsChanges=differences(a['settings'],b['settings']),
                sectionChanged=a['census']['sections']!=b['census']['sections'],
                printEffectiveChanged=a['settings']['printing']!=b['settings']['printing'],
                schemeChanged=a['census']['schemes']!=b['census']['schemes'],
                playback=playback,tree=tree,stats=stats,extensionIndex=ext_index,extensions=ext_diff,
                lost=extension_loss,opcIndex=ix,opc=rel)


def audit(root, control_file, fixtures, external, routes):
    manifest, manifest_hash = read(control_file)
    plan, plan_hash = read(root/'plan.json')
    control = manifest['P054']
    guard(plan['source']==control['source']['sha256'] and plan['fixture']==control['name'], 'Wrong S0 manifest')
    [(_, source, copy)] = list(ext['resolve_pairs']({'P054':control}, fixtures,external))
    initial = expected(plan,'WM-in','S0')
    s0 = inspect(source,plan,initial)
    baseline = inspect(copy,plan,initial)
    baseline_diff = compare(s0,baseline,source,copy,'External','control')
    states = {s0['hash']:s0, baseline['hash']:baseline}
    results = {}
    for name in routes:
        mode = 'inplace' if name.endswith('-in') else 'saveAs'
        before,previous,prior = s0,source,initial
        route = dict(steps=[],firstOutsidePlan=None)
        results[name] = route
        for i,(key,label) in enumerate(zip('ABC',ROUTES[name],strict=True)):
            goal = expected(plan,name,key)
            writer = 'External' if name[i%2]=='W' else 'Mokrew'
            if writer=='External':
                target,receipt = external_save(root/label,before['hash'],mode)
            else:
                target,receipt = mokrew_save(root/label,before['hash'],mode,name,key,prior,goal)
            after = inspect(target,plan,goal)
            states[after['hash']] = after
            diff = compare(before,after,previous,target,writer,key)
            diff.update(receipt=receipt,file=target.relative_to(root).as_posix())
            if diff['residual'] and route['firstOutsidePlan'] is None:
                route['firstOutsidePlan'] = [writer,key]
            if writer=='External':
                diff['againstNoEdit'] = dict(sameExtensionLoss=diff['lost']==baseline_diff['lost'],
                    sameExtensionSettings=after['settings']['extensionSettings']==baseline['settings']['extensionSettings'],
                    sameTitleMarkup=after['bound']['titleStructureWithoutText']==baseline['bound']['titleStructureWithoutText'],
                    differencesInPlayback=play['difference'](baseline['playback'],after['playback']),
                    samePrint=after['settings']['printing']==baseline['settings']['printing'],
                    samePlaySettings=after['playback']['settings']==baseline['playback']['settings'],
                    objectStyleDifferences=[n for n in object_changes(common['compare_nodes'](
                        baseline['doc'],after['doc'],'control',defaultdict(Counter))) if n['style']])
            else:
                guard(receipt['parts']==diff['physical']['changed'], 'Wrong reported parts')
            route['steps'].append(diff)
            before,previous,prior = after,target,goal
        if name.startswith('WM'):
            folder = root/('wiVerify' if mode=='inplace' else 'waVerify')
            _,route['closedReadback'] = mokrew_save(folder,before['hash'],mode,name,'verify',prior,goal)
    files = [__file__,*(s['__file__'] for s in (common,parts,nodes,ext,opc,play))]
    return dict(programs={Path(p).name:sha(Path(p).read_bytes()) for p in files},plan=plan,
                manifestHash=manifest_hash,planHash=plan_hash,control=baseline_diff,states=states,routes=results)


def main():
    args = argparse.ArgumentParser(description=__doc__)
    for key in ('root','control','fixtures','external','result'):
        args.add_argument(key,type=Path)
    args.add_argument('--routes',choices=list(ROUTES),nargs='+',default=list(ROUTES))
    opts=args.parse_args()
    data=audit(opts.root,opts.control,opts.fixtures,opts.external,opts.routes)
    raw=dump(data)
    compressed=gzip.compress(raw,mtime=0)
    with opts.result.open('xb') as f:
        f.write(compressed)
    guard(gzip.decompress(opts.result.read_bytes())==raw,'Changed report')
    print('SHA-256',sha(compressed))
    for name,route in data['routes'].items():
        print(name,'first extra',route['firstOutsidePlan'])
        for step in route['steps']:
            print(step['stage'],step['writer'],step['result'][:12],
                  len(step['physical']['changed']),len(step['lost']),step['residual'])


if __name__=='__main__':
    main()

