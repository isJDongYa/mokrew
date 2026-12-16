#!/usr/bin/env python3
"""Replay SHA-locked P046 and P052 A/B/C and External no-edit controls offline.
Args: evidence directory, fixture directory, tmp/pptx-20261216, tmp/core-validation/external135,
optional new .json.gz file. Python 3.10+, lxml. Never modifies a package.
"""
from collections import Counter, defaultdict
from io import BytesIO
from pathlib import Path
import gzip
import json
import runpy
import sys
from zipfile import ZipFile


def load(name):
    return runpy.run_path(str(Path(__file__).with_name(f'check-pptx-{name}.py')))


parts = load('external-control-parts')
nodes = load('handoff-text')
opc = load('handoff-opc')
ext = opc['tools']
ET = opc['ET']
sha, dump, guard = (ext[k] for k in ['sha','dump','guard'])
paths46 = {
    'WM': ['external/mk-p046-work.pptx','handoff6/externalHandoff/handoff.pptx','external/mk-wm046-third.pptx'],
    'WM-as': [f'external/mk-as046-{i}.pptx' for i in '123'],
    'MW': ['mw19/externalHandoff/handoff.pptx','external/mk-mw-046.pptx','mw21/externalHandoff/handoff.pptx'],
    'MW-as': [f'external/mk-am046-{i}.pptx' for i in '123']
}


def children(node, category):
    return [x for x in node['children'] if x['kind']==category]


def chart_checks(obj, samples):
    [sheet], [plot] = children(obj,'sheet'), children(obj,'plot')
    cells = {c['key']:c for c in children(sheet,'sheetCell')}
    guard(len(cells)==len(sheet['children'])==12 and sheet['key']=='Chart Data','sheet cells')
    guard(all(c['formula'] is None and not c['formulaAttrs'] for c in cells.values()),'formula cell')
    for col, expected in [('A',['North Pier','Outer Bay','Tide Beacon']), ('B',samples), ('C',['40','35','46'])]:
        guard([cells[col+k]['value'] for k in '234']==expected, 'unexpected series/category')
    out = []
    series = children(plot,'series')
    guard([s['order'] for s in series]==['0','1'], 'order')
    for s,col in zip(series,'BC',strict=True):
        formulas = {'tx':'$'+col+'$1','cat':'$A$2:$A$4','val':'$'+col+'$2:$'+col+'$4'}
        guard([c['key'] for c in s['children']]==list(formulas),'channel order')
        for ch in s['children']:
            formula = ch['formula']
            guard(formula=="'Chart Data'!"+formulas[ch['key']], 'unexpected formula '+str(formula))
            count = 1 if ch['key']=='tx' else 3
            guard(ch['cachePresent'] and len(ch['children'])==int(ch['count'])==count,'cache count')
            for i,pt in enumerate(ch['children']):
                guard(int(pt['key'])==i,'point')
                address = formulas[ch['key']][1]+str(1 if count==1 else i+2)
                cell = cells[address]
                guard(pt['value']==cell['value'], 'cache mismatch')
                out.append([s['key'],ch['key'],formula,i,address,pt['value'],cell['value']])
    return dict(plot=plot['type'],bindings=obj['bindings'],rows=out)


def state(path,digest,case,row,point,bold):
    raw = path.read_bytes()
    guard(sha(raw)==digest,'package hash mismatch '+path.name)
    known = parts['inspect_parts'](path)
    view = ext['inspect'](path,known)
    view['sha256'] = digest
    graph = opc['inventory'](path,known,view)
    doc = nodes['snapshot'](raw)
    tables,charts = {},{}
    p46 = case=='P046'
    with ZipFile(path) as z:
        for i,slide in enumerate(doc['children'],1):
            for obj in children(slide,'object'):
                cells = children(obj,'tableCell')
                if cells:
                    guard(len(cells)==20 and obj['key']=='5','expected table 5')
                    rows = {x['key']:x['text'] for x in cells}
                    guard(rows['R2C1']==['North Pier'] and rows['R2C2']==[row if i!=7 else '42'],'table value')
                    xml = ET.fromstring(z.read(slide['part']),parser=opc['parser'])
                    [para] = xml.findall('.//{*}tbl/{*}tr[2]/{*}tc[2]/{*}txBody/{*}p')
                    [run] = para.findall('{*}r/{*}rPr')
                    guard((run.get('b') in ['1','true'])==(bold and i!=7),'bold')
                    tables[i] = dict(cells=rows,target=[[ext['local'](e),dict(e.attrib),e.text] for e in para.iter()])
                if obj.get('dataLink'):
                    guard(obj['dataLink']==['package','internal'] and obj['key']=='5','chart link')
                    readings = ['42','38','50']
                    if i!=3:
                        readings[1 if p46 else 0] = point
                    checked = chart_checks(obj,readings)
                    for source,role,key in [(slide['part'],'chart','chart'),
                                            (obj['bindings']['chart']['part'],'package','book')]:
                        [edge]=[r for r in graph['edges'] if r['source']==source and r['role']==role]
                        guard(edge['part']==obj['bindings'][key]['part'] and len(edge['sites'])==1,'binding')
                    charts[i]=checked
    guard(list(tables)==([3,7] if p46 else [1]) and list(charts)==([4] if p46 else [2,3]),'missing objects')
    guard(len({c['bindings']['book']['part'] for c in charts.values()})==len(charts),'sharing introduced')
    return dict(hash=digest,census=nodes['census'](doc),doc=doc,opc=graph,extensions=view,charts=charts,tables=tables)


def residual(a,b):
    """QName ordinal changes at a physical path. No inference of node identity here."""
    def flatten(raw):
        out = {}
        def walk(n,address):
            seen = Counter()
            tags = []
            for sub in n:
                if not isinstance(sub.tag,str):
                    continue
                seen[sub.tag]+=1
                tags.append(sub.tag)
                walk(sub,address+'/'+sub.tag+'['+str(seen[sub.tag])+']')
            attrs = dict(n.attrib)
            if n.text is not None and (n.text.strip() or not tags):
                attrs['#text']=n.text
            attrs['#childOrder']=tags
            out[address]=attrs
        root=ET.fromstring(raw,parser=opc['parser'])
        walk(root,root.tag)
        return out
    x,y = flatten(a),flatten(b)
    result=[]
    for k in sorted(x.keys()|y.keys()):
        before,after = x.get(k,{}),y.get(k,{})
        if before!=after:
            result.append([k,{name:[sha(dump(d[name])) if name in d else None for d in [before,after]]
                              for name in sorted(before.keys()|after.keys()) if before.get(name)!=after.get(name)}])
    return result


def paths(a,b):
    with ZipFile(a) as z1, ZipFile(b) as z2:
        left,right=[{k:sha(z.read(k)) for k in z.namelist()} for z in [z1,z2]]
        changed=sorted(k for k in left.keys()|right.keys() if left.get(k)!=right.get(k))
        directories=[k for k in changed if k.endswith('/')]
        changed=[k for k in changed if k not in directories]
        return dict(before=left, after=right, changed=changed,directoryMarkers=directories,
                    xml={k:residual(z1.read(k),z2.read(k)) for k in changed
                         if k in left and k in right and k.endswith(('.xml','.rels'))})


def locked_siblings(left,right):
    # Replaying an edit deliberately changes the target body. Require the full
    # ordered set of identities, object families and table/channel addresses.
    def identity(n):
        return (n['kind'],n['key'],n.get('type'),n.get('content'))
    keys=list(map(identity,left))
    guard(keys==list(map(identity,right)) and len(set(keys))==len(keys),'ordered node keys differ')
    return zip(left,right,strict=True)


def compare_nodes(a,b,method,stats,path=''):
    # Use the common field-level analysis, including direct format signatures.
    step=nodes['compare'](dict(a,children=[]),dict(b,children=[]),method,stats,path)
    for i,(left,right) in enumerate(locked_siblings(a['children'],b['children']),1):
        pair=compare_nodes(left,right,'ordered-parent-kind-key-type-content',stats,path+'/'+str(i))
        pair.update(position=[i,i],relativeOrderChanged=False)
        step['children'].append(pair)
    return step


def compare(a,b,path1,path2,writer,target,targets):
    stats=defaultdict(Counter)
    tree=compare_nodes(a['doc'],b['doc'],'locked-stage',stats)
    for kind,s in stats.items():
        guard(s['paired']+s['sourceOnly']==a['census'][kind] and s['paired']+s['resultOnly']==b['census'][kind],
              'node accounting')
    extdiff=ext['compare'](a['extensions'],b['extensions'])
    extindex=ext['review_index']({'case':extdiff})['case']
    ix,rel=opc['compare'](a['opc'],b['opc'])
    for d in (rel,extdiff):
        d.pop('source')
        d.pop('result')
    values=[]
    for page,tab in a['tables'].items():
        for key,old in tab['cells'].items():
            val=b['tables'][page]['cells'][key]
            if old!=val:
                values.append([page,key,old,val])
    guard([(p,k) for p,k,_,_ in values]==([(targets[0],'R2C2')] if target=='text' else []),'other table')
    books={}
    for page,ch in a['charts'].items():
        follow=b['charts'][page]
        guard(ch['plot']==follow['plot'],'plot changed')
        book1,book2=[c['bindings']['book']['part'] for c in (ch,follow)]
        with ZipFile(path1) as z1,ZipFile(path2) as z2:
            books[page]=paths(BytesIO(z1.read(book1)),BytesIO(z2.read(book2)))
    physical=paths(path1,path2)
    expected=[]
    for s in [a,b]:
        if target=='point':
            expected.extend(v['part'] for v in s['charts'][targets[1]]['bindings'].values())
        elif target in ('text','bold'):
            expected.append(s['doc']['children'][targets[0]-1]['part'])
    extra=sorted(set(physical['changed'])-set(expected))
    return dict(writer=writer,task=target,source=a['hash'],result=b['hash'],expectedPaths=sorted(set(expected)),
                physical=physical,otherPhysicalPaths=extra,tableEdits=values,nested=books,
                stats=stats,tree=tree,extensionIndex=extindex,extensions=extdiff,opcIndex=ix,opc=rel)


def main(evidence,fixtures,desktop,external,out=None):
    blobs={}
    def record(name):
        raw=(evidence/name).read_bytes()
        blobs[name]=sha(raw)
        return json.loads(raw)
    manifest=record('handoff-controls-external.json')
    states={}
    results={}
    for case,src,control in ext['resolve_pairs']({k:manifest[k] for k in ('P046','P052')},fixtures,external):
        p46=case=='P046'
        targets=[3,4] if p46 else [1,2]
        row='43' if p46 else '44'
        initial,final=('38','39') if p46 else ('42','45')
        s0=manifest[case]['source']['sha256']
        states[s0]=state(src,s0,case,'42',initial,False)
        w0=manifest[case]['result']['sha256']
        states[w0]=state(control,w0,case,'42',initial,False)
        results[case+'-control']=[compare(states[s0],states[w0],src,control,'External','none',targets)]
        for mode in paths46:
            if p46:
                log=record(mode[:2]+'-P046'+mode[2:]+'.json')['states']
                items=[log['S'+str(i)] for i in range(4)]
                files=[desktop/n for n in paths46[mode]]
            else:
                items=record('handoff-052.json')['routes'][mode]['states']
                files=[external.parent/'external52'/entry['name'] for entry in items[1:]]
            guard(len(items)==4 and s0==items[0]['sha256'],'invalid states')
            before=src
            key=case+'-'+mode
            results[key]=[]
            end_text=p46 and mode.startswith('MW')
            for i,p in enumerate(files,1):
                prior=items[i-1]['sha256']
                digest=items[i]['sha256']
                states[digest]=state(p,digest,case,'44' if i==3 and end_text else row,
                                     final if i>=2 else initial, i==3 and not end_text)
                writer='External' if mode[(i-1)%2]=='W' else 'Mokrew'
                target=['text','point','text' if end_text else 'bold'][i-1]
                diff=compare(states[prior],states[digest],before,p,writer,target,targets)
                if i==(1 if mode.startswith('WM') else 2):
                    def lost_keys(d):
                        entries=states[d['source']]['extensions']['records']['extension']
                        return sorted([entries[j]['host'],entries[j]['key'],entries[j]['part']]
                                      for item in d['extensions']['matches']['extension']
                                      if item.get('keyAbsentInResult') for j in item['source'])
                    baseline=results[case+'-control'][0]
                    diff['sameAbsentKeysAsControl']=lost_keys(diff)==lost_keys(baseline)
                results[key].append(diff)
                before=p
    scripts={Path(f).name:sha(Path(f).read_bytes())
             for f in [__file__,parts['__file__'],nodes['__file__'],opc['__file__'],ext['__file__']]}
    report=dict(manifests=blobs,programs=scripts,states=states,results=results)
    if out:
        raw=dump(report)
        data=gzip.compress(raw,mtime=0)
        with out.open('xb') as f:
            f.write(data)
        guard(gzip.decompress(out.read_bytes())==raw,'report mismatch')
        print(sha(data),len(data))
    return report


if __name__=='__main__':
    report=main(*map(Path,sys.argv[1:]))
    for k,steps in report['results'].items():
        for d in steps:
            print(k,d['writer'],d['task'],len(d['otherPhysicalPaths']),
                  sum(len(v) for v in d['physical']['xml'].values()),d['extensionIndex']['extension'],
                  [len(b['changed']) for b in d['nested'].values()])

