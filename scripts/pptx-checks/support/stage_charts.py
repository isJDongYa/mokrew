# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Audit chart cache, workbook, table and package changes at both ends of a handoff."""
from collections import Counter, defaultdict
from io import BytesIO
from zipfile import ZipFile
from lxml import etree as ET
import paired_extensions as ext
import paired_opc as opc
import paired_text as nodes
from paired_packages import guard
from stage_parts import closed, compare_nodes, paths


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
    _, view, graph, doc = closed(path, digest)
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
                    xml = ET.fromstring(z.read(slide['part']),parser=opc.parser)
                    [para] = xml.findall('.//{*}tbl/{*}tr[2]/{*}tc[2]/{*}txBody/{*}p')
                    [run] = para.findall('{*}r/{*}rPr')
                    guard((run.get('b') in ['1','true'])==(bold and i!=7),'bold')
                    tables[i] = dict(cells=rows,target=[[ext.local(e),dict(e.attrib),e.text] for e in para.iter()])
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
    return dict(hash=digest,census=nodes.census(doc),doc=doc,opc=graph,extensions=view,charts=charts,tables=tables)


def compare(a,b,path1,path2,writer,target,targets):
    stats=defaultdict(Counter)
    tree=compare_nodes(a['doc'],b['doc'],'locked-stage',stats)
    for kind,s in stats.items():
        guard(s['paired']+s['sourceOnly']==a['census'][kind] and s['paired']+s['resultOnly']==b['census'][kind],
              'node accounting')
    extdiff=ext.compare(a['extensions'],b['extensions'])
    extindex=ext.review_index({'case':extdiff})['case']
    ix,rel=opc.compare(a['opc'],b['opc'])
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
