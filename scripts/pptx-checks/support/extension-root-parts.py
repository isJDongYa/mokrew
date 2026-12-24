# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Resolve extension roots using original input hashes and offline schemas.
Only follow package-internal relationships. Never invoke external handlers."""
from collections import Counter, defaultdict
from hashlib import sha256
import json
from pathlib import Path
from posixpath import dirname, basename, normpath, join
import sys
from zipfile import ZipFile
from lxml import etree as X

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

D='{http://schemas.microsoft.com/office/drawing/2008/diagram}'
CX='{http://schemas.microsoft.com/office/drawing/2014/chartex}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
MC='{http://schemas.openxmlformats.org/markup-compatibility/2006}'
SVG='{http://schemas.microsoft.com/office/drawing/2016/SVG/main}'


def digest(payload):
    return sha256(payload).hexdigest()


def tree(pkg,path):
    return X.fromstring(pkg.read(path),X.XMLParser(no_network=True,resolve_entities=False))


def edges(pkg,part):
    path=join(dirname(part),'_rels',basename(part)+'.rels')
    result={}
    if path in pkg.namelist():
        for edge in tree(pkg,path):
            if edge.get('TargetMode')=='External':
                continue
            target=normpath(join(dirname(part),edge.get('Target'))).lstrip('/')
            result[edge.get('Id')]=(edge.get('Type').rsplit('/',1)[-1],target)
    return result


def plan(assets,fixtures,out,installed,alternate):
    original=json.loads((assets/'源包与编译.json').read_text())
    profiles=[Schemas(installed,alternate,family) for family in 'ST']
    namespaces={X.fromstring(data).get('targetNamespace') for schemas in profiles
                for _,files in schemas.profiles.values() for data in files.values()}
    by_name=Counter()
    data=[]
    for record in original['records']:
        requested=record['source']['counts'].get('ext',{})
        if not requested:
            continue
        file=fixtures/record['name']
        assert digest(file.read_bytes())==record['hash']
        roots=[]
        with ZipFile(file) as pkg:
            for part in pkg.namelist():
                if not part.lower().endswith(('.xml','.svg','.vml')):
                    continue
                node=tree(pkg,part)
                name=X.QName(node)
                if name.localname not in requested or name.namespace in namespaces:
                    continue
                roots.append(dict(part=part,namespace=name.namespace,root=name.localname,sha256=digest(pkg.read(part))))
                by_name[name.localname]+=1
        assert Counter(r['root'] for r in roots)==requested
        data.append(dict(id=record['id'],name=record['name'],sha256=record['hash'],roots=roots))
    assert len(data)==73 and sum(by_name.values())==141
    assert by_name==original['summary']['source']['ext']
    out.mkdir(parents=True,exist_ok=True)
    (out/'root-plan.json').write_text(json.dumps(data)+'\n')
    print(len(data),by_name)


C='{http://schemas.openxmlformats.org/drawingml/2006/chart}'
P188='{http://schemas.microsoft.com/office/powerpoint/2018/8/main}'
INK='{http://www.w3.org/2003/InkML}'
SVG_ROOT='{http://www.w3.org/2000/svg}'


def media_type(pkg,part):
    types=tree(pkg,'[Content_Types].xml')
    overrides={x.get('PartName'):x.get('ContentType') for x in types if x.get('PartName')}
    defaults={x.get('Extension'):x.get('ContentType') for x in types if x.get('Extension')}
    return overrides.get('/'+part,defaults.get(part.split('.')[-1]))


def verify_chart(pkg,host,edited):
    owner=host['part']
    slide=tree(pkg,owner)
    refs=edges(pkg,owner)
    [reference]=slide.findall('.//'+MC+'Choice/'+P+'graphicFrame/'+A+'graphic/'+A+'graphicData/'+CX+'chart')
    assert reference.getparent().get('uri')==CX[1:-1]
    assert refs[reference.get(R+'id')]==('chartEx',host['target'])
    frame=reference.getparent().getparent().getparent()
    assert frame.find(P+'nvGraphicFramePr/'+P+'cNvPr').get('id')==host['shapeId']
    assert media_type(pkg,host['target'])=='application/vnd.ms-office.chartex+xml'
    root=tree(pkg,host['target'])
    assert root.tag==CX+'chartSpace'
    data={k.get('id'):k for k in root.findall(CX+'chartData/'+CX+'data')}
    sequence=root.findall(CX+'chart/'+CX+'plotArea/'+CX+'plotAreaRegion/'+CX+'series')
    assert len(data)==len(sequence)==len(host['series'])==2
    for entry,projection in zip(sequence,host['series']):
        assert entry.get('layoutId')==projection['layoutId']
        ref=entry.find(CX+'dataId').get('val')
        for tag,kind,field,convert in (('strDim','cat','categories',str),('numDim','val','values',float)):
            [level]=data[ref].findall(CX+tag+'[@type="'+kind+'"]/'+CX+'lvl')
            points=sorted(level.findall(CX+'pt'),key=lambda x:int(x.get('idx')))
            assert len(points)==int(level.get('ptCount'))
            assert [convert(p.text) for p in points]==projection[field]
    fallback=frame.getparent().getparent().find(MC+'Fallback/'+P+'graphicFrame')
    props=fallback.find(P+'nvGraphicFramePr/'+P+'cNvPr')
    assert props.get('id')==host['shapeId']
    if edited:
        assert props.get('name')==edited['name']
    link=fallback.find(A+'graphic/'+A+'graphicData/'+C+'chart')
    rel,target=refs[link.get(R+'id')]
    assert rel=='chart' and target==host['display'][0]['part']
    assert tree(pkg,target).find(C+'chart/'+C+'plotArea/'+C+'lineChart') is not None


def verify_diagram(pkg,host,edited,counts):
    owner=host['part']
    source=host['data']
    data=tree(pkg,source)
    ns='{'+X.QName(data).namespace+'}'
    drawing=ns.replace('/diagram}', '/main}')
    slide=tree(pkg,owner)
    p='{'+X.QName(slide).namespace+'}'
    r=R if p==P else '{http://purl.oclc.org/ooxml/officeDocument/relationships}'
    [frame]=[n for n in slide.iter(p+'graphicFrame') if n.find(p+'nvGraphicFramePr/'+p+'cNvPr').get('id')==host['shapeId']]
    model=frame.find(drawing+'graphic/'+drawing+'graphicData/'+ns+'relIds')
    assert edges(pkg,owner)[model.get(r+'dm')]==('diagramData',source)
    [ext]=data.findall(ns+'extLst/'+drawing+'ext[@uri="'+D[1:-1]+'"]/'+D+'dataModelExt')
    rid=ext.get('relId')
    targets=[(kind,link) for kind,path in [('slide',owner),('data',source)]
             if (link:=edges(pkg,path).get(rid)) and link[0]=='diagramDrawing']
    assert len(targets)==1 and targets[0][1][1]==host['drawing']
    counts['drawing-owner-'+targets[0][0]]+=1
    cache=tree(pkg,host['drawing'])
    assert cache.tag==D+'drawing' and media_type(pkg,host['drawing'])=='application/vnd.ms-office.drawingml.diagramDrawing+xml'
    points={node.get('modelId'):node for node in data.findall(ns+'ptLst/'+ns+'pt')}
    assert list(points)==[k['id'] for k in host['nodes']]
    shapes={node.get('modelId'):node for node in cache.iter() if node.get('modelId')}
    assert list(shapes)==host['cache']
    assert set(shapes)<=set(points)
    linked=defaultdict(list)
    for item in host['nodes']:
        key=item['id']
        properties=points[key].find(ns+'prSet')
        associated=properties.get('presAssocID') if properties is not None else None
        assert associated==item.get('association')
        if key in shapes and shapes[key].find(D+'txBody') is not None:
            linked[associated or key].append(key)
    for item in host['nodes']:
        if item.get('editable'):
            assert linked[item['id']]==item['drawingIds']
            counts['editable-node']+=1
    counts['cached-shape']+=len(shapes)
    if edited:
        assert edited['views']==linked[edited['nodeId']]
        for record in [points[edited['nodeId']],*[shapes[k] for k in edited['views']]]:
            assert ''.join(k.text or '' for k in record.iter(drawing+'t'))==edited['text']


def verify_svg(pkg,host):
    owner=host['part']
    refs=edges(pkg,owner)
    [pic]=[k for k in tree(pkg,owner).iter(P+'pic') if k.find(P+'nvPicPr/'+P+'cNvPr').get('id')==host['shapeId']]
    [source]=pic.findall('.//'+SVG+'svgBlip')
    assert refs[source.get(R+'embed')]==('image',host['source'])
    assert media_type(pkg,host['source'])=='image/svg+xml'
    assert tree(pkg,host['source']).tag==SVG_ROOT+'svg'
    images=pic.findall('.//'+A+'blip')
    assert images and all(refs[image.get(R+'embed')]==('image',host['preview']) for image in images)
    assert media_type(pkg,host['preview'])=='image/png'
    assert pkg.read(host['preview']).startswith(b'\x89PNG\r\n\x1a\n')


def verify_edit(pkg,edit):
    if edit['kind']=='comment':
        authors=tree(pkg,'ppt/authors/review-roster.xml')
        comments=tree(pkg,'ppt/comments/thread1.xml')
        [author]=[k for k in authors.findall(P188+'author') if k.get('id')==edit['authorId']]
        assert author.get('userId')=='extension-check'
        [entry]=[k for k in comments.findall(P188+'cm') if k.get('id')==edit['commentId']]
        assert entry.get('authorId')==author.get('id')
        assert entry.find('.//'+A+'t').text==edit['text']
    if edit['kind']=='add-ink':
        stroke=edit['stroke']
        assert stroke['target'] in [v for _,v in edges(pkg,stroke['part']).values()]
        ink=tree(pkg,stroke['target'])
        assert ink.tag==INK+'ink'
        assert len(ink.find('.//'+INK+'trace').text.split(','))==3


def verify(fixtures,out,installed,alternate):
    strict=Schemas(installed,alternate,'S')
    alias='http://purl.oclc.org/ooxml/officeDocument/customXmlDataProps'
    schema='shared-customXmlDataProperties.xsd'
    validators={edition:strict.compile(edition,schema) for edition in 'EI'}
    files=json.loads((out/'root-plan.json').read_text())
    assert len(files)==73
    counts=Counter()
    groups=defaultdict(Counter)
    findings=[]
    for expected in files:
        result=json.loads((out/(expected['id']+'.json')).read_text())
        assert all(result[key]==expected[key] for key in ('name','sha256','id'))
        assert expected['roots']==[{k:r[k] for k in ('part','namespace','root','sha256')} for r in result['roots']]
        source=result['source']
        src=fixtures/result['name']
        assert digest(src.read_bytes())==result['sha256']
        assert len(result['writes'])==2
        edit=result.get('edit')
        if edit:
            assert len(edit['writes'])==2
            counts['negative-host']+=edit.get('negative',0)
        for item in result['roots']:
            group=groups[item['namespace'],item['root']]
            group['roots']+=1
            group[item['invalidRoot']]+=1
            checks=[x for x in result['checks'] if x['part']==item['part']]
            assert [x['edition'] for x in checks]==['ecma-2016','iso-2026']
            if item['root']=='datastoreItem':
                assert item['namespace']==alias and item['invalidRoot']=='schema-rejected'
                assert all(check['reason']=='projected' and check['schema']==schema for check in checks)
            else:
                assert all(check['reason'] in ('non-xml','no-schema') for check in checks)
            for check in checks:
                group[check['reason']]+=1
        reads=[(None,False)]+[(x,False) for x in result['writes']]
        if edit:
            reads.extend((x,True) for x in edit['writes'])
        for record,changed in reads:
            path=out/record['file'] if record else src
            if record:
                assert digest(path.read_bytes())==record['sha256']
                counts['edited-files' if changed else 'preserved-files']+=1
            with ZipFile(path) as pkg:
                if changed:
                    verify_edit(pkg,edit)
                else:
                    for part in result['roots']:
                        assert digest(pkg.read(part['part']))==part['sha256']
                        assert tree(pkg,part['part']).tag=='{'+part['namespace']+'}'+part['root']
                        if part['root']=='datastoreItem':
                            for ns,validator in validators.values():
                                assert ns=='{'+alias.removesuffix('DataProps')+'}'
                                projected=pkg.read(part['part']).replace(alias.encode(),ns[1:-1].encode())
                                validator.assertValid(X.fromstring(projected))
                                counts['custom-xml']+=1
                        if record:
                            groups[part['namespace'],part['root']]['preserved']+=1
                for chart in source['extendedCharts']:
                    verify_chart(pkg,chart,edit if changed else None)
                    counts['chart']+=1
                for index,diagram in enumerate(source['diagrams']):
                    if diagram.get('drawing'):
                        verify_diagram(pkg,diagram,edit if changed and index==0 else None,counts)
                for index,svg in enumerate(source['svg']):
                    verify_svg(pkg,record['edited'] if changed and index==0 else svg)
                    counts['svg']+=1
        findings.append({k:v for k,v in result.items() if k not in ('source','checks')})
    assert sum(x['roots'] for x in groups.values())==141
    assert all(g['roots']*2==g['preserved'] for g in groups.values())
    assert counts['preserved-files']==146 and counts['edited-files']==14
    assert counts['custom-xml']==30
    assert counts['negative-host']==19 and counts['chart']==15 and counts['svg']==72
    assert counts['drawing-owner-slide']==376 and counts['drawing-owner-data']==6
    assert counts['cached-shape']==5157 and counts['editable-node']==2101
    summary={'accepted':['EX-04','OX-049','OX-050','OX-069','OX-070','OX-076'],'counts':counts,
        'groups':[dict(namespace=n,root=r,**g) for (n,r),g in sorted(groups.items())],'files':findings}
    (out/'standard-extension-roots.json').write_text(json.dumps(summary,indent=2,ensure_ascii=False)+'\n')
    print(dict(counts))


if __name__=='__main__':
    {'plan':plan, 'verify':verify}[sys.argv[1]](*map(Path,sys.argv[2:]))
