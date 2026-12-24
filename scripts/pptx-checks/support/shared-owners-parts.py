# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""P211/P212 media, P193 chart, theme defaults and the diagram layout's own r:blip targets."""
from collections import Counter
from copy import deepcopy
from functools import lru_cache
from hashlib import sha256
import json,posixpath,shutil,sys
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from lxml import etree as x

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

F,O,installed,alternate=map(Path,sys.argv[2:])
schemas={family:Schemas(installed,alternate,family) for family in 'ST'}
fixture=F/'regressions/xsd-dml-media-build'
sources={'S':fixture/'pptx-strict-dml-media-and-build-owners.pptx','T':fixture/'pptx-transitional-dml-media-and-build-owners.pptx'}
charts={fam:F/('regressions/xsd-chart-drawing-and-diagram/pptx-v004-'+label+'-chart-drawing-and-diagram.pptx')
        for fam,label in [('S','strict'),('T','transitional')]}
slide='ppt/slides/slide1.xml'
layout='ppt/diagrams/layout1.xml'
theme={'S':'ppt/slideMasters/theme/theme2.xml','T':'ppt/theme/theme1.xml'}
poster='ppt/media/dml-fixture-poster.png'
wave='ppt/media/gauge-cue.wav'
manifest='[Content_Types].xml'
mp='http://schemas.openxmlformats.org/package/2006/relationships'
sub=x.SubElement
write=lambda p,d:p.write_text(json.dumps(d,ensure_ascii=False)+'\n')
digest=lambda b:sha256(b).hexdigest()
emit=lambda el:x.tostring(el,encoding='utf-8',xml_declaration=True)
read=lambda p:json.loads(p.read_text())
rels=lambda p:posixpath.join(posixpath.dirname(p),'_rels',posixpath.basename(p)+'.rels')
at=lambda root,name:root.find('.//{*}'+name)
def schema_file(kind): return {'theme':'dml-main','layout':'dml-diagram','slide':'pml'}[kind]
@lru_cache(None)
def schema(profile,kind):
    return schemas[profile[1]].compile(profile[0],schema_file(kind)+'.xsd')[1]
def ns(root): return '{'+x.QName(root).namespace+'}'
def contents(path):
    with ZipFile(path) as z:return {k:z.read(k) for k in z.namelist()}
def sibling(parent,tag):
    n=x.Element(tag);parent.insert(0,n);return n
def expect_valid(profile,part,node):
    spec=schema(profile,part)
    assert spec.validate(node),(profile,part,str(spec.error_log)[:600])
def native(family):
    original=contents(sources[family] if family=='S' else charts[family])
    root=x.fromstring(original[slide])
    colors=x.fromstring(original[theme[family]])
    diagram=x.fromstring(original[layout])
    ppt,draw,dgm=map(ns,[root,colors,diagram])
    relationships=x.fromstring(original[rels(slide)])
    r=relationships[0].get('Type').rsplit('/',1)[0]
    src=x.fromstring(contents(sources[family])[slide])
    if family=='T':
        media=contents(sources[family])
        original[poster]=media[poster]
        for item in x.fromstring(media[rels(slide)]):
            if item.get('Id','').startswith('rDml'): relationships.append(deepcopy(item))
        for node in at(src,'spTree').findall(ppt+'pic'):
            if int(at(node,'cNvPr').get('id'))>=701:at(root,'spTree').append(deepcopy(node))
        timing=deepcopy(src.find(ppt+'timing'))
        if root.find(ppt+'extLst') is not None:root.find(ppt+'extLst').addprevious(timing)
        else:root.append(timing)
        bld=sub(at(timing,'bldLst'),ppt+'bldGraphic',spid='90',grpId='11')
        sub(sub(bld,ppt+'bldSub'),draw+'bldChart',bld='category',animBg='false')
    link='{'+r+'}'
    copy=deepcopy(next(node for node in at(root,'spTree').findall(ppt+'pic') if at(node,'cNvPr').get('id')=='704'))
    at(copy,'cNvPr').set('id','705');at(copy,'cNvPr').set('name','Gauge wave file')
    cue=at(copy,'audioCd')
    cue.getparent().replace(cue,x.Element(draw+'wavAudioFile',{link+'embed':'rDmlWave','name':'Gauge cue'}))
    at(root,'spTree').append(copy)
    sub(relationships,'{'+mp+'}Relationship',Id='rDmlWave',Type=r+'/audio',Target='../media/gauge-cue.wav')
    original[wave]=(fixture/'media/gauge-tone.wav').read_bytes()
    original[rels(slide)]=emit(relationships)
    table=x.fromstring(original[manifest])
    for part,mime in [(wave,'audio/wav'),(poster,'image/png')]:
        if not any(row.get('PartName')=='/'+part for row in table):sub(table,ns(table)+'Override',PartName='/'+part,ContentType=mime)
    original[manifest]=emit(table)
    group=sub(at(root,'spTree'),ppt+'grpSp')
    nv=sub(group,ppt+'nvGrpSpPr')
    sub(nv,ppt+'cNvPr',id='706',name='Gauge group')
    sub(nv,ppt+'cNvGrpSpPr');sub(nv,ppt+'nvPr')
    transform=sub(sub(group,ppt+'grpSpPr'),draw+'xfrm')
    for prefix in ['','ch']:
        sub(transform,draw+('chOff' if prefix else 'off'),x='0',y='0')
        sub(transform,draw+('chExt' if prefix else 'ext'),cx='200000',cy='200000')
    for index in [707,708]:
        shape=sub(group,ppt+'sp')
        meta=sub(shape,ppt+'nvSpPr')
        sub(meta,ppt+'cNvPr',id=str(index),name='Gauge '+str(index))
        sub(meta,ppt+'cNvSpPr');sub(meta,ppt+'nvPr')
        props=sub(shape,ppt+'spPr')
        position=sub(props,draw+'xfrm')
        sub(position,draw+'off',x=str((index-707)*100000),y='0')
        sub(position,draw+'ext',cx='100000',cy='100000')
        sub(sub(props,draw+'prstGeom',prst='rect'),draw+'avLst')
    effect=deepcopy(at(root,'animEffect'))
    at(effect,'cTn').set('id','410')
    at(effect,'cTn').set('grpId','21')
    target=at(effect,'spTgt')
    target.clear();target.set('spid','706')
    sub(target,ppt+'subSp',spid='707')
    at(root,'childTnLst').append(effect)
    for item in list(colors):
        if x.QName(item).localname in ['objectDefaults','extraClrSchemeLst']: colors.remove(item)
    defaults=x.Element(draw+'objectDefaults')
    colors.insert(1,defaults)
    for name in ['spDef','lnDef','txDef']:
        data=sub(defaults,draw+name)
        for key in ['spPr','bodyPr','lstStyle']:sub(data,draw+key)
        style=sub(data,draw+'style')
        for key in ['lnRef','fillRef','effectRef','fontRef']:
            child=sub(style,draw+key,idx='minor' if key=='fontRef' else '1')
            sub(child,draw+'schemeClr',val='accent1')
        sub(data,draw+'extLst')
    sub(defaults,draw+'extLst')
    schemes=x.Element(draw+'extraClrSchemeLst')
    colors.insert(2,schemes)
    for index in range(2):
        entry=sub(schemes,draw+'extraClrScheme')
        scheme=deepcopy(at(colors,'clrScheme'))
        scheme.set('name','River '+str(index))
        entry.append(scheme)
        if index==0:
            cmap=sub(entry,draw+'clrMap',bg1='lt1',tx1='dk1',bg2='lt2',tx2='dk2',hlink='hlink',folHlink='folHlink')
            for i in range(1,7):cmap.set('accent'+str(i),'accent'+str(i))
    image=at(diagram,'shape')
    image.set(link+'blip','rId_Poster_影像')
    refs=x.Element('{'+mp+'}Relationships',nsmap={None:mp})
    sub(refs,'{'+mp+'}Relationship',Id='rId_Poster_影像',Type=r+'/image',Target='../media/dml-fixture-poster.png')
    original[rels(layout)]=emit(refs)
    return original,{'slide':root,'theme':colors,'layout':diagram},link

def probes(family,trees,link):
    result=[]
    def case(owner,code,name,edit,valid=False,semantic=None):
        root=deepcopy(trees[owner])
        edit(root)
        assert emit(root)!=emit(trees[owner]),name
        for edition in 'EI':
            spec=schema(edition+family,owner)
            assert spec.validate(root)==valid,(family,owner,name,valid,str(spec.error_log)[:420])
        payload=emit(root)
        result.append(dict(id=code,owner=owner,name=name,xml=payload.decode(),hash=digest(payload),xsd=valid,
                           valid=valid if semantic is None else semantic))
    def remove(node):node.getparent().remove(node)
    def repeat(node):node.addnext(deepcopy(node))
    def swap(node):node.addprevious(node.getnext())
    for name in ['audioCd','audioFile','videoFile','quickTimeFile','wavAudioFile']:
        code='DG-007' if name=='videoFile' else 'DG-006'
        case('slide',code,name+'-omit',lambda r:remove(at(r,name)),True)
        case('slide',code,name+'-repeat',lambda r:repeat(at(r,name)))
        case('slide',code,name+'-namespace',lambda r:setattr(at(r,name),'tag','{urn:wrong}'+name))
        case('slide',code,name+'-wrong-host',lambda r:at(r,'spPr').append(at(r,name)))
        case('slide',code,name+'-child',lambda r:sub(at(r,name),ns(at(r,name))+'bad'))
        if name=='audioCd':
            for tag in ['st','end']:
                case('slide',code,name+'-omit-'+tag,lambda r:remove(at(at(r,name),tag)))
                case('slide',code,name+'-track-'+tag,lambda r:at(at(r,name),tag).set('track','256'))
        else:
            key=link+('embed' if name=='wavAudioFile' else 'link')
            case('slide',code,name+'-reference',lambda r:at(r,name).attrib.pop(key))
    for name,code in [('bldDgm','DG-103'),('bldChart','DG-106')]:
        case('slide','DG-102',name+'-default',lambda r:at(r,name).attrib.pop('bld'),True)
        case('slide',code,name+'-unknown',lambda r:at(r,name).set('bld','unknown'))
        case('slide',code,name+'-other',lambda r:at(r,name).set('bld','series' if name=='bldDgm' else 'one'))
        case('slide',code,name+'-repeat',lambda r:repeat(at(r,name)))
    case('slide','DG-246','token-omit',lambda r:at(r,'subSp').attrib.pop('spid'))
    case('slide','DG-246','token-empty',lambda r:at(r,'subSp').set('spid',''),True)
    case('slide','DG-246','token-long',lambda r:at(r,'subSp').set('spid','  甲 '+'X'*1024+'  '),True)
    case('slide','DG-246','token-misplaced',lambda r:repeat(at(r,'subSp')))
    for name in ['spDef','lnDef','txDef']:
        for tag in ['spPr','bodyPr','lstStyle','style','extLst']:
            case('theme','DG-252',name+'-omit-'+tag,lambda r:remove(at(at(r,name),tag)),tag in ['style','extLst'])
            case('theme','DG-252',name+'-repeat-'+tag,lambda r:repeat(at(at(r,name),tag)))
        case('theme','DG-252',name+'-order',lambda r:swap(at(at(r,name),'spPr')))
        case('theme','DG-253',name+'-omit',lambda r:remove(at(r,name)),True)
        case('theme','DG-253',name+'-repeat',lambda r:repeat(at(r,name)))
    case('theme','DG-253','defaults-order',lambda r:swap(at(r,'spDef')))
    case('theme','DG-253','defaults-empty',lambda r:at(r,'objectDefaults').clear(),True)
    for tag in ['clrScheme','clrMap']:
        case('theme','DG-257',tag+'-omit',lambda r:remove(at(at(r,'extraClrScheme'),tag)),tag=='clrMap')
        case('theme','DG-257',tag+'-repeat',lambda r:repeat(at(at(r,'extraClrScheme'),tag)))
    case('theme','DG-257','scheme-order',lambda r:swap(at(at(r,'extraClrScheme'),'clrScheme')))
    case('theme','DG-258','scheme-empty',lambda r:at(r,'extraClrSchemeLst').clear(),True)
    case('theme','DG-258','scheme-repeat',lambda r:repeat(at(r,'extraClrScheme')),True)
    case('theme','DG-258','scheme-child',lambda r:sub(at(r,'extraClrSchemeLst'),ns(r)+'clrMap'))
    for val,valid in [(None,True),('',True),('rMissing',False),('rDmlPoster',False),('rWrong',False)]:
        def set_ref(root):
            node=at(root,'shape')
            if val is None:node.attrib.pop(link+'blip')
            else:node.set(link+'blip',val)
        case('layout','RR-009','image-'+str(val),set_ref,True,valid)
    return result

def plan():
    O.mkdir(parents=True,exist_ok=True)
    (O/'media').mkdir(exist_ok=True)
    for name in ('gauge-quicktime.mov','gauge-tone.wav','gauge-video.mp4'):
        shutil.copyfile(fixture/'media'/name,O/'media'/name)
    for family in 'ST':
        files,trees,link=native(family)
        paths={'slide':slide,'theme':theme[family],'layout':layout}
        for key,node in trees.items():expect_valid('E'+family,key,node);expect_valid('I'+family,key,node)
        cases=probes(family,trees,link)
        write(O/(family+'-probes.json'),cases)
        records=[]
        for index,(chart,dgm) in enumerate(zip(['allAtOnce','series','category','seriesEl','categoryEl'],
                                               ['allAtOnce','one','lvlOne','lvlAtOnce','one'])):
            variant=deepcopy(trees)
            at(variant['slide'],'subSp').set('spid',str(707+index%2))
            at(variant['slide'],'bldChart').set('bld',chart)
            at(variant['slide'],'bldDgm').set('bld',dgm)
            at(at(variant['theme'],'spDef'),'lnRef').set('idx',str(1+index%3))
            at(at(variant['theme'],'extraClrScheme'),'clrMap').set('accent1','accent'+str(index+1))
            for kind,path in paths.items():
                expect_valid('E'+family,kind,variant[kind]);expect_valid('I'+family,kind,variant[kind])
                files[path]=emit(variant[kind])
            name=family+str(index)
            path=O/(name+'.pptx')
            with ZipFile(path,'w',compression=ZIP_DEFLATED) as dest:
                for k,data in files.items():dest.writestr(k,data)
            records.append(dict(name=name,chart=chart,diagram=dgm,digest=digest(path.read_bytes())))
        write(O/(family+'.json'),dict(paths=paths,records=records,anchor=str(charts[family].relative_to(F)),
             sources={str(p.relative_to(F)):digest(p.read_bytes()) for p in [sources[family],charts[family]]}))
        print(family,len(records),len(cases))
if sys.argv[1]=='plan':plan()

def structure(node):
    return node.tag,sorted(node.attrib.items()),node.text,tuple(structure(c) for c in node)
def retrieve(parts,path,role,token=None):
    rows=x.fromstring(parts[rels(path)])
    links=[row for row in rows if row.get('Type').endswith('/'+role) and (token is None or row.get('Id')==token)]
    assert len(links)==1,(path,role,token)
    rel=links[0]
    if rel.get('TargetMode')=='External':return rel.get('Target')
    target=posixpath.normpath(posixpath.join(posixpath.dirname(path),rel.get('Target'))).lstrip('/')
    assert target in parts,target
    return target

def check(family,parts,page,counts,record):
    body=x.fromstring(parts[page])
    slideLayout=retrieve(parts,page,'slideLayout')
    master=retrieve(parts,slideLayout,'slideMaster')
    style=retrieve(parts,master,'theme')
    desired=retrieve(parts,page,'diagramLayout')
    themeNode=x.fromstring(parts[style])
    diagram=x.fromstring(parts[desired])
    uri='http://purl.oclc.org/ooxml/officeDocument/relationships' if family=='S' else 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    link='{'+uri+'}'
    for edition in 'EI':
        for key,node in [('slide',body),('theme',themeNode),('layout',diagram)]:
            expect_valid(edition+family,key,node)
            counts['checks']+=1
    assert at(body,'bldChart').get('bld')==record['chart']
    assert at(body,'bldDgm').get('bld')==record['diagram']
    assert at(body,'subSp').get('spid')==str(707+int(record['name'][-1])%2)
    target=at(diagram,'shape').get(link+'blip')
    assert target=='rId_Poster_影像'
    image=retrieve(parts,desired,'image',target)
    assert parts[image].startswith(b'\x89PNG')
    counts['layoutImages']+=1
    fields={name:structure(at(body,name)) for name in ['audioCd','wavAudioFile','audioFile','videoFile','quickTimeFile','bldDgm','bldChart','subSp']}
    for name,kind,file in [('audioFile','audio','gauge-tone.wav'),('videoFile','video','gauge-video.mp4'),
                           ('quickTimeFile','video','gauge-quicktime.mov')]:
        target=retrieve(parts,page,kind,at(body,name).get(link+'link'))
        assert (O/target).read_bytes()==(fixture/'media'/file).read_bytes()
        counts['linked']+=1
    sound=retrieve(parts,page,'audio',at(body,'wavAudioFile').get(link+'embed'))
    assert parts[sound]==(fixture/'media/gauge-tone.wav').read_bytes()
    counts['embedded']+=1
    for name in ['objectDefaults','extraClrSchemeLst']:fields[name]=structure(at(themeNode,name))
    fields['shape']=structure(at(diagram,'shape'))
    return (style,desired),fields

def verify():
    counts=Counter()
    result={}
    for family in 'ST':
        plan=read(O/(family+'.json'))
        source=contents(F/plan['anchor'])
        probes=read(O/(family+'-probes.json'))
        validation=read(O/(family+'-validation.json'))
        assert len(validation)==len(probes)+5
        for row,test in zip(validation,probes):
            assert row['hash']==digest(test['xml'].encode())
            assert len(row['results'])==2 and all(bool(r.get('xpath'))!=test['valid'] for r in row['results'])
            counts['valid' if test['valid'] else 'rejected']+=1
        for test in validation[-5:]:
            for edition in 'EI':
                assert schema(edition+family,'theme').validate(x.fromstring(test['xml'].encode()))==test['valid']
            counts['valid' if test['valid'] else 'rejected']+=1
        for record in plan['records']:
            file=O/(record['name']+'.pptx')
            assert record['digest']==digest(file.read_bytes())
            parts=contents(file)
            original,reference=check(family,parts,slide,counts,record)
            run=read(O/(record['name']+'-result.json'))
            assert len(run['writes'])==4
            for row in run['writes']:
                file=O/row['file']
                assert digest(file.read_bytes())==row['sha256']
                saved=contents(file)
                paths,current=check(family,saved,row['slide'],counts,record)
                assert reference==current,(file.name,[k for k in reference if reference[k]!=current[k]])
                if '-import-' in row['file']:
                    assert all(a!=b for a,b in zip(original,paths))
                    assert row['slide']!=slide
                    for k in [slide,layout,theme[family]]:
                        if k in source:assert saved[k]==source[k]
                    counts['import']+=1
                else:
                    assert set(parts)==set(saved)
                    assert [k for k in parts if parts[k]!=saved[k]]==[slide]
                    counts['neighbor']+=1
                row['theme'],row['layout']=paths
            record['edits']=run
        result[family]=dict(plan=plan,validation=validation)
    result['ncname']=read(O/'ncname.json')
    result['legacy']=read(O/'legacy-token.json')
    assert len(result['legacy'])==2
    for row in result['legacy']:
        for file in row['neighbor']+row['imported']:
            path=O/file['file']
            assert digest(path.read_bytes())==file['sha256']
            parts=contents(path)
            root=x.fromstring(parts[file['slide']])
            for edition in 'EI':expect_valid(edition+'T','slide',root)
            owner=retrieve(parts,file['slide'],'vmlDrawing')
            assert at(root,'subSp').get('spid')==row['id']
            assert any(shape.get('id')==row['id'] for shape in x.fromstring(parts[owner]).iter('{*}shape'))
            counts['legacySubshapes']+=1
    result['counts']=counts
    write(O/'standard-shared-owners.json',result)
    print(counts)

if sys.argv[1]=='verify':verify()
