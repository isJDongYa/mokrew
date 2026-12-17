#!/usr/bin/env python3
"""Verify nested DrawingML payloads against active declarations, not tag-name matches."""
from collections import Counter,defaultdict
from copy import deepcopy
from importlib.util import spec_from_file_location,module_from_spec
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
import sys
from lxml import etree as X

spec=spec_from_file_location('drawings',Path(__file__).with_name('check-pptx-drawing-declarations.py'))
drawing=module_from_spec(spec)
spec.loader.exec_module(drawing)
shared=drawing.shared
PART=drawing.PART
read,write,digest=shared.read,shared.write,shared.digest
sources=drawing.sources
keys=['IP-001','IP-002','IP-003','LC-001']
keys+=['DG-%03d'%i for i in (94,*range(112,124),195,196,254,256,264,266,275,276,277,278,281,282)]
keys+=['DS-%03d'%i for i in (*range(11,15),*range(50,54),*range(84,88))]
outer={'DG-275':'CT_TableBackgroundStyle','DG-277':'CT_TableBackgroundStyle','DG-278':'CT_TableStyleTextStyle'}


def payload_slide(root,variant):
    p='{'+root.nsmap['p']+'}'
    a='{'+root.nsmap['a']+'}'
    r='{'+root.nsmap['r']+'}'
    pic=a.replace('/main}','/picture}')
    lc=a.replace('/main}','/lockedCanvas}')
    ds=a.replace('/main}','/diagram}')
    tree=root.find(p+'cSld/'+p+'spTree')
    tree[:]=list(tree)[:2]
    def pair(base,v):
        version='New' if v else 'Prior'
        def frame(offset,ns):
            obj=X.SubElement(tree,p+'graphicFrame')
            props=X.SubElement(obj,p+'nvGraphicFramePr')
            X.SubElement(props,p+'cNvPr',id=str(base+offset),name=version+' '+str(base+offset))
            X.SubElement(props,p+'cNvGraphicFramePr')
            X.SubElement(props,p+'nvPr')
            pos=X.SubElement(obj,p+'xfrm')
            X.SubElement(pos,a+'off',x=str(1400000*(offset%6)),y=str(900000*(offset//6)))
            X.SubElement(pos,a+'ext',cx='1200000',cy='850000')
            graphic=X.SubElement(obj,a+'graphic')
            return X.SubElement(graphic,a+'graphicData',uri=ns[1:-1])
        def identity(node,prefix,role,id_):
            block=X.SubElement(node,prefix+'nv'+role+'Pr')
            X.SubElement(block,prefix+'cNvPr',id=str(base+id_),name=version+' '+role)
            X.SubElement(block,prefix+'cNv'+role+'Pr')
        def image(node,ns,id_):
            identity(node,ns,'Pic',id_)
            fill=X.SubElement(node,ns+'blipFill')
            X.SubElement(fill,a+'blip',{r+'embed':'rIdPicture'})
            X.SubElement(node,ns+'spPr')
        image(X.SubElement(frame(0,pic),pic+'pic'),pic,50)
        group=X.SubElement(frame(1,lc),lc+'lockedCanvas')
        identity(group,a,'GrpSp',51)
        X.SubElement(group,a+'grpSpPr')
        shape=X.SubElement(group,a+'sp')
        identity(shape,a,'Sp',52)
        X.SubElement(shape,a+'spPr')
        text=X.SubElement(shape,a+'txSp')
        body=X.SubElement(text,a+'txBody')
        X.SubElement(body,a+'bodyPr')
        X.SubElement(X.SubElement(X.SubElement(body,a+'p'),a+'r'),a+'t').text=version+' label'
        X.SubElement(text,a+('useSpRect' if v else 'xfrm'))
        connector=X.SubElement(group,a+'cxnSp')
        identity(connector,a,'CxnSp',53)
        X.SubElement(connector,a+'spPr')
        image(X.SubElement(group,a+'pic'),a,54)
        sub=X.SubElement(group,a+'graphicFrame')
        identity(sub,a,'GraphicFrame',55)
        inner=X.SubElement(X.SubElement(sub,a+'graphic'),a+'graphicData',uri=pic[1:-1])
        image(X.SubElement(inner,pic+'pic'),pic,56)
        X.SubElement(sub,a+'xfrm')
        X.SubElement(frame(2,a),a+'blip',{r+'embed':'rIdPicture','cstate':'print' if v else 'screen'})
        X.SubElement(frame(3,a),a+('themeManager' if v else 'themeOverride'))
        for index,kind in enumerate(('colorsDefHdr','layoutDefHdr','styleDefHdr')):
            def header(parent,seq):
                node=X.SubElement(parent,ds+kind,uniqueId='urn:layout:'+version+str(base+seq),resId=str(v))
                X.SubElement(node,ds+'title',val=version)
                X.SubElement(node,ds+'desc',val='Diagram '+version)
            header(frame(4+2*index,ds),index)
            listing=X.SubElement(frame(5+2*index,ds),ds+kind+'Lst')
            header(listing,index+10)
        table=X.SubElement(frame(10,a.replace('/main}','/table}')),a+'tbl')
        attrs=X.SubElement(table,a+'tblPr')
        style=X.SubElement(attrs,a+'tableStyle',styleId='{565889F6-A11B-4E8E-AC58-5B84053202F1}',styleName=version)
        bg=X.SubElement(style,a+'tblBg')
        if v:
            X.SubElement(X.SubElement(X.SubElement(bg,a+'fill'),a+'solidFill'),a+'schemeClr',val='accent5')
            X.SubElement(X.SubElement(X.SubElement(bg,a+'effect'),a+'effectLst'),a+'blur',rad='300')
        else:
            X.SubElement(bg,a+'fillRef',idx='1')
            X.SubElement(bg,a+'effectRef',idx='1')
        whole=X.SubElement(style,a+'wholeTbl')
        font=X.SubElement(whole,a+'tcTxStyle')
        X.SubElement(font,a+'fontRef',idx='major' if v else 'minor')
        border=X.SubElement(X.SubElement(whole,a+'tcStyle'),a+'tcBdr')
        side=X.SubElement(border,a+'left')
        if v:
            X.SubElement(side,a+'ln',w='12700')
        else:X.SubElement(side,a+'lnRef',idx='1')
        X.SubElement(X.SubElement(table,a+'tblGrid'),a+'gridCol',w='1200000')
        name='label-'+version+str(base)
        for row in (0,1):
            cell=X.SubElement(X.SubElement(table,a+'tr',h='400000'),a+'tc',id=name+('' if row==0 else '-data'))
            body=X.SubElement(cell,a+'txBody')
            X.SubElement(body,a+'bodyPr')
            X.SubElement(X.SubElement(X.SubElement(body,a+'p'),a+'r'),a+'t').text=version+str(row)
            if row:
                headers=X.SubElement(X.SubElement(cell,a+'tcPr'),a+'headers')
                X.SubElement(headers,a+'header').text=name
    pair(700,variant)
    pair(800,1)
    previous=root.find(p+'clrMapOvr')
    if previous is not None:root.remove(previous)
    mapping=X.Element(p+'clrMapOvr')
    root.insert(1,mapping)
    if variant:X.SubElement(mapping,a+'masterClrMapping')
    else:
        attrs={'bg1':'lt1','tx1':'dk1','bg2':'lt2','tx2':'dk2','hlink':'hlink','folHlink':'folHlink'}
        attrs.update({'accent'+str(i):'accent'+str(i) for i in range(1,7)})
        X.SubElement(mapping,a+'overrideClrMapping',attrs)
    return root


def hosts(model,root):
    active=defaultdict(list)
    def bind(node,owner,kind,name,attr):
        if kind in ('element','complexType') and name:
            active[name].append((node,owner))
    errors=shared.walk_typed(model,root,bind)
    assert not errors,str(errors[0])[:240]
    return active


def shape_id(node):
    frame=next((a for a in node.iterancestors() if drawing.tag(a)=='graphicFrame' and drawing.tag(a.getparent())=='spTree'),None)
    return int(frame.find('.//{*}cNvPr').get('id')) if frame is not None else None


def select(key,index,active,family):
    record=index[key]
    uri=record['model'][family]['target']
    name=outer.get(key) or record['name']
    entries=active['{'+uri+'}'+name]
    if key=='DG-254':
        entries=[(item,owner) for item,owner in entries if drawing.tag(item)=='masterClrMapping']
    if key=='DG-094':
        entries=[(item,owner) for item,owner in entries if shape_id(item)==700]
    if key.startswith('DS-') and record['model'][family]['tag']=='element':
        entries=[(item,owner) for item,owner in entries if drawing.tag(item.getparent())=='graphicData']
    assert entries,key
    return entries[0]


def plan(assets,schemas,fixtures,out):
    out.mkdir(parents=True,exist_ok=True)
    annexes=shared.Annexes(schemas)
    index=read(assets/'规范条款与值域.json')
    docs={d['id']:d for d in read(assets/'源包与编译.json')['records']}
    for sample,family in sources.items():
        record=docs[sample]
        source=fixtures/record['name']
        assert digest(source.read_bytes())==record['hash']
        with ZipFile(source) as pkg:
            roots=[payload_slide(X.fromstring(pkg.read(PART)),v) for v in (0,1)]
            uri=X.QName(roots[1]).namespace
            validators=[annexes.validator(x+family,uri) for x in ('E','I')]
            for root in roots:
                for validator in validators:validator.assertValid(root)
            model=annexes.model('E'+family,uri)
            control,active=[hosts(model,root) for root in roots]
            probes={}
            checks=[]
            for key in keys:
                node,carrier=select(key,index,active,family)
                record_model=index[key]['model'][family]
                if key in outer:
                    def contains(part):
                        return isinstance(part,shared.xmlschema.validators.XsdGroup) and (
                            part.local_name==index[key]['name'] or any(contains(x) for x in part))
                    assert contains(carrier.content)
                is_global=record_model['tag']=='element'
                tag=carrier.name+('/'+key if is_global else '')
                if tag not in probes:
                    observations=drawing.params(node,carrier,validators,roots[1],is_global,key.startswith('DS-') or key=='DG-264')
                    assert all(any(row['valid'][i] for row in observations) for i in (0,1))
                    probes[tag]=observations
                original=None
                if key not in ('DG-112','DG-195','DG-254','DG-264'):
                    original,_=select(key,index,control,family)
                    assert drawing.identity(node)!=drawing.identity(original),key
                checks.append(dict(id=key,carrier=tag,path='/'.join([drawing.tag(x) for x in reversed(list(node.iterancestors()))]+[drawing.tag(node)]),
                     anchor=shape_id(node),route=shared.position(node),new=drawing.identity(node),
                     old=drawing.identity(original) if original is not None else None))
            donors=[]
            for variant,root in enumerate(roots):
                file=sample+'-'+str(variant)+'.pptx'
                with ZipFile(out/file,'w',compression=ZIP_DEFLATED) as target:
                    for part in pkg.namelist():
                        target.writestr(part,X.tostring(root,encoding='UTF-8',xml_declaration=True) if part==PART else pkg.read(part))
                donors.append(dict(file=file,sha256=digest((out/file).read_bytes())))
            write(out/(sample+'-plan.json'),dict(id=sample,family=family,name=record['name'],original=record['hash'],part=PART,
                donors=donors,checks=checks,graphic=True))
            write(out/(sample+'-probes.json'),probes)
            print(sample,len(checks),sum(len(x) for x in probes.values()))


def verify(assets,schemas,fixtures,out):
    annexes=shared.Annexes(schemas)
    index=read(assets/'规范条款与值域.json')
    counts=Counter()
    accepted=defaultdict(dict)
    records=[]
    for sample,family in sources.items():
        plan=read(out/(sample+'-plan.json'))
        result=read(out/(sample+'-result.json'))
        probes=read(out/(sample+'-probes.json'))
        answers=read(out/(sample+'-results-schema.json'))
        original=fixtures/plan['name']
        assert digest(original.read_bytes())==plan['original']
        with ZipFile(original) as pkg:
            media=pkg.read('ppt/media/v004-owner-texture.png')
        roots=[]
        for item in plan['donors']:
            file=out/item['file']
            assert digest(file.read_bytes())==item['sha256']
            with ZipFile(file) as pkg:
                roots.append(X.fromstring(pkg.read(PART)))
        uri=X.QName(roots[1]).namespace
        validators=[annexes.validator(profile+family,uri) for profile in ('E','I')]
        model=annexes.model('E'+family,uri)
        assert set(answers)==set(probes)
        for carrier,tests in probes.items():
            assert len(tests)==len(answers[carrier])
            for test,measured in zip(tests,answers[carrier]):
                assert digest(test['xml'].encode())==measured['hash']
                assert [not path for path in measured['diagnostics']]==test['valid']
                for profile,valid in zip(('E','I'),test['valid']):
                    counts[profile+('-valid' if valid else '-invalid')]+=1
                counts['different-expectations']+=int(test['valid'][0]!=test['valid'][1])
        for entry in plan['checks']:
            assert entry['carrier'] in answers
            accepted[entry['id']][family]={'source':sample,**{k:v for k,v in entry.items() if k!='id'}}
        assert [r['skipped'] for r in result['reports']]==[0,13,0,14]
        assert [r['status'] for r in result['unknown']]==['undeclared','skipped']
        for mode in ('adjacent','imports'):
            assert len(result[mode])==2
            for record in result[mode]:
                path=out/record['file']
                assert digest(path.read_bytes())==record['sha256']
                assert [target['variant'] for target in record['targets']]==([1] if mode=='adjacent' else [0,1])
                counts['files']+=1
                with ZipFile(path) as pkg:
                    for target in record['targets']:
                        part=target['part']
                        drawing.ordinal(pkg,part)
                        node=X.fromstring(pkg.read(part))
                        expected=roots[target['variant']]
                        assert drawing.identity(node)==drawing.identity(expected)
                        for validator in validators:
                            validator.assertValid(node)
                            counts['output-xsd']+=1
                        counts['resource-links']+=drawing.check_links(pkg,part,node,media)
                        for tbl in node.findall('.//{*}tbl'):
                            ids={c.get('id') for c in tbl.findall('.//{*}tc')}
                            [header]=tbl.findall('.//{*}header')
                            assert header.text in ids
                            counts['cell-headers']+=1
                        if target['variant']==0:continue
                        active=hosts(model,node)
                        for entry in plan['checks']:
                            key=entry['id']
                            item,component=select(key,index,active,family)
                            assert shape_id(item)==entry['anchor']
                            assert shared.position(item)==entry['route']
                            assert drawing.identity(item)==entry['new']
                            assert entry['carrier'].split('}')[1].split('/')[0]==component.local_name
                            counts['bindings']+=1
        records.append(dict(id=sample,name=plan['name'],original=plan['original'],donors=plan['donors'],
                            probes=answers,**{k:v for k,v in result.items() if k!='id'}))
    assert sorted(accepted)==sorted(keys) and all(set(v)=={'S','T'} for v in accepted.values())
    assert counts['bindings']==8*len(keys) and counts['files']==8 and counts['resource-links']==96
    write(out/'standard-payload-declarations.json',dict(accepted=accepted,counts=counts,records=records))
    print(counts)


if __name__=='__main__':
    globals()[sys.argv[1]](*map(Path,sys.argv[2:]))
