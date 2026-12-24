# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Distinguish typed foreign payloads from global declarations lacking a PPTX binding."""
from collections import Counter
from copy import deepcopy
from functools import lru_cache
from hashlib import sha256
import json,sys
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from lxml import etree as x

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

F,O,installed,alternate=map(Path,sys.argv[2:])
schemas={family:Schemas(installed,alternate,family) for family in 'ST'}
O.mkdir(parents=True,exist_ok=True)
slide='ppt/slides/slide1.xml'
vml='ppt/drawings/legacyIndicator1.vml'
wp='dml-wordprocessingDrawing.xsd'
dml='dml-main.xsd'
vo='vml-officeDrawing.xsd'
xs='{http://www.w3.org/2001/XMLSchema}'
A14='http://schemas.microsoft.com/office/drawing/2010/main'
office='{urn:schemas-microsoft-com:office:office}'
V='{urn:schemas-microsoft-com:vml}'
digest=lambda b:sha256(b).hexdigest()
read=lambda f:json.loads(f.read_text())
write=lambda f,d:f.write_text(json.dumps(d,ensure_ascii=False)+'\n')
emit=lambda n:x.tostring(n,encoding='utf-8',xml_declaration=True)
at=lambda root,key:root.find('.//{*}'+key)
sub=x.SubElement

@lru_cache(None)
def validator(profile,file):
    return schemas[profile[1]].compile(profile[0],file)[1]

def scan(profile):
    _,files=schemas[profile[1]].profiles[profile[0]]
    documents={name:x.fromstring(data) for name,data in files.items()}
    targets={'DG-226':(dml,'EG_TextGeometry'),'DG-261':(dml,'CT_ClipboardStyleSheet'),
        'DG-307':(dml,'ST_TextBulletSize')}
    if profile[1]=='T':targets.update({'DG-360':(dml,'ST_TextBulletSizeDecimal'),
        'VO-007':(vo,'wrapcoords'),'VO-112':(vo,'ST_CalloutPlacement')})
    checks={}
    for key,(file,name) in targets.items():
        root=documents[file];namespace=root.get('targetNamespace')
        named=root.find('*[@name="'+name+'"]')
        assert named is not None
        found=[]
        for path,tree in documents.items():
            for elem in tree.iter():
                if not isinstance(elem.tag,str) or not elem.tag.startswith(xs):continue
                for field in ['base','ref','type','memberTypes','itemType','substitutionGroup']:
                    for attr in elem.get(field,'').split():
                        prefix,_,local=attr.rpartition(':')
                        if local==name and elem.nsmap.get(prefix or None)==namespace:
                            found.append((path,elem.getparent().get('name'),field))
        if key=='DG-360':assert found==[(dml,'ST_TextBulletSize','memberTypes')]
        else:assert not found,(profile,key,found)
        checks[key]=dict(type=name,namespace=namespace,file=file,kind=x.QName(named).localname,uses=found)
    assert documents[dml].find('*[@name="CT_TextBulletSizePercent"]/*[@name="val"]').get('type')=='ST_TextBulletSizePercent'
    if profile[1]=='T':
        assert documents[vo].find('*[@name="CT_Callout"]/*[@name="drop"]').get('type')=='ST_CalloutDrop'
        assert documents['vml-main.xsd'].find('.//{*}attribute[@name="wrapcoords"]').get('type')=='xsd:string'
    locks=documents[dml].find('*[@name="CT_NonVisualContentPartProperties"]')
    assert locks.find('*[@name="isComment"]').get('default')=='true'
    fields=documents[dml].find('*[@name="AG_Locking"]')
    attrs=[item.get('name') for item in fields if item.tag==xs+'attribute' and item.get('default')=='false']
    assert len(attrs)==10
    assert documents[wp].find('.//{*}element[@name="cNvContentPartPr"]').get('type')=='a:CT_NonVisualContentPartProperties'
    return dict(declarations=checks,locks=attrs,files={k:digest(files[k]) for k in sorted(documents)})

def plan():
    scopes={p:scan(p) for p in ['ET','IT','ES','IS']}
    files=[]
    def save(name,owner,valid,doc,kind,shape='2',payload=None):
        raw=emit(doc)
        for edition,ok in zip('EI',valid):
            profile=edition+family
            if owner==vml:
                passed=all(validator(profile,'vml-main.xsd' if x.QName(child).namespace==V[1:-1] else vo).validate(child) for child in doc)
            else:
                passed=validator(profile,'pml.xsd').validate(doc)
                if payload is not None:
                    group=at(doc,'wgp')
                    assert validator(profile,wp).validate(group)==payload,(name,profile,validator(profile,wp).error_log)
                    if edition=='I':passed=passed and payload
            assert passed==ok,(name,profile,str(validator(profile,'pml.xsd').error_log)[:250])
        path=O/(family+'-'+name+'.pptx')
        with ZipFile(path,'w',compression=ZIP_DEFLATED) as archive:
            for key,data in parts.items():archive.writestr(key,raw if key==owner else data)
        files.append(dict(name=path.stem,source=str(file.relative_to(F)),sourceHash=digest(file.read_bytes()),owner=owner,valid=valid,kind=kind,shape=shape,
            payload=payload,sha256=digest(path.read_bytes())))
    for family,tag in [('T','transitional'),('S','strict')]:
        file=F/('regressions/xsd-specialized-owners/pptx-v004-'+tag+'-specialized-drawing-owners.pptx')
        with ZipFile(file) as z:parts={k:z.read(k) for k in z.namelist()}
        root=x.fromstring(parts[slide])
        frame=at(root,'graphicFrame');shapeId=at(frame,'cNvPr').get('id')
        drawing=x.QName(at(frame,'graphic')).namespace
        a='{'+drawing+'}'
        # Only the bound native paragraph percentage field is tested here.
        for value in ['24%','25%','400%','401%','24999','25000','400000','400001']:
            doc=deepcopy(root)
            paragraph=at(at(doc,'sp'),'p')
            prev=paragraph.find(a+'pPr')
            if prev is not None:paragraph.remove(prev)
            pr=x.Element(a+'pPr');paragraph.insert(0,pr)
            sub(pr,a+'buSzPct',val=value);sub(pr,a+'buChar',char='•')
            save('bullet-'+value.replace('%','pct'),slide,[value in ['25%','400%']]*2,doc,'bullet')
        for name in ['custGeom','prstTxWarp','themeElements','clrMap']:
            doc=deepcopy(root)
            owner=at(doc,'bodyPr') if name=='custGeom' else at(doc,'spPr')
            sub(owner,a+name)
            save('misplaced-'+name,slide,[False,False],doc,'unbound')
        payload=at(frame,'graphicData')
        r=x.fromstring(schemas[family].profiles['E'][1][wp])
        uri=r.get('targetNamespace')
        relation=r.nsmap['r']
        group='{'+uri+'}'
        payload.clear();payload.set('uri',uri)
        p=sub(payload,group+'wgp',nsmap={'wp':uri,'a':drawing,'r':relation})
        sub(p,group+'cNvGrpSpPr');sub(p,group+'grpSpPr')
        for i in [0,1]:
            item=sub(p,group+'contentPart',{'{'+relation+'}id':'rContentLock'+str(i)})
            nonvisual=sub(item,group+'nvContentPartPr')
            sub(nonvisual,group+'cNvPr',id=str(950+i),name='Control '+str(i))
            properties=sub(nonvisual,group+'cNvContentPartPr')
            if not i:
                properties.set('isComment','false')
                locks=sub(properties,a+'cpLocks')
                for key in scopes['E'+family]['locks']:locks.set(key,'true')
                sub(locks,a+'extLst');sub(properties,a+'extLst')
        links='ppt/slides/_rels/slide1.xml.rels'
        relationships=x.fromstring(parts[links]);table=x.fromstring(parts['[Content_Types].xml'])
        for index in [0,1]:
            target='customXml/lock'+str(index)+'.xml'
            parts[target]=('<svg xmlns="http://www.w3.org/2000/svg"><title>Probe '+str(index)+'</title></svg>').encode()
            sub(relationships,'{'+x.QName(relationships).namespace+'}Relationship',Type=relation+'/customXml',
                Target='../../'+target,Id='rContentLock'+str(index))
            sub(table,'{'+x.QName(table).namespace+'}Override',PartName='/'+target,ContentType='application/xml')
        parts[links]=emit(relationships);parts['[Content_Types].xml']=emit(table)
        def probe(key,edit,valid=False):
            doc=deepcopy(root)
            node=at(doc,'cNvContentPartPr')
            edit(node,at(node,'cpLocks'))
            save('wp-'+key,slide,[False,valid],doc,'wgp',shapeId,valid)
        probe('all',lambda n,c:None,True)
        probe('empty',lambda n,c:n.clear(),True)
        probe('defaults',lambda n,c:c.clear(),True)
        probe('comment',lambda n,c:n.set('isComment','1'),True)
        probe('invalid-comment',lambda n,c:n.set('isComment','other'))
        probe('swap',lambda n,c:n.append(c))
        probe('duplicate-locks',lambda n,c:c.addnext(deepcopy(c)))
        probe('duplicate-ext',lambda n,c:sub(n,a+'extLst'))
        probe('duplicate-child',lambda n,c:sub(c,a+'extLst'))
        for field in scopes['E'+family]['locks']:
            probe(field,lambda n,c:c.set(field,'on'))
    family='T'
    file=F/'regressions/xsd-vml-office-math/pptx-v004-transitional-vml-equation-array-and-matrix.pptx'
    with ZipFile(file) as z:parts={k:z.read(k) for k in z.namelist()}
    for name,field,value,valid in [('bare','wrapcoords','0,0 0,200 200,200 200,0',True),('omit','',None,True),
        ('qualified',office+'wrapcoords','0,0 0,200',False),('id',office+'wrapcoords','rIdRaster',False)]:
        root=x.fromstring(parts[vml])
        if field:at(root,'shape').set(field,value)
        save('coords-'+name,vml,[valid]*2,root,'coords')
    write(O/'scope.json',dict(bindings=scopes,files=files))
    print(len(files))
if sys.argv[1]=='plan':plan()

def signature(node):
    return node.tag,sorted(node.attrib.items()),node.text,tuple(signature(child) for child in node)
def inspect(path,profile,owner,expected):
    with ZipFile(path) as archive:
        root=x.fromstring(archive.read(owner))
        group=at(root,'wgp')
        if group is not None:
            for tag in 'EI':
                assert validator(tag+profile,wp).validate(group)==expected
                assert validator(tag+profile,'pml.xsd').validate(root)==(tag=='I')
            rel=owner.rsplit('/',1)[0]+'/_rels/'+owner.rsplit('/',1)[1]+'.rels'
            refs={child.get('Id'):child for child in x.fromstring(archive.read(rel))}
            resources=[]
            for i,item in enumerate(group.findall('{*}contentPart')):
                import posixpath
                token=next(v for k,v in item.attrib.items() if k.endswith('}id'))
                reference=refs[token]
                assert reference.get('Type').endswith('/customXml') and reference.get('TargetMode','Internal')=='Internal'
                target=posixpath.normpath(posixpath.join(posixpath.dirname(owner),reference.get('Target'))).lstrip('/')
                text=archive.read(target)
                assert at(x.fromstring(text),'title').text=='Probe '+str(i)
                resources.append(digest(text))
            assert len(set(resources))==2
            return signature(group),resources
        if owner==vml:return signature(root)
        return signature(at(root,'buSzPct')) if at(root,'buSzPct') is not None else None

def verify():
    report=read(O/'scope.json')
    counts=Counter()
    for row in report['files']:
        assert digest((F/row['source']).read_bytes())==row['sourceHash']
        name=row['name']
        doc=O/(name+'.pptx')
        assert digest(doc.read_bytes())==row['sha256']
        details=read(O/(name+'.json'))
        assert [r['valid'] for r in details['checks']]==row['valid']
        original=inspect(doc,name[0],row['owner'],row['payload'])
        counts[row['kind']+'Inputs']+=1
        for entry in details['writes']:
            path=O/entry['file']
            assert digest(path.read_bytes())==entry['sha256']
            assert [r['valid'] for r in entry['checks']]==row['valid']
            assert inspect(path,name[0],entry.get('imported',row['owner']),row['payload'])==original
            if 'imported' in entry:
                counts['imports']+=1
                with ZipFile(path) as result,ZipFile(O/entry['anchor']) as start:
                    assert result.read(row['owner'])==start.read(row['owner'])
            counts[row['kind']+'Outputs']+=1
        row.update(details)
    assert counts['imports']==16
    report['counts']=counts
    write(O/'standard-shared-scope.json',report)
    print(counts)
if sys.argv[1]=='verify':verify()
