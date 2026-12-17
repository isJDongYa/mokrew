"""PK-11. Build scoped thumbnail links and independently check actual serialized packages."""
from hashlib import sha256
from json import loads, dumps
from pathlib import Path
from sys import argv
from zipfile import ZipFile, ZIP_DEFLATED
from subprocess import check_output
from posixpath import dirname, basename, join, normpath, relpath
import re

from lxml import etree as xml

mode,source,lists,output,schemas=argv[1:]
fixtures,lists,output,schemas=map(Path,(source,lists,output,schemas))
output.mkdir(parents=True,exist_ok=True)
root='_rels/.rels'
types='[Content_Types].xml'
rel='http://schemas.openxmlformats.org/package/2006/relationships'
opc=rel+'/metadata/thumbnail'
strict='http://purl.oclc.org/ooxml/officeDocument/relationships/metadata/thumbnail'
models={name:xml.XMLSchema(xml.parse(schemas/'PK'/('opc-'+name+'.xsd'))) for name in ['relationships','contentTypes']}
sources=loads((lists/'assets/01/源包与编译.json').read_text())['records']

def read(file):
    with ZipFile(file) as package:
        return {name:package.read(name) for name in package.namelist() if not name.endswith('/')}

def sha(data):
    return sha256(data).hexdigest()

def relationships(part):
    return join(dirname(part),'_rels',basename(part)+'.rels')

def links(parts,part):
    return [node for node in xml.fromstring(parts[relationships(part)]) if node.get('Type') in (opc,strict)]

def slide(parts):
    ref=next(r for r in xml.fromstring(parts[root]) if r.get('Type').endswith('/officeDocument'))
    presentation=ref.get('Target').lstrip('/')
    active=xml.fromstring(parts[presentation]).find('{*}sldIdLst')[0]
    target=next(v for k,v in active.attrib.items() if k.endswith('}id'))
    link=next(node for node in xml.fromstring(parts[relationships(presentation)]) if node.get('Id')==target)
    return normpath(join(dirname(presentation),link.get('Target'))).lstrip('/')

def write(name,data):
    path=output/(name+'.pptx')
    with ZipFile(path,'w',compression=ZIP_DEFLATED) as package:
        for part,content in data.items():
            package.writestr(part,content)
    return path

def plan(row):
    file=fixtures/row['name']
    assert sha(file.read_bytes())==row['hash']
    original=read(file)
    tag=row['id']
    (output/(tag+'.pptx')).write_bytes(file.read_bytes())
    plan=[dict(tag=tag,base=tag)]
    if tag not in ('P022','P171'):
        return plan
    slide_path=slide(original)
    owner=relationships(slide_path)
    thumbnail=links(original,'')[0]
    image=thumbnail.get('Target').lstrip('/')
    role=thumbnail.get('Type')
    root_id=thumbnail.get('Id')
    for suffix,error in [('root-part',None),('part-only',None),('orphan',None),('duplicate','thumbnail-duplicate'),
                         ('external','thumbnail-external'),('missing','missing-target'),('wrong-type','thumbnail-type'),
                         ('wrong-bytes','thumbnail-signature'),('outgoing','thumbnail-outgoing')]:
        data=original.copy()
        doc=xml.fromstring(data[root])
        ref=next(node for node in doc if node.get('Id')==root_id)
        if suffix in ('root-part','part-only'):
            page=xml.fromstring(data[owner])
            xml.SubElement(page,'{'+rel+'}Relationship',Id='thumbnailOfThisSlide',Type=role,Target=relpath(image,dirname(slide_path)))
            data[owner]=xml.tostring(page)
        if suffix in ('part-only','orphan'):
            doc.remove(ref)
        if suffix=='duplicate':
            xml.SubElement(doc,'{'+rel+'}Relationship',Id='secondRootPreview',Type=role,Target='/'+image)
        if suffix=='external':
            ref.set('Target','https://example.invalid/never-fetched.jpg')
            ref.set('TargetMode','External')
        if suffix=='missing':
            ref.set('Target','/docProps/nonexistent-preview.png')
        if suffix=='wrong-type':
            ref.set('Target','/docProps/core.xml')
        if suffix=='wrong-bytes':
            data[image]=b'not-an-image'
        if suffix=='outgoing':
            new=xml.Element('{'+rel+'}Relationships',nsmap={None:rel})
            xml.SubElement(new,'{'+rel+'}Relationship',Id='rData',Type=role.rsplit('/metadata/',1)[0]+'/metadata/core-properties',
                           Target='/docProps/core.xml')
            data[relationships(image)]=xml.tostring(new)
        data[root]=xml.tostring(doc)
        name=tag+'-'+suffix
        write(name,data)
        plan.append(dict(tag=name,base=tag,error=error))
    return plan

if mode=='plan':
    rows=[record for row in sources if row['id'] in ('P001','P022','P052','P171') for record in plan(row)]
    (output/'plan.json').write_text(dumps(rows))
    print(len(rows),'cases')
    raise SystemExit

results=[]
for row in loads((output/'plan.json').read_text()):
    tag=row['tag']
    report=loads((output/(tag+'.json')).read_text())
    data=read(output/(tag+'.pptx'))
    assert sha((output/(tag+'.pptx')).read_bytes())==report['sha256']
    if not row.get('error'):
        initial=slide(data)
        targets={}
        for part in ('',initial):
            for link in links(data,part):
                dest=normpath(join(dirname(part),link.get('Target'))).lstrip('/')
                assert dest in data and link.get('TargetMode','Internal')=='Internal'
                assert len(links(data,part))==1
                image=data[dest]
                temp=output/basename(dest)
                temp.write_bytes(image)
                detail=check_output(['sips','-g','format','-g','pixelWidth','-g','pixelHeight',str(temp)],text=True)
                mime='image/'+re.search(r'format: (\w+)',detail)[1]
                manifest=xml.fromstring(data[types])
                assert any(item.get('ContentType')==mime and
                     (item.get('PartName')=='/'+dest or item.get('Extension')==dest.rsplit('.',1)[1]) for item in manifest)
                width,height=[int(re.search(r'pixel'+key+r': (\d+)',detail)[1]) for key in ['Width','Height']]
                assert min(width,height)>0
                targets[part or '/']=dict(path=dest,kind=link.get('Type'),id=link.get('Id'),sha256=sha(image),mime=mime,width=width,height=height)
        assert len(targets)==report['packageLinks']+report['partLinks']
        report['targets']=targets
        assert len(report['saved'])==2
        for saved in report['saved']:
            path=output/(saved['file']+'.pptx')
            assert sha(path.read_bytes())==saved['sha256']
            after=read(path)
            assert slide(after)==saved['cover']!=initial
            assert after[root]==data[root]
            models['relationships'].assertValid(xml.fromstring(after[root]))
            models['contentTypes'].assertValid(xml.fromstring(after[types]))
            for part in ('',initial):
                assert [dict(r.attrib) for r in links(data,part)]==[dict(r.attrib) for r in links(after,part)]
            for ref in targets.values():
                assert sha(after[ref['path']])==ref['sha256']
            for part in data:
                if part.startswith('docProps/') and 'thumbnail' in part:
                    assert data[part]==after[part]
    results.append(report)
print('Verified',len(results),'cases',sum(len(row['saved']) for row in results),'saved files')
(output/'standard-package-thumbnails.json').write_text(dumps(results,ensure_ascii=False)+'\n')
