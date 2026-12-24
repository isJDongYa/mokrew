# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Build two controlled custom-data imports and independently validate their saved ownership."""
from collections import Counter
from copy import deepcopy
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
from posixpath import dirname, join, normpath
from zipfile import ZIP_DEFLATED, ZipFile
import sys
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

mode, folder, installed, alternate = sys.argv[1:]
assert mode in ('plan', 'verify')
out = Path(folder)
schema_files = {'CX':'shared-customXmlDataProperties.xsd','CS':'shared-customXmlSchemaProperties.xsd','AC':'shared-additionalCharacteristics.xsd'}
def read(path):
    with ZipFile(path) as z:
        return {name:z.read(name) for name in z.namelist()}

def write(name, entries):
    with ZipFile(out/name,'w',ZIP_DEFLATED) as z:
        for path in sorted(entries):
            z.writestr(path,entries[path])

def relations(part):
    return join(dirname(part),'_rels',part.split('/')[-1]+'.rels')

def target(source, link):
    return normpath(join(dirname(source),link.get('Target'))).lstrip('/')

def setxml(entries, path, node):
    entries[path] = xml.tostring(node, encoding='UTF-8', xml_declaration=True)

def build(tag, original, family, validators):
    entries = read(original)
    roots = {xml.QName(xml.fromstring(content)).localname:path for path,content in entries.items()
             if path.startswith('customXml/') and path.endswith('.xml')}
    hosts = {'CX': roots['datastoreItem'], 'CS':roots['schemaLibrary'], 'AC':roots['additionalCharacteristics']}
    library = xml.fromstring(entries[hosts['CS']])
    old = library[0]
    ns = xml.QName(old).namespace
    links = [join(dirname(hosts['CS']),old.get('{'+ns+'}'+key)) for key in ['manifestLocation','schemaLocation']]
    store = next(part for part in entries if part.startswith('customXml/') and relations(part) in entries)
    dependencies = [store, hosts['AC'],hosts['CS'],roots['Sources'],*links]
    assert all(name in entries for name in dependencies)
    slide = 'ppt/slides/slide1.xml'
    p = xml.QName(xml.fromstring(entries[slide])).namespace
    r = 'http://purl.oclc.org/ooxml/officeDocument/relationships' if family=='S' else 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    for index in [1,2]:
        file = 'ppt/slides/slide%d.xml'%index
        rel = relations(file)
        doc = xml.fromstring(entries[file])
        owner = doc.find('{*}cSld')
        data = owner.find('{*}custDataLst')
        if data is None:
            data = xml.Element('{'+p+'}custDataLst')
            owner.insert(owner.index(owner.find('{*}spTree'))+1,data)
        rels = xml.fromstring(entries[rel])
        for i,part in enumerate(dependencies):
            alias = 'rAuxiliary%d'%i
            xml.SubElement(rels,rels[0].tag,Id=alias,Type=r+'/customXml',Target='../../'+part)
            node = xml.Element('{'+p+'}custData')
            node.set('{'+r+'}id',alias)
            data.insert(i,node)
        setxml(entries,file,doc)
        setxml(entries,rel,rels)
    xml.SubElement(library,old.tag)
    remote = xml.SubElement(library,old.tag)
    remote.set('{'+ns+'}uri','urn:metadata')
    remote.set('{'+ns+'}schemaLocation','https://example.invalid/data.xsd')
    setxml(entries,hosts['CS'],library)
    characteristics = xml.fromstring(entries[hosts['AC']])
    for i,op in enumerate(['le','gt','lt','eq']):
        xml.SubElement(characteristics,characteristics[0].tag,name='metric%d'%i,relation=op,val=str(i))
    setxml(entries,hosts['AC'],characteristics)
    data = xml.fromstring(entries[hosts['CX']])
    ds = xml.QName(data).namespace
    xml.SubElement(data[0],data[0][0].tag,{'{'+ds+'}uri':'urn:metadata'})
    setxml(entries,hosts['CX'],data)
    write(tag+'-source.pptx',entries)
    prior = data.get('{'+ds+'}itemID')
    destination = read(original)
    data = xml.fromstring(destination[hosts['CX']])
    data.set('{'+ds+'}itemID','{ACDC2201-AABB-CCDD-F099-CCCC00112A31}')
    setxml(destination,hosts['CX'],data)
    write(tag+'-target.pptx',destination)
    record = dict(tag=tag,family=family,sha256=sha256(original.read_bytes()).hexdigest(),source=original.name,hosts=hosts,dependencies=dependencies,itemId=prior)
    probes=[]
    def probe(key,label,change,valid=False,owner=None):
        group = key[:2]
        element = xml.fromstring(entries[hosts[group]])
        change(element)
        for validator in validators[group]:
            assert validator.validate(element)==(valid or bool(owner)), (key,label,validator.error_log)
        probes.append(dict(id=key,label=label,valid=valid,part=owner or hosts[group],xml=xml.tostring(element,encoding='unicode')))
    def strip(doc):
        for child in list(doc):
            doc.remove(child)
    def common(group,key,body):
        probe(group+'-'+body,'none',strip,True)
        probe(group+'-'+body,'unexpected-child',lambda d:xml.SubElement(d,'extra'))
        probe(group+'-'+key,'valid',lambda d:None,True)
        probe(group+'-'+key,'unknown-attribute',lambda d:d.set('unknown','1'))
        probe(group+'-'+key,'wrong-namespace',lambda d:setattr(d,'tag','{'+xml.QName(d).namespace+'}other'))
        probe(group+'-'+key,'wrong-host',lambda d:None,owner='docProps/app.xml')
    common('CX','004','003')
    common('CS','003','002')
    common('AC','004','001')
    probe('CX-003','missing-id',lambda d:d.attrib.clear())
    probe('CX-003','bad-id',lambda d:d.set('{'+ds+'}itemID','42'))
    probe('CX-003','duplicate',lambda d:d.append(deepcopy(d[0])))
    probe('CX-002','no-ref',lambda d:strip(d[0]),True)
    probe('CX-002','multiple',lambda d:None,True)
    probe('CX-002','unexpected',lambda d:xml.SubElement(d[0],'extra'))
    probe('CX-001','present',lambda d:None,True)
    probe('CX-001','required',lambda d:d[0][0].attrib.clear())
    probe('CX-001','unqualified',lambda d:d[0][0].set('uri','x'))
    probe('CX-001','children',lambda d:xml.SubElement(d[0][0],'extra'))
    for attr in ['uri','manifestLocation','schemaLocation','schemaLanguage']:
        probe('CS-001','without-'+attr,lambda d:d[0].attrib.pop('{'+ns+'}'+attr),True)
        probe('CS-001','unqualified-'+attr,lambda d:d[0].set(attr,'x'))
    probe('CS-001','child',lambda d:xml.SubElement(d[0],'extra'))
    probe('AC-002','present',lambda d:None,True)
    for attr in ['name','relation','val','vocabulary']:
        probe('AC-002','without-'+attr,lambda d:d[0].attrib.pop(attr),attr=='vocabulary')
    probe('AC-002','child',lambda d:xml.SubElement(d[0],'extra'))
    for op in ['ge','le','gt','lt','eq','ne','GT','']:
        probe('AC-003',op,lambda d:d[0].set('relation',op),op in ['ge','le','gt','lt','eq'])
    (out/(tag+'-plan.json')).write_text(dumps(dict(metadata=record,probes=probes)))
    print(tag,len(probes))

full = {}
for tag, family in [('P222','S'), ('P223','T')]:
    schemas = Schemas(Path(installed), Path(alternate), family)
    validators = {key:[schemas.compile(edition,file)[1] for edition in 'EI'] for key,file in schema_files.items()}
    if mode=='plan':
        build(tag,out/(tag+'-conflict.pptx'),family,validators)
        continue
    report = loads((out/(tag+'-trace.json')).read_text())
    tested = loads((out/(tag+'-checked.json')).read_text())
    assert len(tested)==51
    counts = Counter()
    for row in tested:
        assert len(row['checks'])==2
        assert all((item['issues']==0)==row['valid'] for item in row['checks'])
        counts['accepted' if row['valid'] else 'rejected']+=2
    seed=read(out/(tag+'-source.pptx'))
    baseline=read(out/(tag+'-target.pptx'))
    paths=report['metadata']['hosts']
    roles={key:xml.QName(xml.fromstring(seed[path])).namespace for key,path in paths.items()}
    assert len(report['trace']) == 14
    for row in report['trace']:
        file=out/(row['name']+'.pptx')
        assert sha256(file.read_bytes()).hexdigest()==row['sha256']
        parts=read(file)
        counts['files']+=1
        assert all(parts[path]==content for path,content in baseline.items() if path.startswith('customXml/'))
        slides=[]
        for path,content in parts.items():
            if not path.startswith('ppt/slides/') or '/_rels/' in path or not path.endswith('.xml'):
                continue
            doc=xml.fromstring(content)
            rels=xml.fromstring(parts[relations(path)])
            refs={r.get('Id'):target(path,r) for r in rels if r.get('Type').endswith('/customXml')}
            auxiliary=[next(iter(node.attrib.values())) for node in doc.findall('{*}cSld/{*}custDataLst/{*}custData')]
            selected=[refs[key] for key in auxiliary if key.startswith('rAuxiliary')]
            if selected:
                assert len(selected)==len(set(selected))==6 and all(name in parts for name in selected)
                slides.append(selected)
                counts['slide-targets']+=len(selected)
        assert len(slides)==row['owners']
        extra=[path for path in parts if path.startswith('customXml/') and '-import' in path]
        if not slides:
            assert not extra
            assert not any('/customXml/' in item.get('PartName','') and '-import' in item.get('PartName','')
                           for item in xml.fromstring(parts['[Content_Types].xml']))
            continue
        assert all(links==slides[0] for links in slides)
        store,ac,cs,sources,manifest,definition=slides[0]
        for i,entry in enumerate(slides[0]):
            if i not in [1,2]:
                assert parts[entry]==seed[report['metadata']['dependencies'][i]]
                counts['preserved']+=1
        [link]=[link for link in xml.fromstring(parts[relations(store)]) if link.get('Type').endswith('/customXmlProps')]
        props=target(store,link)
        assert props in extra and parts[props]!=parts[paths['CX']]
        row['dataStore']=dict(data=store,properties=props,library=cs,characteristics=ac,bibliography=sources)
        documented={group:xml.fromstring(parts[file]) for group,file in [('CX',props),('AC',ac),('CS',cs)]}
        for group,element in documented.items():
            for schema in validators[group]:
                schema.assertValid(element)
                counts['xsd']+=1
        data,metrics,library=[documented[key] for key in ['CX','AC','CS']]
        changed=row['metadataEdited']
        assert data.get('{'+roles['CX']+'}itemID')==report['metadata']['itemId']
        assert data[0][1].get('{'+roles['CX']+'}uri')==('urn:after&two' if changed else 'urn:metadata')
        assert [node.get('relation') for node in metrics]==(['le','gt','lt','eq','ge'] if changed else ['ge','le','gt','lt','eq'])
        assert library[1].get('{'+roles['CS']+'}uri','')==('urn:local' if changed else '')
        assert library[2].get('{'+roles['CS']+'}uri')==('urn:after&two' if changed else 'urn:metadata')
        assert library[2].get('{'+roles['CS']+'}schemaLocation')=='https://example.invalid/data.xsd'
        for attr,expected in [('manifestLocation',manifest),('schemaLocation',definition)]:
            assert normpath(join(dirname(cs),library[0].get('{'+roles['CS']+'}'+attr)))==expected
            counts['library-targets']+=1
    report.update(counts=counts,probes=tested)
    report['archives'] = schemas.archives
    full[tag]=report
    print(tag,counts)
if mode=='verify':
    (out/'standard-custom-xml.json').write_text(dumps(full,ensure_ascii=False)+'\n')
