"""Compare affected parts and issue positions in the current parent-child pairs.
Relationship checks cover the Target anyURI constraint, not the entire OPC schema.
"""
from collections import Counter
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
from runpy import run_path
from sys import argv, path
from zipfile import ZipFile
import re

from lxml import etree as xml

path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

run, support, installed, alternate = map(Path,argv[1:])
report=loads((run/'parent-checks.json').read_text())
history=loads((support/'standard-regression-diagnostics.json').read_text())
earlier={r['path']:r for key in ['files','encrypted'] for r in history[key]}
independent=support/'standard-independent.py'
assert sha256(independent.read_bytes()).hexdigest()=='4d1af956af018f6d1218abbbb037ba330eba907c43e1ec244c860cd286a4c4ed'
project=run_path(str(independent))['project']
editions={'ecma-2016':'E','iso-2026':'I'}
profiles=Schemas(installed,alternate,'T')
parser=xml.XMLParser(resolve_entities=False,no_network=True,remove_comments=True,remove_pis=True)
known={'http://schemas.openxmlformats.org/markup-compatibility/2006','http://www.w3.org/XML/1998/namespace'}
for _,files in profiles.profiles.values():
    known.update(xml.fromstring(data, parser).get('targetNamespace') for data in files.values())
checks={(edition,model):profiles.compile(key,model+'.xsd')[1]
        for edition,key in editions.items() for model in ['pml','dml-chart']}
# Isolate the specific type under test using the XML Schema processor.
# This is the only relationship diagnostic present in the supplied catalog.
uri_check=xml.XMLSchema(xml.fromstring(b'''<x:schema xmlns:x="http://www.w3.org/2001/XMLSchema"
  targetNamespace="http://schemas.openxmlformats.org/package/2006/relationships" elementFormDefault="qualified">
  <x:element name="Relationships"><x:complexType><x:sequence>
    <x:element name="Relationship" minOccurs="0" maxOccurs="unbounded"><x:complexType>
      <x:attribute name="Target" type="x:anyURI" use="required"/>
      <x:anyAttribute processContents="skip"/>
    </x:complexType></x:element>
  </x:sequence></x:complexType></x:element>
</x:schema>''',parser))
def digest(data):
    return sha256(data).hexdigest()

def read(file):
    parts, pieces = {}, {}
    with ZipFile(file) as package:
        for path in package.namelist():
            if path.endswith('/'):
                continue
            piece = re.fullmatch(r'(.+)/\[(\d+)\](?:\.last)?\.piece',path)
            if piece:
                pieces.setdefault(piece[1],[]).append((int(piece[2]),package.read(path)))
            else:
                parts[path]=package.read(path)
        for path,blocks in pieces.items():
            parts[path]=b''.join(data for _,data in sorted(blocks))
    return parts

def describe(doc,error):
    path=error.path
    nodes=doc.xpath(path,namespaces={k:v for node in doc.iter() for k,v in node.nsmap.items() if k})
    assert len(nodes)==1,path
    node=nodes[0]
    name=xml.QName(node).localname
    detail=error.message
    shape=next((element.find('{*}nvSpPr/{*}cNvPr').get('id') for element in node.iterancestors()
                if xml.QName(element).localname=='sp'),None)
    claim = dict(xpath=path,reason=detail)
    if name=='Relationship':
        claim.update(id=node.get('Id'),target=node.get('Target'))
    elif name=='axId':
        claim.update(id=node.get('val'))
    elif name=='bodyPr':
        claim.update(shape=shape,spacing=node.get('spcFirstLastPara'))
    elif name=='t':
        claim.update(shape=shape,space=node.get('{http://www.w3.org/XML/1998/namespace}space'),
                     textSha256=digest(node.text.encode()))
    return claim


cache={}
def errors(parts,part,edition):
    if part not in parts:
        return []
    data=parts[part]
    key=edition,part,digest(data)
    if key not in cache:
        doc=xml.fromstring(data,parser)
        if part.endswith('.rels'):
            validator=uri_check
        else:
            [doc]=project(doc,known)
            model='dml-chart' if part.startswith('ppt/charts/') else 'pml'
            validator=checks[edition,model]
        validator.validate(doc)
        cache[key]=[describe(doc,err) for err in validator.error_log]
    return cache[key]

counts=Counter()

def compare(entry,historical,source,saved,count):
    assert digest(source.read_bytes())==entry['parent']
    before,after=read(source),read(saved)
    changed=sorted(part for part in set(before)|set(after) if before.get(part)!=after.get(part))
    assert changed==entry['changes']
    verified=[]
    for item in historical['independent']:
        part,edition=item['part'],item['edition']
        old=errors(before,part,edition)
        new=errors(after,part,edition)
        assert old==item['before'], (entry['path'],part,old[:1],item['before'][:1])
        assert new==item['after'], (entry['path'],part,new[:1],item['after'][:1])
        [diagnostic]=[d for d in entry['diagnostics'] if d['edition']==edition and d.get('part',part)==part]
        model='opc-relationships' if part.endswith('.rels') else 'document'
        previous=list(old)
        issues=[item for item in diagnostic['issues'] if item['part']==part]
        assert len(issues)==len(new),(entry['path'],part,len(issues),len(new))
        # Match each issue once, first by exact location and reason.
        pending=[]
        for err in new:
            if model=='opc-relationships':
                candidate=next(item for item in issues if item['relationshipId']==err['id'] and item['target']==err['target'])
                assert candidate['code']=='invalid-target-uri'
            else:
                candidate=next(item for item in issues if item['xpath']==err['xpath'] and item['detail']==err['reason'])
            issues.remove(candidate)
            index=next((i for i,item in enumerate(previous) if item['xpath']==err['xpath'] and item['reason']==err['reason']),None)
            if index is not None:
                assert candidate['origin']=='inherited'
                previous.pop(index)
                if count:
                    counts[edition+'-exact']+=1
            else:
                assert candidate['origin']=='introduced'
                pending.append(err)
        moved,new_errors=[],[]
        for err in pending:
            unchanged={k:v for k,v in err.items() if k!='xpath'}
            assert len(unchanged)>1
            equivalent=[item for item in previous if {k:v for k,v in item.items() if k!='xpath'}==unchanged]
            if equivalent:
                assert len(equivalent)==1
                original=equivalent[0]
                previous.remove(original)
                moved.append(dict(before=original['xpath'],after=err['xpath']))
                if count:
                    counts[edition+'-relocated']+=1
            else:
                new_errors.append(err)
                if count:
                    counts[edition+'-new']+=1
        if count and previous:
            counts[edition+'-removed']+=len(previous)
        actual=dict(part=part,edition=edition,before=old,after=new,
                    relocated=moved,introduced=new_errors,removed=previous)
        assert not issues
        assert actual==item, (entry['path'],part)
        verified.append(actual)
    return verified

results=[]
for entry in report['files']:
    expected=earlier[entry['path']]
    folder=run/entry['group']
    parent=folder/'parents'/(entry['parent']+'.pptx')
    if entry.get('opening'):
        parent=folder/entry['file']
    target=folder/'pptx-source-inspection' if entry['group']=='source-inspection' else folder
    saved=target/Path(entry['path']).name
    assert digest(saved.read_bytes())==entry['sha256']
    if entry.get('plain'):
        saved=folder/'parents'/(entry['plain']+'.pptx')
        assert digest(saved.read_bytes())==entry['plain']
    pairs=compare(entry,expected,parent,saved,'plain' not in entry)
    if 'prior' in entry:
        prior=entry['prior']
        original=folder/'parents'/(prior['parent']+'.pptx')
        pairs.extend(compare(prior,expected['prior'],original,parent,False))
    results.append(dict(path=entry['path'],checks=pairs))
assert len(results)==60
for key in ['ecma-2016-exact','iso-2026-exact','ecma-2016-relocated','iso-2026-relocated',
            'iso-2026-new','ecma-2016-removed','iso-2026-removed']:
    assert counts[key]==history['counts'][key], (key,counts[key])
assert counts['ecma-2016-new']==0
print('Affected parts only',dict(counts))
(run/'independent.json').write_text(dumps(dict(counts=counts,results=results,schemas=profiles.archives,
    relationshipScope='Target anyURI only'),ensure_ascii=False)+'\n')
