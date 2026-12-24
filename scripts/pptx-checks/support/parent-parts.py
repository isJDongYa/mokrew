# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check all closed presentations, then attribute every affected diagnostic to its immediate parent."""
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
from schema_archives import Schemas, _Files

run, support, catalog, index, opc, auxiliary, installed, alternate = map(Path,argv[1:])
report=loads((run/'parent-checks.json').read_text())
history=loads((support/'standard-regression-diagnostics.json').read_text())
earlier={r['path']:r for key in ['files','encrypted'] for r in history[key]}
independent=support/'standard-independent.py'
assert sha256(independent.read_bytes()).hexdigest()=='4d1af956af018f6d1218abbbb037ba330eba907c43e1ec244c860cd286a4c4ed'
project=run_path(str(independent))['project']
editions={'ecma-2016':'E','iso-2026':'I'}
def digest(data):
    return sha256(data).hexdigest()

def indexed(rows):
    by_path = {item['path']: item for item in rows}
    assert len(rows)==len(by_path), 'Duplicate catalog path'
    return by_path

sources = loads((catalog/'来源与版本.json').read_bytes())
original = indexed(loads((catalog/'回归产物.json').read_bytes()))
controls = indexed(history['clear'])
witnesses = indexed(loads(index.read_bytes()))
assert len(controls)==303 and len(original)==363
assert not controls.keys() & earlier.keys()
assert controls.keys() | earlier.keys()==original.keys()
assert witnesses.keys()=={name for name,row in original.items() if not row.get('fail')}
assert indexed(report['files']).keys()==earlier.keys()

# Local DCMI revisions also used by the offline OPC conformance run.
# Record each actual digest alongside the edition in the original catalog.
alternatives = {
    'dc.xsd': 'bc1d454db1bb20dfb1867a3fe0cf007775fc4afa33a5df425c12d854f049f1f6',
    'dcterms.xsd': '6328c8b574c166f8ebc28d07231e6ee47121e9791689b70c3afa665f22099fed',
}
with ZipFile(opc) as archive:
    documents={name:archive.read(name) for name in sources['PK']}
assert {name:digest(data) for name,data in documents.items()}==sources['PK']
auxiliary_hashes = {}
for name,expected in sources['aux'].items():
    assert Path(name).name==name
    data=(auxiliary/name).read_bytes()
    observed=digest(data)
    assert observed in (expected,alternatives.get(name)), name
    documents[name]=data
    auxiliary_hashes[name]=dict(original=expected,observed=observed)

def local_imports(data):
    content=re.sub(rb'schemaLocation="https?://[^"]*/(dc|dcterms|xml)\.xsd"',rb'schemaLocation="\1.xsd"',data)
    return content.replace(b'<xs:import id="xml" namespace="http://www.w3.org/XML/1998/namespace"/>',
                           b'<xs:import id="xml" namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>')

docs={name:local_imports(data) for name,data in documents.items()}
parser=xml.XMLParser(resolve_entities=False,no_network=True,remove_comments=True,remove_pis=True)
parser.resolvers.add(_Files(docs))
known={'http://schemas.openxmlformats.org/markup-compatibility/2006','http://www.w3.org/XML/1998/namespace'}
validators={}
archives={}
for name in sources['PK']:
    root=xml.fromstring(docs[name],parser,base_url=name)
    namespace=root.get('targetNamespace')
    known.add(namespace)
    validator=xml.XMLSchema(root)
    validators[namespace]=(Path(name).stem,dict.fromkeys(editions,validator))
for family in 'ST':
    profile=Schemas(installed,alternate,family)
    for group,actual in profile.archives.items():
        assert actual==sources['zipSha256'][group]
        archives[group]=actual
    for name,content in profile.profiles['E'][1].items():
        root=xml.fromstring(content,parser)
        namespace=root.get('targetNamespace')
        known.add(namespace)
        # Only presentation and shared schemas with document roots apply here.
        model=Path(name).stem
        if model in ('xml','wml','sml','dml-spreadsheetDrawing','vml-wordprocessingDrawing','vml-spreadsheetDrawing'):
            continue
        if namespace in validators or root.find('{http://www.w3.org/2001/XMLSchema}element') is None:
            continue
        validators[namespace]=(model,{edition:profile.compile(key,name)[1] for edition,key in editions.items()})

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
            assert path not in parts and sorted(index for index,_ in blocks)==list(range(len(blocks)))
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
def validate(data):
    key=digest(data)
    if key not in cache:
        doc=xml.fromstring(data,parser)
        schema=validators.get(xml.QName(doc).namespace)
        if not schema:
            cache[key]=None
            return None
        model,checks=schema
        if not model.startswith('opc-'):
            [doc]=project(doc,known)
        issues={}
        for edition,validator in checks.items():
            validator.validate(doc)
            issues[edition]=[describe(doc,err) for err in validator.error_log]
        cache[key]=(model,issues)
    return cache[key]

def errors(parts,part,edition):
    if part not in parts:
        return []
    result=validate(parts[part])
    assert result,part
    return result[1][edition]

def inspect(parts):
    manifest=xml.fromstring(parts['[Content_Types].xml'],parser)
    types={row.get('PartName').lstrip('/'):row.get('ContentType') for row in manifest if row.get('PartName')}
    defaults={row.get('Extension').lower():row.get('ContentType') for row in manifest if row.get('Extension')}
    invalid={}
    checked=0
    for name,data in parts.items():
        media=types.get(name,defaults.get(name.rsplit('.',1)[-1].lower(),''))
        if not name.lower().endswith(('.xml','.rels')) and not media.endswith('+xml'):
            continue
        result=validate(data)
        if result:
            model,checks=result
            checked+=1
            if any(checks.values()):
                invalid[name]=dict(model=model,sha=digest(data),checks=checks)
    return checked,invalid

def witness(name):
    sample=witnesses[name]
    row=original[name]
    file=Path(sample['file'])
    assert sample['size']==file.stat().st_size and sample['sha256']==digest(file.read_bytes()),name
    if sample['kind']=='original':
        assert sample['sha256']==row['hash'],name
    else:
        assert sample['kind']=='regenerated' and name in controls,name
    parts=read(file)
    checked,invalid=inspect(parts)
    assert (len(parts),checked)==(row['parts'],row['parsed']),name
    assert set(invalid)=={item['part'] for item in row['errors']},name
    for item in row['errors']:
        issue=invalid[item['part']]
        assert (item['model'],item['sha'])==(issue['model'],issue['sha'])
        groups=list(issue['checks'].values())
        assert [item['old'],item['new']]==list(map(bool,groups))
        reference=groups[0] or groups[1]
        assert len(reference)==item['err'][0]
        # The catalog preview omits expanded URI prefixes. Full messages
        # including namespaces are checked against the independent report.
        preview=[[x['xpath'],re.sub(r'\{https?[^}]+\}', '', x['reason'])] for x in reference[:3]]
        assert preview==item['err'][1],name
    return parts,checked,invalid

def check_child(entry,parts):
    name=entry['path']
    expected=earlier[name]
    checked,invalid=inspect(parts)
    assert expected['parsedParts']==checked,name
    assert {part for part in invalid}=={x['part'] for x in expected['independent'] if x['after']},name
    for evidence in expected['independent']:
        assert errors(parts,evidence['part'],evidence['edition'])==evidence['after']
    if entry.get('plain'):
        assert original[name].get('fail') and entry['savedMethod']==expected['savedMethod']=='agile'
        return checked,'decrypted-test-copy'
    archived,_,previous=witness(name)
    if 'reused' in entry:
        assert name=='legacy/pptx-23-embedded-picture.pptx' and entry['reused']=='ppt/media/image5.png'
        assert len(archived)==len(parts)+1 and parts[entry['reused']]==archived['ppt/media/image1.png']
    else:
        assert len(archived)==len(parts),name
    assert set(invalid)==set(previous),name
    for part,item in previous.items():
        assert item['model']==invalid[part]['model'] and item['checks']==invalid[part]['checks']
        if item['sha']==invalid[part]['sha']:
            continue
        # Each of the three diagram labels now inherits the original theme colour.
        # Refuse any other change to these two affected slide parts.
        assert name in ('suites/diagram-split/pptx-66-native-split-then-edited.pptx',
                        'suites/diagram-split/pptx-66-split-current-ast-reopened.pptx')
        assert part=='ppt/slides/slide1.xml'
        explicit=(b'<a:lstStyle><a:defPPr><a:defRPr><a:solidFill><a:schemeClr val="lt1"/>'
                  b'</a:solidFill></a:defRPr></a:defPPr></a:lstStyle>')
        assert parts[part].count(explicit)==3
        assert parts[part].replace(explicit,b'<a:lstStyle/>')==archived[part]
        return checked,'diagram-label-colour'
    return checked,'reused-picture' if entry.get('reused') else 'same-affected-parts'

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
for name,record in controls.items():
    assert record['hash']==original[name]['hash']
    _,parsed,failed=witness(name)
    assert parsed==record['parsedParts'] and not failed
    counts['clear']+=1
    counts['clear-parts']+=parsed
    results.append(dict(path=name,parsed=parsed,kind=witnesses[name]['kind'],sha256=witnesses[name]['sha256']))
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
    parsed,comparison=check_child(entry,read(saved))
    group='encrypted' if 'plain' in entry else 'files'
    counts[group]+=1
    counts[group+'-parts']+=parsed
    pairs=compare(entry,expected,parent,saved,'plain' not in entry)
    if 'prior' in entry:
        prior=entry['prior']
        prior_source=folder/'parents'/(prior['parent']+'.pptx')
        pairs.extend(compare(prior,expected['prior'],prior_source,parent,False))
    results.append(dict(path=entry['path'],parsed=parsed,kind=comparison,sha256=entry['sha256'],checks=pairs))
assert len(results)==363
assert counts==Counter(history['counts']),counts
print('Closed copies',dict(counts),Counter(item['kind'] for item in results))
(run/'independent.json').write_text(dumps(dict(counts=counts,results=results,schemas=archives,
    packageSchemas=sources['PK'],auxiliary=auxiliary_hashes),ensure_ascii=False)+'\n')
