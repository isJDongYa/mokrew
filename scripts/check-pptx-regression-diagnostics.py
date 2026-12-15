"""DV-04. Offline XSD comparison independent of the Mokrew reader and compiler."""
from collections import Counter
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
from runpy import run_path
from sys import argv
from zipfile import ZipFile
import re

from lxml import etree as xml

archive, lists, output = map(Path, argv[1:])
report = loads((output/'diagnostics.json').read_text())
historical = {row['path']: row for row in loads((lists/'assets/01/回归产物.json').read_text())}
project = run_path(str(lists/'验收/2026-12-16/standard-independent.py'))['project']
editions = ('ecma-2016', 'iso-2026')
schema_map = {}
known = {'http://schemas.openxmlformats.org/markup-compatibility/2006', 'http://www.w3.org/XML/1998/namespace'}
parser = xml.XMLParser(resolve_entities=False,no_network=True,remove_comments=True,remove_pis=True)
for group in ('PK','ES','ET','IS','IT'):
    for path in sorted((archive/'schemas'/group).glob('*.xsd')):
        roots = xml.parse(path,parser)
        ns = roots.getroot().get('targetNamespace')
        known.add(ns)
        if path.stem in ('wml','sml','dml-spreadsheetDrawing','vml-wordprocessingDrawing','vml-spreadsheetDrawing'):
            continue
        if roots.getroot().find('{http://www.w3.org/2001/XMLSchema}element') is not None:
            schema_map[group,ns] = path.stem,xml.XMLSchema(roots)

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
def validate(data):
    key=digest(data)
    if key not in cache:
        root=xml.fromstring(data,parser)
        ns=xml.QName(root).namespace
        family=next((label for label in ('PK','ES','ET') if (label,ns) in schema_map),None)
        if not family:
            cache[key]=None
            return
        if family!='PK':
            project(root,known)
        checks={}
        for edition in editions:
            label=family if family=='PK' or edition==editions[0] else 'I'+family[1]
            model,validator=schema_map[label,ns]
            validator.validate(root)
            checks[edition]=[describe(root,err) for err in validator.error_log]
        cache[key]=(model,checks)
    return cache[key]

def inspect(file,expected=None):
    parts=read(file)
    manifest=xml.fromstring(parts['[Content_Types].xml'],parser)
    types={row.get('PartName').lstrip('/'):row.get('ContentType') for row in manifest if row.get('PartName')}
    defaults={row.get('Extension').lower():row.get('ContentType') for row in manifest if row.get('Extension')}
    invalid={}
    checked=0
    for path,data in parts.items():
        media=types.get(path,defaults.get(path.rsplit('.',1)[-1].lower(),''))
        if not path.lower().endswith(('.xml','.rels')) and not media.endswith('+xml'):
            continue
        validation=validate(data)
        if validation:
            model,checks=validation
            checked+=1
            if any(checks.values()):
                invalid[path]=dict(model=model,sha=digest(data),checks=checks)
    if expected is not None:
        assert (len(parts),checked)==(expected['parts'],expected['parsed']),expected['path']
        assert set(invalid)=={item['part'] for item in expected['errors']},expected['path']
        for row in expected['errors']:
            current=invalid[row['part']]
            assert (row['model'],row['sha'])==(current['model'],current['sha'])
            assert (row['old'],row['new'])==tuple(bool(current['checks'][e]) for e in editions)
            assert row['err'][0]==len(current['checks'][editions[0]] or current['checks'][editions[1]])
    return invalid,checked

counts=Counter()
def compare(row,file,expected=None):
    before=output/'confirmed'/(row['parent']+'.pptx')
    assert digest(before.read_bytes())==row['parent']
    original,_=inspect(before)
    current,checked=inspect(file,expected)
    row['parsedParts']=checked
    row['independent']=[]
    if row.get('plain'):
        assert set(original)==set(current)
    for diagnostic in row['diagnostics']:
        edition=diagnostic['edition']
        for part,value in current.items():
            if part!=diagnostic.get('part',part):
                continue
            model=value['model']
            old=original[part]['checks'][edition] if part in original else []
            new=value['checks'][edition]
            previous=list(old)
            issues=[item for item in diagnostic['issues'] if item['part']==part]
            assert len(issues)==len(new),(row['path'],part,len(issues),len(new))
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
                    if expected:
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
                    item=equivalent[0]
                    previous.remove(item)
                    moved.append(dict(before=item['xpath'],after=err['xpath']))
                    if expected:
                        counts[edition+'-relocated']+=1
                else:
                    new_errors.append(err)
                    if expected:
                        counts[edition+'-new']+=1
            if expected and previous:
                counts[edition+'-removed']+=len(previous)
            row['independent'].append(dict(part=part,edition=edition,before=old,after=new,
                                           relocated=moved,introduced=new_errors,removed=previous))

for category in ('clear','files','encrypted'):
    for row in report[category]:
        file=archive/row['path']
        assert digest(file.read_bytes())==row['hash']
        if category=='encrypted':
            plain=output/'confirmed'/(row['plain']+'.pptx')
            assert digest(plain.read_bytes())==row['plain']
            compare(row,plain)
        elif category=='clear':
            issues,checked=inspect(file,historical[row['path']])
            assert not issues
            row['parsedParts']=checked
        else:
            compare(row,file,historical[row['path']])
            if 'prior' in row:
                row['prior']['path']=row['path']+'#prior'
                compare(row['prior'],output/'confirmed'/(row['parent']+'.pptx'))
        counts[category]+=1
        counts[category+'-parts']+=row['parsedParts']
assert counts==Counter({
    'clear':303,'clear-parts':15011,'files':58,'files-parts':2457,
    'encrypted':2,'encrypted-parts':70,'ecma-2016-exact':243,'iso-2026-exact':243,
    'ecma-2016-relocated':5,'iso-2026-relocated':8,'iso-2026-new':3,
    'ecma-2016-removed':1,'iso-2026-removed':1
}), counts
for row in report['encrypted']:
    assert row['savedMethod']=='agile'
    for check in row['independent']:
        assert check['before']==check['after'] and check['after'][0]['id']=='invalidExampleUri'
for row in report['files']:
    for check in row['independent']:
        if check['introduced']:
            assert row['path'].endswith('pptx-66-split-current-ast-reopened.pptx')
            assert check['edition']=='iso-2026'
            assert {item['shape'] for item in check['introduced']}=={'34','36','38'}
            assert all(item['spacing']=='0' for item in check['introduced'])
        if check['removed']:
            assert row['path'].endswith('pptx-45-mixed-text-transaction-reopened.pptx')
    if row['path'].endswith('pptx-66-native-split-then-edited.pptx'):
        upstream=row['prior']
        assert upstream['commands']==['presentation.splitDiagramShapes']
        assert len(next(item for item in upstream['independent'] if item['edition']=='iso-2026')['introduced'])==3
print(dict(counts))
report['counts']=dict(counts)
(output/'standard-regression-diagnostics.json').write_text(dumps(report,ensure_ascii=False)+'\n')
