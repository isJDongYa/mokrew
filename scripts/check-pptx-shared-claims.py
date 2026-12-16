"""Check PML attributes, verifier isolation, and two sets of independently loaded schemas."""
from collections import Counter
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile
import json
import sys
from lxml import etree as xml

schemas,out=map(Path,sys.argv[1:])
checks={profile:xml.XMLSchema(xml.parse(str(schemas/profile/'pml.xsd'))) for profile in ('ET','ES','IT','IS')}
reports=[]
counts=Counter()

def normalized(node):
    return node.tag, sorted((k,v) for k,v in node.attrib.items() if k!='conformance'),node.text,tuple(normalized(c) for c in node)
def content(name,sha,family,reports):
    path=out/name
    assert sha256(path.read_bytes()).hexdigest()==sha
    with ZipFile(path) as z:
        tree=xml.fromstring(z.read('ppt/presentation.xml'))
    for edition,report in zip('EI',reports,strict=True):
        check=checks[edition+family]
        assert check.validate(tree)==report['valid'],(name,check.error_log)
        counts['checks']+=1
    return tree
fields={'cryptProviderType':set(),'cryptAlgorithmClass':set(),'cryptAlgorithmType':set()}
for path in sorted(out.glob('P???-*.json')):
    report=json.loads(path.read_text())
    family='S' if report['family']=='strict' else 'T'
    original=content(report['name']+'.pptx',report['input'],family,report['reports'])
    assert report.get('initial')==('unknown' if original.get('conformance')=='unexpected' else original.get('conformance'))
    assert bool(report['writes'])!=report['blocked']
    if report['blocked']:counts['protectedRejected']+=1
    for entry in report['writes']:
        tree=content(entry['filename'],entry['sha256'],family,entry['reports'])
        assert normalized(tree)==normalized(original),entry['filename']
        assert (original.get('conformance') if entry['stage']=='adjacent' else entry.get('expected'))==tree.get('conformance')
        counts[entry['stage']]+=1
        if report['authenticated']:
            verifier=tree.find('{*}modifyVerifier')
            assert verifier is not None
            for key,seen in fields.items():
                if key in verifier.attrib:seen.add(verifier.get(key))
            counts['authenticatedWrites']+=1
    reports.append(report)
assert len(reports)==26
for key,name in zip(fields,['ST_CryptProv','ST_AlgClass','ST_AlgType'],strict=True):
    for profile in ('ET','IT'):
        spec=xml.parse(str(schemas/profile/'shared-commonSimpleTypes.xsd'))
        assert fields[key]=={e.get('value') for e in spec.find('.//{*}simpleType[@name="'+name+'"]').iter('{*}enumeration')}
(out/'standard-claims.json').write_text(json.dumps({'counts':counts,'runs':reports},indent=2,ensure_ascii=False)+'\n')
print(counts)
