"""PK-07. Independent ZIP item assembly, relationship resolution and namespace checks."""
from collections import Counter
from hashlib import sha256
from json import loads,dumps
from pathlib import Path
from posixpath import dirname
from sys import argv
from urllib.parse import unquote,urlsplit,urljoin
from zipfile import ZipFile
import re

from lxml import etree as xml

out,schemas=map(Path,argv[1:])
report=loads((out/'pack-iri-trace.json').read_text())
counts=Counter()
ascii_fold=str.maketrans('ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz')
def key(path):
    return re.sub('(?:%[8-9a-fA-F][a-fA-F0-9])+',lambda m:unquote(m[0],errors='strict'),path).translate(ascii_fold)
def checked(name,digest):
    path=out/name
    assert sha256(path.read_bytes()).hexdigest()==digest
    return path
def logical(file):
    parts={}
    pieces={}
    with ZipFile(file) as package:
        assert package.testzip() is None
        for path in package.namelist():
            item=re.fullmatch(r'(.+)/\[(\d+)\](\.last)?\.piece',path,re.I|re.ASCII)
            if item:
                pieces.setdefault(key(item[1]),[]).append((int(item[2]),bool(item[3]),item[1],package.read(path)))
            else:
                parts[path]=package.read(path)
    for sequence in pieces.values():
        sequence.sort()
        assert all(n==i and last==(i==len(sequence)-1) for i,(n,last,_,_) in enumerate(sequence))
        parts[sequence[0][2]]=b''.join(item[3] for item in sequence)
    assert len({key(path) for path in parts})==len(parts)
    return parts

protocol=report['positive']
initial=logical(checked('source.pptx',protocol['source']))
assert initial['Evidence/SPLIT.bin']==b'segment1segment2'
assert initial['evidence/a!b.bin']!=initial['evidence/a%21b.bin']
assert initial['Evidence/%C3%89.bin']!=initial['Evidence/%C3%A9.bin']
assert len(report['cases'])==30
for row in report['cases']:
    checked('invalid-'+row['kind']+'.pptx',row['sha256'])
    assert row['message']
    counts['rejected']+=1

validators={kind:xml.XMLSchema(xml.parse(schemas/'PK'/('opc-'+kind+'.xsd'))) for kind in ['contentTypes','relationships']}
for row in protocol['saved']:
    data=logical(checked(row['archiveMode']+'.pptx',row['hash']))
    slide='ppt/slides/slide1.xml'
    assert set(initial)==set(data)
    assert [name for name in data if data[name]!=initial[name]]==[slide]
    assert xml.fromstring(data[slide]).get('show') in ('0','false')
    validators['contentTypes'].assertValid(xml.fromstring(data['[Content_Types].xml']))
    links={}
    for part in ['_rels/.rels','ppt/slides/_rels/slide1.xml.rels']:
        doc=xml.fromstring(data[part])
        validators['relationships'].assertValid(doc)
        for node in doc:
            if node.get('Id').startswith('rPack-'):
                links[part,node.get('Id')]=(node.get('Target'),node.get('TargetMode','Internal'))
    assert len(links)==len(protocol['cases'])==13
    mapping={key(path):path for path in data}
    for case in protocol['cases']:
        part=case['part']
        target,mode=links[part,case['id']]
        assert target==case['target'] and mode==case['mode']
        counts['links']+=1
        if mode=='External':
            assert target.startswith('pack://')
            assert unquote(urlsplit(target).netloc.replace(',','/'))=='https://example.org/samples/morning.pptx'
            continue
        base='https://package.invalid/'+(slide if part!='_rels/.rels' else '')
        resolved=urlsplit(urljoin(base,target))
        assert mapping[key(resolved.path[1:])]==case['path']
        suffix=('?'+resolved.query if resolved.query else '')+('#'+resolved.fragment if resolved.fragment else '')
        assert suffix==case['suffix']
        counts['internal']+=1
    counts['outputs']+=1

report['namespaceSpellings']=[]
for family in ('strict','transitional'):
    detail=loads((out/(family+'-custom-xml.json')).read_text())
    for saved in detail['saved']:
        content=logical(checked(saved['name'],saved['sha256']))['customXml/relationship-properties.xml']
        original=xml.fromstring(content)
        assert original.tag=='{'+detail['prose']+'}datastoreItem'
        assert original[0][0].get('{'+detail['prose']+'}uri')=='urn:changed'
        normalized=xml.fromstring(content.replace(detail['prose'].encode(),detail['schema'].encode()))
        for edition in 'EI':
            schema=xml.XMLSchema(xml.parse(schemas/(edition+family[0].upper())/'shared-customXmlDataProperties.xsd'))
            assert not schema.validate(original)
            schema.assertValid(normalized)
            counts['checkedNamespaceProjections']+=1
    report['namespaceSpellings'].append(detail)
report['independent']=dict(counts)
(out/'standard-pack-iri.json').write_text(dumps(report,ensure_ascii=False)+'\n')
print(dict(counts))
