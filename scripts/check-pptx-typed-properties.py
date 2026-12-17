#!/usr/bin/env python3
"""Independently read each typed property and bind it to its effective XSD host."""
from collections import Counter, defaultdict
from copy import deepcopy
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

spec = spec_from_file_location('shared',Path(__file__).with_name('check-pptx-shared-declarations.py'))
shared = module_from_spec(spec)
spec.loader.exec_module(shared)
read,write,digest=shared.read,shared.write,shared.digest
PART = 'docProps/custom.xml'
SOURCES = {'P222':'S','P223':'T'}
CUSTOM = 'application/vnd.openxmlformats-officedocument.custom-properties+xml'


def load(assets):
    return {key:row for key,row in read(assets/'规范条款与值域.json').items() if key.startswith(('CP-','VT-'))}


def read_xml(file):
    with ZipFile(file) as archive:
        rels=xml.fromstring(archive.read('_rels/.rels'))
        metadata=xml.fromstring(archive.read('[Content_Types].xml'))
        assert any(r.get('Target').lstrip('/')==PART and r.get('Type').endswith(('/customProperties','/custom-properties')) for r in rels)
        assert any(record.get('PartName')=='/'+PART and record.get('ContentType')==CUSTOM for record in metadata)
        return xml.fromstring(archive.read(PART),xml.XMLParser(resolve_entities=False,no_network=True))


def bind(root,schema,declarations,family):
    mapping={(row['model'][family]['tag'],'{'+row['model'][family]['target']+'}'+row['name']):key
             for key,row in declarations.items()}
    resolved=defaultdict(list)
    def record(node,active,kind,name,attr):
        key=mapping.get((kind,name))
        if key:
            resolved[key].append((node,attr,active.name))
    errors=shared.walk_typed(schema,root,record)
    assert not errors, [str(e)[:300] for e in errors[:2]]
    return resolved


def summarize(root):
    return {element.get('name'):xml.tostring(element,method='c14n',exclusive=True) for element in root}


def plan(assets,schemas,fixtures,output):
    declarations=load(assets)
    annexes=shared.Annexes(schemas)
    for name,family in SOURCES.items():
        path=output/(name+'-updated-full.pptx')
        root=read_xml(path)
        namespace=xml.QName(root).namespace
        model=bind(root,annexes.model('E'+family,namespace),declarations,family)
        latest=bind(root,annexes.model('I'+family,namespace),declarations,family)
        assert model.keys()==latest.keys()==declarations.keys(),set(declarations)-set(model)
        plans=[]
        fields={}
        for key,items in sorted(model.items()):
            entry=declarations[key]
            def score(item):
                node=item[0]
                owner=next((a for a in node.iterancestors() if a.get('pid')),node)
                return (owner.get('name','').startswith(('Type ','Container ','Mixed')),len(node.attrib))
            node,attr,owner=max(items,key=score)
            assert (node,attr,owner) in latest[key]
            route=shared.position(node)
            fields[key]=dict(name=entry['name'],owner=owner,route=route,tag=node.tag,attr=attr)
            def probe(label,alter,invalid=None):
                tree=deepcopy(root)
                alter(shared.resolve(tree,route))
                encoded=xml.tostring(tree,encoding='utf-8')
                accepted=[annexes.validator(e+family,namespace).validate(tree) for e in 'EI']
                assert accepted[0]==accepted[1]
                plans.append(dict(key=key,case=label,sha256=digest(encoded),valid=accepted[0] if invalid is None else not invalid,
                                  xsd=accepted[0],xml=encoded.decode()))
            probe('unexpected attribute',lambda n:n.set('foreign','1'))
            probe('wrong namespace',lambda n:setattr(n,'tag','{urn:other}'+xml.QName(n).localname))
            if attr:
                probe('unknown value',lambda n:n.set(attr,'not-a-member'))
            for field in node.attrib:
                probe('omit '+field,lambda n:n.attrib.pop(field))
            if key in ('CP-001','CP-002'):
                probe('wrong host root',lambda n:(n.clear(),setattr(n,'tag','{'+declarations['VT-025']['model'][family]['target']+'}lpstr')),True)
            if key=='CP-003':
                probe('same property twice',lambda n:n.append(deepcopy(n[0])))
                probe('no value',lambda n:n.remove(n[0]))
                probe('linked source',lambda n:n.set('linkTarget','Reference'))
            if key=='VT-003':
                probe('wrong currency precision',lambda n:setattr(n,'text','12.01'))
            if key=='VT-004':
                probe('short error code',lambda n:setattr(n,'text','0x22'))
            if key.startswith('VT-'):
                probe('unexpected child',lambda n:xml.SubElement(n,root.tag))
                if entry['model'][family]['tag']=='element':
                    # Move the same correctly namespaced value outside its CT_Property.
                    probe('misplaced',lambda n:n.getroottree().getroot().append(n))
        write(output/(name+'-plan.json'),dict(fields=fields,probes=plans))
        print(name,len(fields),len(plans),Counter(p['valid'] for p in plans))


def verify(assets,schemas,fixtures,output):
    declarations=load(assets)
    annexes=shared.Annexes(schemas)
    counts=Counter()
    results={}
    accepted=set(declarations)
    for name,family in SOURCES.items():
        actual=read(output/(name+'.json'))
        path=fixtures/'regressions/xsd-shared-properties'/actual['name']
        assert digest(path.read_bytes())==actual['input']
        original=summarize(read_xml(path))
        source = read(output/(name+'-plan.json'))
        verdicts=read(output/(name+'-probes.json'))
        assert len(source['probes'])==len(verdicts)
        for expected,observed in zip(source['probes'],verdicts):
            assert digest(expected.pop('xml').encode())==observed['sha256']
            for result in observed['reports']:
                if result['valid'] != expected['valid']:
                    accepted.discard(observed['key'])
            counts['acceptedProbes' if expected['valid'] else 'rejectedProbes']+=1
        snapshots={}
        field_values={}
        for item in actual['writes']:
            file=output/item['file']
            assert digest(file.read_bytes())==item['sha256']
            root=read_xml(file)
            current=summarize(root)
            assert all(current[key]==value for key,value in original.items())
            stage=item['stage']
            if stage in ('adjacent','removed'):
                assert current==original
            if stage in snapshots:
                assert snapshots[stage]==current
            snapshots[stage]=current
            counts['outputs']+=1
            namespace=xml.QName(root).namespace
            for edition in 'EI':
                profile=edition+family
                annexes.validator(profile,namespace).assertValid(root)
                counts['schemaChecks']+=1
                if stage not in ('created','updated'):
                    continue
                found=bind(root,annexes.model(profile,namespace),declarations,family)
                assert found.keys()==declarations.keys()
                counts['typedHosts']+=len(found)
                for key,target in source['fields'].items():
                    node=shared.resolve(root,target['route'])
                    assert (node,target['attr'],target['owner']) in found[key]
                for key in ('VT-001','VT-002'):
                    entry=declarations[key]
                    profile_model=annexes.model(profile,entry['model'][family]['target'])
                    domain=set(profile_model.types[entry['name']].enumeration)
                    values={el.get(attr) for el,attr,_ in found[key]}
                    assert values==domain
                    field_values[key]=sorted(values)
                for container in root.iter():
                    local=xml.QName(container).localname
                    if local not in ('vector','array'): continue
                    count=int(container.get('size')) if local=='vector' else int(container.get('uBounds'))-int(container.get('lBounds'))+1
                    assert count==len(container)
                    assert all(xml.QName(child).localname==container.get('baseType') for child in container)
        assert len(actual['writes'])==8
        assert len(snapshots['created'])==len(original)+69
        for key in set(snapshots['created'])-set(original):
            a,b=snapshots['created'][key],snapshots['updated'][key]
            assert (a==b)==(key in ['Type empty','Type null'])
        assert b'18446744073709551615' in snapshots['updated']['Type ui8']
        assert b'1234567890123456789012345678.012300' in snapshots['updated']['Type decimal']
        assert b'-9223372036854775808' in snapshots['created']['Type i8']
        results[name]=dict(**actual,probes=verdicts,fields=source['fields'],enumValues=field_values,semantic=read(output/(name+'-diagnostics.json')))
    print('checked',len(accepted),counts,'gaps',sorted(set(declarations)-accepted))
    write(output/'standard-properties.json',dict(counts=counts,accepted=sorted(accepted),results=results))


if __name__=='__main__':
    {'plan':plan,'verify':verify}[sys.argv[1]](*map(Path,sys.argv[2:]))
