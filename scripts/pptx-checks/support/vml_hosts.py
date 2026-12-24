# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Trace Transitional VML roots in real PPTX files and check their effective declarations."""
from collections import Counter, defaultdict
from copy import deepcopy
from zipfile import ZipFile, ZIP_DEFLATED, is_zipfile
from lxml import etree as xml

import typed_hosts as shared
from typed_hosts import read, write, digest
from declaration_cases import DECLARATIONS, SOURCES

V = 'urn:schemas-microsoft-com:vml'
O = 'urn:schemas-microsoft-com:office:office'
P = 'urn:schemas-microsoft-com:office:powerpoint'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
FX = 'urn:mokrew:fixture:legacy-vml-description'
COMMENT = '{' + P + '}iscomment'
X = '{http://www.w3.org/2001/XMLSchema}'
def fq(uri,local):
    return '{' + uri + '}' + local


def load(assets):
    return {key:entry for key,entry in read(assets / DECLARATIONS).items()
            if key.startswith(('VO-','VM-','VP-')) or key in ['OM-005','OM-006','OM-007','OM-008','OM-013']}


def bindings(root, declarations, annexes, edition):
    identifiers = {(entry['model']['T']['tag'], fq(entry['model']['T']['target'],entry['name'])): key
                   for key,entry in declarations.items()}
    found = defaultdict(list)
    def visit(node, owner, kind, name, attr):
        key = identifiers.get((kind,name))
        if key:
            found[key].append((node, attr, owner.name))
        if kind != 'complexType' or not name:
            return
        host = xml.QName(name)
        if host.namespace not in (V,O):
            return
        def groups(defn):
            for ref in defn.findall(X+'attributeGroup'):
                label = ref.get('ref').split(':')[-1]
                group = annexes.model(edition,V).attribute_groups[label]
                key = identifiers['attributeGroup',fq(V,label)]
                for field in group:
                    if field in node.attrib:
                        found[key].append((node, field, name))
                        break
                groups(group.elem)
        groups(owner.elem)
        if host.namespace == V and any(ref.get('ref')=='EG_ShapeElements' for ref in owner.elem.iter(X+'group')):
            members = {item.name for item in annexes.model(edition,V).groups['EG_ShapeElements'].iter_elements()}
            if any(child.tag in members for child in node):
                found['VM-017'].append((node,None,name))
    for child in root:
        namespace = xml.QName(child).namespace
        if namespace == FX:
            continue
        assert namespace in (V,O),child.tag
        detached = deepcopy(child)
        schema = annexes.model(edition,namespace)
        def actual(node, owner, kind, name, attr):
            visit(shared.resolve(child, shared.position(node)),owner,kind,name,attr)
        errors = shared.walk_typed(schema,detached,actual)
        assert not errors, [str(e)[:320] for e in errors[:2]]
    return found


def prepare(assets, annexes, fixtures, output):
    declarations = load(assets)
    output.mkdir(parents=True,exist_ok=True)
    corpus = read(assets / SOURCES)['records']
    all_hits = defaultdict(list)
    files = []
    for record in corpus:
        source = fixtures/record['name']
        if not record.get('inc'):
            continue
        assert source.is_file() and digest(source.read_bytes()) == record['hash'], source
        if not is_zipfile(source):
            continue
        with ZipFile(source) as archive:
            for part in archive.namelist():
                if not part.endswith('.vml'):
                    continue
                raw = archive.read(part)
                root = xml.fromstring(raw)
                key = record['id']
                assert root.tag=='xml'
                current = bindings(root,declarations,annexes,'ET')
                assert set(current) == set(bindings(root,declarations,annexes,'IT'))
                for identifier in current:
                    all_hits[identifier].append(key)
                row = dict(id=key,part=part,source=record['name'],sha256=record['hash'],drawing=digest(raw),hits=sorted(current))
                files.append(row)
    assert len({row['id'] for row in files}) == len(files)
    print('VML originals',len(files),'bound declarations',len(all_hits),flush=True)
    write(output/'index.json',dict(hosts=all_hits,files=files))


ANCHORS = ['P228','P229','P240','P241','P252','P255','P177','P242']
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def supplement(root, key):
    if key=='P228':
        chosen = root.find(fq(V,'shapetype'))
        xml.SubElement(chosen, fq(O,'complex'), {fq(V,'ext'):'edit'})
        group = next(n for n in root.iter(fq(V,'group')) if n.get('id')=='DrawingStyles')
        for name in ('image','oval'):
            node = xml.SubElement(group,fq(V,name),{'id':'vml-'+name,'style':'left:25;top:35;width:40;height:25'})
            if name=='image':
                xml.SubElement(node,fq(V,'imagedata'),{fq(R,'id'):'rIdRaster'})
            else:
                xml.SubElement(node,fq(V,'fill'),color='#1067A8')
        stroke = next(n for n in root.iter(fq(V,'stroke')) if n.find(fq(O,'left')) is not None)
        for label in ('top','right','bottom','column'):
            xml.SubElement(stroke,fq(O,label),color='#215789',weight='1pt')
        xml.SubElement(group.find(fq(V,'shape')),COMMENT,nsmap={'ppt':P})
    if key=='P252':
        holder = next(n for n in root.iter(fq(O,'OLEObject')) if n.get('Type')=='Link')
        xml.SubElement(holder,fq(O,'LinkType')).text = 'Bitmap'


def payload(root):
    return xml.tostring(root, encoding='utf-8', xml_declaration=True)


def valid_root(root, annexes):
    values=[]
    for edition in ('ET','IT'):
        accepted = True
        for child in root:
            ns = xml.QName(child).namespace
            if ns == FX:
                continue
            if ns not in (V,O) or not annexes.validator(edition,ns).validate(child):
                accepted = False
                break
        values.append(accepted)
    assert values[0] == values[1]
    return values[0]


def domains(entry, annexes, identifier):
    model = entry['model']['T']
    ns = model['target']
    name = entry['name']
    enumeration = []
    for profile in ('ET','IT'):
        schema = xml.parse(str(annexes.schema_files[profile][ns]))
        kind = schema.getroot().find(X+'simpleType[@name="'+name+'"]')
        values = [e.get('value') for e in kind.findall('.//'+X+'enumeration')]
        if profile == 'ET':
            enumeration = values
        else:
            assert enumeration == values
    if enumeration:
        return enumeration, ['unknown-enumerated-value']
    if identifier=='OM-005':
        return ['0','1','2','3','4'],['-1','5']
    if identifier=='OM-007':
        return ['0','4294967295'],['-1','4294967296']
    return ['', '替代值', '  X1  '], []


def set_field(root, route, attribute, value):
    host = shared.resolve(root,route)
    if attribute is None:
        host.text = value
    else:
        host.set(attribute,value)


def generate_probes(root, chosen, declarations, annexes, key):
    plans=[]
    mutations=[]
    variants={}
    for identifier, fields in chosen.items():
        spec = declarations[identifier]
        tag = spec['model']['T']['tag']
        if tag in ('complexType','element','group'):
            node, attr, owner = max(fields,key=lambda item:len(item[0])+len(item[0].attrib))
        else:
            node, attr, owner = fields[0]
        route = shared.position(node)
        item = dict(id=identifier,name=spec['name'],owner=owner,tag=tag,element=node.tag,route=route,attribute=attr)
        plans.append(item)
        def probe(action,edit,expected=None):
            clone = deepcopy(root)
            edit(shared.resolve(clone,route))
            trial = payload(clone)
            if trial == payload(root):
                return
            ok = valid_root(clone,annexes)
            mutations.append(dict(id=identifier,action=action,valid=ok if expected is None else expected,
                                  schema=ok,sha256=digest(trial),xml=trial.decode()))
        if tag=='simpleType':
            valid,bad = domains(spec,annexes,identifier)
            item['values']=valid
            for index,value in enumerate(valid):
                overlay=variants.setdefault(index,deepcopy(root))
                set_field(overlay,route,attr,value)
            for val in bad:
                probe('invalid '+val,lambda n:set_field(n,[],attr,val))
            if not bad:
                probe('wrong type placement',lambda n:n.set(fq(V,'invalidValue'),'X'))
        if tag=='attributeGroup':
            schema = annexes.model('ET',V)
            group = schema.attribute_groups[spec['name']]
            item['available'] = list(group)
            for name in group:
                if name in node.attrib:
                    probe('omit @'+name,lambda n:n.attrib.pop(name))
        elif attr is not None:
            probe('omit @'+attr,lambda n:n.attrib.pop(attr))
            probe('misplaced @'+attr,lambda n:n.set(fq('urn:wrong',xml.QName(attr).localname),n.attrib.pop(attr)))
        else:
            probe('unexpected child',lambda n:xml.SubElement(n,fq(V,'unrecognized')))
            if tag!='simpleType':
                for name in node.attrib:
                    probe('omit @'+name,lambda n:n.attrib.pop(name))
                for i,child in enumerate(node):
                    probe('omit '+child.tag,lambda n:n.remove(n[i]))
                    probe('repeat '+child.tag,lambda n:n.insert(i,deepcopy(n[i])))
            if tag=='element':
                probe('wrong namespace',lambda n:setattr(n,'tag',fq(V if xml.QName(node).namespace!=V else O,xml.QName(node).localname)))
        probe('unexpected attribute',lambda n:n.set(fq(V,'unexpected'),'x'))
        if tag=='attribute':
            model=spec['model']['T']
            relation = model['type']=='r:ST_RelationshipId'
            probe('wrong-kind ID in attribute',lambda n:n.set(attr,'rWrongKind'),False if relation else None)
            item['relationship'] = relation
        if identifier=='VP-002':
            probe('wrong relationship type',lambda n:n.set('id','rIdRaster'),False)
            probe('unknown relationship',lambda n:n.set('id','rMissing'),False)
        if identifier=='VO-047':
            probe('unknown image relationship',lambda n:n.set(attr,'rMissing'),False)
        assert any(not p['valid'] for p in mutations if p['id']==identifier), (identifier,key)
    for variant in variants.values():
        assert valid_root(variant,annexes),key
    return plans,mutations,variants


def plan(assets, annexes, fixtures, output):
    prepare(assets,annexes,fixtures,output)
    declarations=load(assets)
    corpus = read(output/'index.json')
    done = set()
    for key in ANCHORS:
        record = next(r for r in corpus['files'] if r['id']==key)
        part = record['part']
        with ZipFile(fixtures/record['source']) as archive:
            root = xml.fromstring(archive.read(part))
            supplement(root,key)
            assert valid_root(root,annexes),key
            mapped = bindings(root,declarations,annexes,'ET')
            assert mapped.keys()==bindings(root,declarations,annexes,'IT').keys()
            chosen = {k:v for k,v in mapped.items() if k not in done}
            done.update(chosen)
            targets,probes,variants = generate_probes(root,chosen,declarations,annexes,key)
            files=[]
            for suffix,variant in [('base',root)]+[(str(i),doc) for i,doc in variants.items()]:
                label = key+'-'+suffix
                path = output/(label+'.pptx')
                with ZipFile(path,'w',compression=ZIP_DEFLATED) as writer:
                    for entry in archive.namelist():
                        writer.writestr(entry,payload(variant) if entry==part else archive.read(entry))
                files.append(dict(file=path.name,digest=digest(path.read_bytes()),drawing=digest(payload(variant))))
            print(key,len(targets),len(probes),len(files),flush=True)
            write(output/(key+'.json'),dict(anchor=record,targets=targets,probes=probes,files=files))
    assert set(declarations)-done == {'VO-007','VO-112'}


def rels_name(part):
    parent,name=part.rsplit('/',1)
    return parent+'/_rels/'+name+'.rels'


def inspect_archive(file,part,expected,annexes,counts):
    import posixpath
    with ZipFile(file) as archive:
        content=archive.read(part)
        assert digest(content)==expected, (file,part)
        root=xml.fromstring(content,xml.XMLParser(resolve_entities=False,no_network=True))
        assert root.tag=='xml'
        rels=rels_name(part)
        ids={n.get('Id'):n for n in xml.fromstring(archive.read(rels))} if rels in archive.namelist() else {}
        asserted=Counter()
        for child in root:
            namespace=xml.QName(child).namespace
            if namespace==FX:
                ignored=root.get('{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable').split()
                assert namespace in {root.nsmap[prefix] for prefix in ignored}
                counts['ignoredRoots']+=1
                continue
            assert namespace in (V,O)
            for profile in ('ET','IT'):
                annexes.validator(profile,namespace).assertValid(child)
                counts['rootChecks']+=1
            asserted['roots']+=1
            for node in child.iter():
                if node.tag==fq(P,'textdata'):
                    expected_type='http://schemas.microsoft.com/office/2006/relationships/legacyDiagramText'
                    fields=['id']
                elif node.tag in {fq(V,t) for t in ('imagedata','fill','stroke')}:
                    expected_type=R+'/image'
                    fields=[fq(O,'relid'),fq(R,'id')]
                    if node.tag==fq(V,'imagedata'):
                        fields.extend([fq(R,'pict'),fq(R,'href')])
                elif node.tag in (fq(W,'top'),fq(W,'bottom')):
                    expected_type=R+'/image'
                    side=xml.QName(node).localname
                    fields=[fq(R,side+corner) for corner in ('Left','Right')]
                else:
                    continue
                for field in fields:
                    if field not in node.attrib:
                        continue
                    link=ids[node.get(field)]
                    assert link.get('Type')==expected_type
                    assert link.get('TargetMode','Internal')=='Internal'
                    target=link.get('Target')
                    resolved=posixpath.normpath(posixpath.join(posixpath.dirname(part),target)).lstrip('/')
                    assert resolved in archive.namelist(),(file,target)
                    counts['resolvedReferences']+=1
                    asserted['references']+=1
        return root,asserted


def verify(assets,annexes,fixtures,output):
    specs=load(assets)
    corpus=read(output/'index.json')
    counts=Counter()
    evidence={}
    ids={}
    batches={}
    def check_output(label,part,expected,original=None):
        record=read(output/(label+'-results.json'))
        assert len(record['writes'])==2
        for item in record['writes']:
            target=output/item['filename']
            assert digest(target.read_bytes())==item['sha256']
            assert len(item['reports'])==2
            target_part=item['part']
            _,observations=inspect_archive(target,target_part,expected,annexes,counts)
            for report in item['reports']:
                assert report['part']==target_part
                for field in ('roots','references'):
                    assert report[field]==observations[field], (label,field,report[field],observations[field])
            if original:
                assert target_part!=part
                with ZipFile(target) as saved:
                    assert digest(saved.read(part))==original
                counts['imports']+=1
            else:
                assert target_part==part
                counts['preserve']+=1
            counts['outputs']+=1
        evidence[label]=record
    for source in corpus['files']:
        index=source['id']
        file=fixtures/source['source']
        assert digest(file.read_bytes())==source['sha256']
        inspect_archive(file,source['part'],source['drawing'],annexes,counts)
        check_output('source-'+index,source['part'],source['drawing'])
        counts['originals']+=1
    for key in ANCHORS:
        plan=read(output/(key+'.json'))
        probes=read(output/(key+'-probes.json'))
        assert len(probes)==len(plan['probes'])
        applied=defaultdict(list)
        for expected,observed in zip(plan['probes'],probes):
            assert digest(expected.pop('xml').encode())==observed['sha256']
            assert expected=={k:v for k,v in observed.items() if k!='reports'}
            assert len(observed['reports'])==2
            for report in observed['reports']:
                assert report['valid']==observed['valid']
                if not report['valid']:
                    assert report['xpath'].startswith('/xml/')
            counts['acceptedProbes' if observed['valid'] else 'rejectedProbes']+=1
            applied[observed['id']].append(observed)
        part=plan['anchor']['part']
        roots=[]
        for row in plan['files']:
            file=output/row['file']
            assert digest(file.read_bytes())==row['digest']
            document,_=inspect_archive(file,part,row['drawing'],annexes,counts)
            roots.append(document)
            counts['donors']+=1
            check_output('preserve-'+file.stem,part,row['drawing'])
            check_output('import-'+file.stem,part,row['drawing'],plan['anchor']['drawing'])
        first=roots[0]
        actuals=[bindings(first,specs,annexes,e) for e in ('ET','IT')]
        for item in plan['targets']:
            k=item['id']
            path=item['route']
            node=shared.resolve(first,path)
            assert node.tag==item['element']
            for named in actuals:
                assert (node,item['attribute'],item['owner']) in named[k]
            tests=applied[k]
            assert any(not t['valid'] for t in tests)
            if item['tag']=='attribute':
                misplaced=next(t for t in tests if t['action']=='wrong-kind ID in attribute')
                assert any(t['action'].startswith('omit @') for t in tests)
                if item['relationship']:
                    assert misplaced['schema'] and not misplaced['valid']
                    assert all(r['code']=='vml-reference' for r in misplaced['reports'])
                else:
                    assert misplaced['schema']==misplaced['valid']
                counts['attributes']+=1
            if item['tag']=='simpleType':
                for i,value in enumerate(item['values']):
                    current=shared.resolve(roots[i+1],path)
                    assert current.tag==node.tag
                    actual=current.get(item['attribute']) if item['attribute'] is not None else current.text or ''
                    assert actual==value,(k,value,actual)
                    counts['simpleValues']+=1
            assert k not in ids
            ids[k]=dict(**item,source=key,legal=sum(t['valid'] for t in tests),rejected=sum(not t['valid'] for t in tests))
        batches[key]=dict(files=plan['files'],probes=probes)
    missing=set(specs)-set(ids)
    assert missing=={'VO-007','VO-112'}
    unbound={}
    for key in sorted(missing):
        entry=specs[key]
        name=entry['name']
        for profile in ['ET','IT']:
            folder = next(iter(annexes.schema_files[profile].values())).parent
            for path in folder.glob('*.xsd'):
                spec=xml.parse(str(path)).getroot()
                for tag in spec.iter():
                    for attr in ('ref','type','base'):
                        ref=tag.get(attr)
                        if not ref or ref.split(':')[-1]!=name:
                            continue
                        prefix=ref.split(':')[0] if ':' in ref else None
                        assert tag.nsmap.get(prefix)!=O, (key,path)
        unbound[key]=name
    print('verified',len(ids),counts)
    write(output/'standard-vml.json',dict(counts=counts,accepted=sorted(ids),unbound=unbound,targets=ids,
        inputs=corpus['files'],batches=batches,roundTrips=evidence))
