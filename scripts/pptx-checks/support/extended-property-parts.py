# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently check the two extended-property dialects and produce constraint probes."""
from collections import Counter
from copy import deepcopy
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

mode = sys.argv[1]
out, installed, alternate = map(Path, sys.argv[2:])
report = {}
for name, family in [('P222','S'), ('P223','T')]:
    data = loads((out / (name + '.json')).read_text())
    counters = Counter()
    catalog = Schemas(installed, alternate, family)
    filename = 'shared-documentPropertiesExtended.xsd'
    definitions = [xml.ElementTree(xml.fromstring(catalog.profiles[ed][1][filename])) for ed in 'EI']
    schemas = [catalog.compile(ed,filename)[1] for ed in 'EI']
    uri = definitions[0].getroot().get('targetNamespace')
    vt = definitions[0].getroot().nsmap['vt']
    rules = {e.get('name'): e.get('type') for e in definitions[0].findall('{*}complexType/{*}all/{*}element')}
    assert len(rules) == 27
    for row in data['trace']:
        file = out / (name + '-' + row['file'] + '.pptx')
        assert sha256(file.read_bytes()).hexdigest() == row['sha256']
        assert [check['edition'] for check in row['checks']] == ['ecma-2016','iso-2026']
        with ZipFile(file) as z:
            doc = xml.fromstring(z.read('docProps/app.xml'))
            links = xml.fromstring(z.read('_rels/.rels'))
            types = xml.fromstring(z.read('[Content_Types].xml'))
        [link] = [r for r in links if r.get('Target','').lstrip('/') == 'docProps/app.xml']
        assert link.get('Type').endswith('/extendedProperties' if family == 'S' else '/extended-properties')
        [declaration] = [r for r in types if r.get('PartName') == '/docProps/app.xml']
        assert declaration.get('ContentType').endswith('.extended-properties+xml')
        for schema in schemas:
            schema.assertValid(doc)
            counters['outputs'] += 1
        phase = row['file'].split('-')[0]
        fields = {xml.QName(child).localname for child in doc}
        assert fields == set(row['fields'])
        if phase == 'empty':
            assert not fields
            continue
        removed = {'DigSig'} if phase == 'created' else {'DigSig','TitlesOfParts','HeadingPairs'} if phase == 'removed' else set()
        assert fields == rules.keys() - removed
        serial = 1 if phase in {'created','added'} else 2
        assert doc.findtext('{*}Company') == '007' + str(serial)
        assert doc.findtext('{*}Slides') == str(5 + serial)
        for item in doc:
            kind = rules[xml.QName(item).localname]
            if kind.startswith('CT_Vector'):
                [vector] = item
                assert vector.tag == '{'+vt+'}vector'
                assert vector.get('baseType') == ('lpstr' if kind == 'CT_VectorLpstr' else 'variant')
                assert len(vector) == int(vector.get('size'))
                assert all(v.tag == '{'+vt+'}'+vector.get('baseType') for v in vector)
                counters['vectors'] += 1
            if kind == 'CT_DigSigBlob':
                assert item[0].text == 'b3BhcXVlIGhpc3RvcmljYWwgc2lnbmF0dXJlIG1ldGFkYXRh'
                counters['inert-blob'] += 1
        if row['file'] == 'added-full':
            sample = doc
    probes = []
    def check(key, case, edit, valid=True, lexical=None):
        doc = deepcopy(sample)
        edit(doc)
        accepted = [schema.validate(doc) for schema in schemas]
        assert accepted == [valid if lexical is None else lexical] * 2, (key, case, accepted)
        probes.append(dict(id=key, case=case, valid=valid, xsd=accepted[0], xml=xml.tostring(doc, encoding='unicode')))
    def key(name):
        return {'CT_VectorVariant':'EP-003','CT_VectorLpstr':'EP-004','CT_DigSigBlob':'EP-005'}.get(rules[name],'EP-002')
    check('EP-001','root',lambda d:None)
    check('EP-001','root-namespace',lambda d:setattr(d,'tag','{urn:future}Properties'),False)
    foreign = uri.replace('extended','custom')
    def wrong(d):
        d.clear()
        d.tag = '{'+foreign+'}Properties'
    check('EP-001','root-role',wrong,False)
    check('EP-001','root-child',lambda d:xml.SubElement(d,'{'+uri+'}Other'),False)
    check('EP-002','reverse',lambda d:d.reverse() if hasattr(d,'reverse') else d.extend(reversed(list(d))))
    for field, typ in rules.items():
        def child(d):
            return d.find('{*}' + field)
        def fieldcase(label,fn,ok=True,lexical=None):
            check(key(field),field+'-'+label,lambda d:fn(d,child(d)),ok,lexical)
        fieldcase('omitted',lambda d,n:d.remove(n))
        fieldcase('duplicate',lambda d,n:d.append(deepcopy(n)),False)
        fieldcase('extra-attr',lambda d,n:n.set('unknown','1'),False)
        if typ == 'xsd:int':
            for value,valid in [('-2147483648',True),('2147483647',True),('-2147483649',False),('2147483648',False)]:
                fieldcase(value,lambda d,n:setattr(n,'text',value),valid)
        elif typ == 'xsd:boolean':
            for value in ['true','false','1','0','yes']:
                fieldcase(value,lambda d,n:setattr(n,'text',value),value != 'yes')
        elif typ.startswith('CT_'):
            fieldcase('empty',lambda d,n:n.clear(),False)
            fieldcase('multiple',lambda d,n:n.append(deepcopy(n[0])),False)
            fieldcase('wrong-host',lambda d,n:setattr(n[0],'tag','{'+uri+'}'+xml.QName(n[0]).localname),False)
            if typ.startswith('CT_Vector'):
                fieldcase('wrong-count',lambda d,n:n[0].set('size','900'),False,True)
                fieldcase('wrong-base',lambda d,n:n[0].set('baseType','i4'),False,True)
            else:
                fieldcase('bad-blob',lambda d,n:setattr(n[0],'text','???'),False,True)
    if mode == 'plan':
        (out / (name+'-plan.json')).write_text(dumps(probes,ensure_ascii=False))
        print(name, len(probes))
    else:
        tested = loads((out/(name+'-tested.json')).read_text())
        assert len(probes) == len(tested)
        for probe, item in zip(probes, tested):
            del probe['xml']
            assert probe == item['probe']
            assert item['passed'] == [probe['valid']] * 2
            counters['valid' if probe['valid'] else 'invalid'] += 2
        data['counts'] = counters
        data['probes'] = tested
        report[name] = data
        print(name,counters)
if mode == 'verify':
    (out/'standard-extended-properties.json').write_text(dumps(report,ensure_ascii=False)+'\n')
