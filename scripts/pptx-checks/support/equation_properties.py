#!/usr/bin/env python3
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify presentation-level Office Math settings, hostile placement and preservation."""
from collections import Counter
from copy import deepcopy
from hashlib import sha256
import json
from zipfile import ZipFile
from lxml import etree as xml

A14 = '{http://schemas.microsoft.com/office/drawing/2010/main}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
URI = '{4599F94E-CEE6-441E-89CC-EB005ECD8F06}'
OM = {
    'OM-005': ['rSpRule-','cGpRule-'], 'OM-006': ['rSpRule-','cGpRule-'], 'OM-007': ['rSp-','cSp-','cGp-'], 'OM-008': ['rSp-','cSp-','cGp-'],
    'OM-012': ['mathFont'], 'OM-013': ['mcJc-'], 'OM-082': ['lMargin','rMargin','preSp','postSp','interSp','intraSp','wrapIndent'],
    'OM-083': ['before-', 'after-', 'repeat-', 'invalid-break'],
    'OM-084': ['before-', 'after-', 'repeat-', 'invalid-break', 'omitted-value'],
    'OM-085': ['before-', 'after-', 'repeat-', 'invalid-sub'],
    'OM-086': ['before-', 'after-', 'repeat-', 'invalid-sub', 'omitted-value'],
    'OM-087': ['before-', 'after-', 'repeat-', 'empty', 'repeated', 'swapped', 'mathFont', 'lMargin', 'rMargin',
               'preSp','postSp','interSp','intraSp','wrapIndent','smallFrac','dispDef','defJc','wrapRight','intLim','naryLim'],
    'OM-088': ['before-', 'after-', 'repeat-', 'wrong-root', 'wrong-space'],
}

def compile_schema(root, family, file):
    spec = xml.parse(str(root / family / (file + '.xsd')))
    return '{' + spec.getroot().get('targetNamespace') + '}', xml.XMLSchema(spec)

def declaration_bindings(schemas, profile, assets):
    model = xml.parse(str(schemas / profile / 'shared-math.xsd')).getroot()
    xs = '{http://www.w3.org/2001/XMLSchema}'
    registered = {}
    for key in OM:
        entry = assets[key]
        decl = entry['model'][profile[1]]
        named = model.find(xs + decl['tag'] + '[@name="' + entry['name'] + '"]')
        assert named is not None and model.get('targetNamespace') == decl['target']
        for local, owner, tag in decl['bindings']:
            container = model.find(xs + 'complexType[@name="' + owner + '"]') if owner else model
            field = container.find('.//' + xs + tag + '[@name="' + local + '"]')
            assert field.get('type') == entry['name']
        registered[key] = dict(name=entry['name'], tag=decl['tag'], bindings=decl['bindings'])
    return registered

def verify(schemas, seeds, output, assets, fixtures):
    declarations = json.loads(assets.read_text())
    bindings = {e+f: declaration_bindings(schemas,e+f,declarations) for e in 'EI' for f in 'ST'}
    validators = {e + f: [compile_schema(schemas, e + f, name) for name in ('pml','shared-math')]
                  for f in 'ST' for e in 'EI'}
    records, counts = [], Counter()
    for path in sorted(output.glob('[ST]-*.json')):
        record = json.loads(path.read_text())
        label = record['label']
        record['ids'] = [key for key, selectors in OM.items() if label.startswith(tuple(selectors))]
        family = record['family']
        source = fixtures / record['original'] if 'original' in record else seeds / (family+'1.pptx')
        if 'original' in record:
            record['ids'] = ['OM-%03d' % i for i in range(83,89)]
        assert sha256(source.read_bytes()).hexdigest() == record['seed']
        original = None
        assert len(record['writes']) == 2
        files = [(record['name']+'.pptx', record['input'],record['reports'])]
        files.extend((w['filename'],w['sha256'],w['reports']) for w in record['writes'])
        for index,(file,digest,reports) in enumerate(files):
            target = output / file
            assert sha256(target.read_bytes()).hexdigest() == digest
            with ZipFile(target) as archive:
                root = xml.fromstring(archive.read(record['part']), xml.XMLParser(resolve_entities=False,no_network=True))
            boxes = root.findall('.//' + A14 + 'm')
            current = [xml.tostring(box,method='c14n',exclusive=True) for box in boxes]
            if not index:
                original = current
                counts['inputs'] += 1
                counts['acceptedInputs' if record['valid'] else 'diagnosedInputs'] += 1
            else:
                assert original == current
                counts['outputs'] += 1
            formula = boxes[-1][0]
            projected = deepcopy(root)
            for wrapper in list(projected.iter(MC + 'AlternateContent')):
                wrapper.getparent().replace(wrapper,wrapper.find(MC+'Fallback')[0])
            assert [row['edition'] for row in reports] == ['ecma-2016', 'iso-2026']
            for edition, report in zip('EI', reports):
                (p,host),(m,math) = validators[edition+family]
                host.assertValid(projected)
                counts['hostChecks'] += 1
                xsd = math.validate(formula)
                counts['formulaChecks'] += 1
                assert xsd == record['xsd'], (label, xsd, math.error_log)
                if root.tag == p+'presentationPr':
                    assert boxes[-1].getparent().get('uri') == URI
                    valid = xsd and formula.tag == m+'mathPr' and all(
                        node.tag in {m+'brkBin',m+'brkBinSub'} for node in formula)
                    settings = {xml.QName(n).localname:n.get(m+'val') for n in formula if m+'val' in n.attrib}
                    if valid:
                        assert settings == record['settings'] == report['sample']['settings']
                else:
                    disallowed = {'cGp','cGpRule','cSp','rSp','rSpRule','mcJc'}
                    valid = xsd and not any(xml.QName(child).localname in disallowed for child in formula.iter())
                    if valid:
                        assert [b.find('.//'+m+'jc').get(m+'val') for b in boxes[-2:]] == ['right','left']
                        assert boxes[-1].getparent() == boxes[-2].getparent()
                        assert report['sample']['justification'] == {'declared':'left','effective':'right'}
                assert report['invalidParts'] == int(not valid) and valid == record['valid']
        records.append(record)
    assert len(records)==196
    for key in OM:
        for family in 'ST':
            matching = [r for r in records if r['family']==family and key in r['ids']]
            assert any(r['xsd'] for r in matching)
            assert any(not r['xsd'] for r in matching)
            if int(key[-3:]) >= 83:
                assert any(r['valid'] for r in matching)
            else:
                assert all(not r['valid'] for r in matching)
    print(counts)
    (output / 'standard-math-properties.json').write_text(json.dumps(
        dict(counts=counts,bindings=bindings,records=records),ensure_ascii=False,separators=(',',':'))+'\n')
