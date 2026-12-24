# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Generate minimal parent types for every direct reference and extension-list slot.

Wrappers import the unchanged local declarations. They permit testing a type
that has no global element, without treating a synthetic parent as an XLSX
file. Revalidate each wrapper after a native XML AST edit.
"""
from pathlib import Path
from copy import deepcopy
import json
import sys

from lxml import etree as ET
import xmlschema

old, new = [Path(base) / ('schema1' if sys.argv[3] == 'strict' else 'schema4') / 'sml.xsd'
            for base in sys.argv[1:3]]
xs = '{http://www.w3.org/2001/XMLSchema}'
parser = ET.XMLParser(no_network=True, resolve_entities=False)
root = ET.parse(str(old), parser).getroot()
ns = root.get('targetNamespace')
nsmap = root.nsmap
main = '{' + ns + '}'
rel = '{' + nsmap['r'] + '}'
xdr = '{' + nsmap['xdr'] + '}'
types = {n.get('name'): n for n in root if n.get('name')}
updated = {n.get('name'):n for n in ET.parse(str(new), parser).getroot() if n.get('name')}
wanted = {'ST_Ref', 'ST_Sqref', 'ST_CellRef', 'ST_Formula', 'CT_ExtensionList'}
slots = []
for owner, definition in types.items():
    for node in definition.iterdescendants():
        t = node.get('type') or node.get('base')
        if t in wanted:
            kind = ET.QName(node).localname
            assert kind in ('attribute', 'element', 'extension')
            slots.append((owner, kind, node.get('name'), t))

def wrapper(file):
    definition = ET.Element(xs + 'schema', nsmap={'xsd': xs[1:-1], 's': ns}, targetNamespace=ns)
    ET.SubElement(definition, xs + 'include', schemaLocation=file.resolve().as_uri())
    for t in sorted({owner for owner, *_ in slots}):
        if file == new and t == 'CT_Macrosheet':
            continue
        ET.SubElement(definition, xs + 'element', name='probe_' + t, type='s:' + t)
    return definition


legacy = ET.XMLSchema(wrapper(old))
edition = xmlschema.XMLSchema10(ET.tostring(wrapper(new)), validation='lax', allow='local', use_fallback=False)
assert not edition.all_errors, [x.message for x in edition.all_errors]
assert len(edition.includes)==1 and len(next(iter(edition.includes.values())).all_errors)==7
examples = {'ST_CellRef': 'B3', 'ST_Ref': 'B3:C4', 'ST_Sqref': 'A1 B3:C4', 'ST_Formula': 'SUM(B3:C4)'}
examples.update({'s:ST_Guid': '{03243E53-5161-4789-B6F2-03CF8B2BBEB8}', 'ST_XmlDataType': 'string',
                 'ST_RefA': '$B$3', 'xsd:dateTime': '2026-09-01T12:00:00Z', 's:ST_Xstring': 'Entry', 'r:id': 'rProbe'})


def value(key):
    if key in examples:
        return examples[key]
    if key in types:
        choice = next(types[key].iter(xs + 'enumeration'), None)
        if choice is not None:
            return choice.get('value')
    return '1'


def populate(obj, typ, slot=None):
    if typ not in types or typ.startswith('ST_'):
        obj.text = value(typ)
        return
    t = types[typ]
    fields = list(t.iter(xs + 'attribute'))
    for group in t.iter(xs + 'attributeGroup'):
        fields.extend(types[group.get('ref')].iter(xs + 'attribute'))
    extra = {a.get('name') for a in updated.get(typ, t).iter(xs+'attribute') if a.get('use')=='required'}
    for a in fields:
        key = a.get('name') or a.get('ref')
        if a.get('use') == 'required' or key in extra or key == slot:
            obj.set(rel+'id' if key == 'r:id' else key, value(a.get('type') or a.get('ref')))
    if list(t.iter(xs + 'simpleContent')):
        obj.text = examples['ST_Formula']
    for group in t:
        if group.tag in (xs + 'sequence', xs + 'choice'):
            particles(obj, group, slot)


def particles(obj, group, slot):
    choice = group.tag == xs + 'choice'
    for child in group:
        if child.tag == xs + 'choice':
            if child.get('minOccurs') != '0' or slot in [r.get('name') for r in child]:
                particles(obj, child, slot)
            continue
        if child.tag != xs + 'element':
            continue
        key = child.get('name')
        if choice and slot in [r.get('name') for r in group if r.get('name')] and key != slot:
            continue
        if child.get('minOccurs') == '0' and key != slot and not choice:
            continue
        if child.get('ref'):
            marker = ET.SubElement(obj, xdr + child.get('ref').split(':')[1])
            for part in ('col', 'colOff', 'row', 'rowOff'):
                ET.SubElement(marker, xdr + part).text = '0'
        else:
            elem = ET.SubElement(obj, main + key)
            if key == 'extLst':
                for index, uri in enumerate(('urn:probe:one', None, 'urn:probe:one')):
                    item = ET.SubElement(elem, main + 'ext')
                    if uri is not None:
                        item.set('uri', uri)
                    payload = ET.SubElement(item, '{urn:test:inert}payload', nsmap={'p': 'urn:test:inert'})
                    payload.text = 'raw' + str(index)
            else:
                populate(elem, child.get('type'))
        if choice:
            break


def xml(node):
    return ET.tostring(node, encoding='unicode')


incoming = json.load(sys.stdin)
cases = []
for owner, kind, name, target in slots:
    probe = ET.Element(main + 'probe_' + owner, nsmap=nsmap)
    populate(probe, owner, name)
    label = owner + '/' + (name or '#text')
    results = {}

    def check(node, description, valid=True):
        assert legacy.validate(node) == valid, (label, description, str(legacy.error_log), xml(node)[:400])
        if owner != 'CT_Macrosheet':
            err = next(edition.iter_errors(xml(node), use_defaults=False), None)
            assert (err is None) == valid, (label, description, str(err)[:420])
        results[description] = valid

    check(probe, 'source')
    if target == 'CT_ExtensionList':
        for mode in ('empty', 'missingPayload', 'extraPayload', 'wrongChild', 'wrongParentOrder', 'knownInvalidPayload'):
            node = deepcopy(probe)
            extensions = node.find(main + name)
            if mode == 'empty':
                del extensions[:]
            elif mode == 'missingPayload':
                del extensions[0][:]
            elif mode == 'extraPayload':
                extensions[0].append(deepcopy(extensions[1][0]))
            elif mode == 'wrongChild':
                ET.SubElement(extensions, main + 'other')
            elif mode == 'wrongParentOrder':
                if len(node) < 2:
                    continue
                node.insert(0, extensions)
            elif mode == 'knownInvalidPayload':
                extensions[0][0].tag = main + 'workbook'
            check(node, mode, mode == 'empty')
    else:
        invalid = deepcopy(probe)
        if kind == 'attribute':
            invalid.set(name, 'bad!' if target != 'ST_Formula' else 'SUM(')
        elif kind == 'element':
            invalid.find(main + name).text = 'SUM('
        else:
            invalid.text = 'SUM('
        check(invalid, 'lexicalStringAccepted')
    if incoming:
        saved = ET.fromstring(incoming[label].encode(), parser)
        check(saved, 'nativeEdit')
    cases.append(dict(owner=owner, kind=kind, name=name, target=target, label=label, checks=results,
                      xml=None if incoming else xml(probe)))
print(json.dumps(cases))
