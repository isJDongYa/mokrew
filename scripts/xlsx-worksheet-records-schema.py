# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Probe complete SML parts with Ecma-376 and the unmodified 2026 attachments."""
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
import sys

from lxml import etree as ET
import xmlschema

profile = sys.argv[3]
folder = 'schema1' if profile == 'strict' else 'schema4'
old, new = [Path(base) / folder / 'sml.xsd' for base in sys.argv[1:3]]
parser = ET.XMLParser(resolve_entities=False, no_network=True)
source = ET.parse(str(old), parser)
schema = ET.XMLSchema(source)
edition = xmlschema.XMLSchema10(str(new), validation='lax', allow='local', use_fallback=False)
diagnostics = [e.message for e in edition.all_errors]
assert len(diagnostics) == 7 and sum('xml:space' in m for m in diagnostics) == 5, diagnostics
assert all(sum('default value ' + repr(v) in d for d in diagnostics) == 1 for v in ('true', 'false'))
xs = '{http://www.w3.org/2001/XMLSchema}'
root = source.getroot()
ns = '{' + root.get('targetNamespace') + '}'
rel = '{' + root.nsmap['r'] + '}'
types = {n.get('name'): n for n in root if n.get('name')}
updated = {n.get('name'): n for n in ET.parse(str(new), parser).getroot() if n.get('name')}
targets = {'CT_' + name for name in '''CellSmartTag CellSmartTagPr CellSmartTags CellWatch CellWatches
    DefinedName DefinedNames Hyperlink Hyperlinks IgnoredError IgnoredErrors InputCells ProtectedRange
    ProtectedRanges Scenario Scenarios SmartTags WebPublishItem WebPublishItems TextPr'''.split()}
rows = {}
defaults = {}
variants = []
known = set()
spaces = []


def check(node, host, label, valid=True):
    xml = ET.tostring(node, encoding='unicode')
    assert schema.validate(node) == valid, (host, label, str(schema.error_log))
    err = next(edition.iter_errors(xml, use_defaults=False), None)
    if label.startswith('space-') or host == 'CT_DefinedName' and label == 'unknown attribute':
        # Missing xml:space declaration prevents a conclusive 2026 verdict.
        spaces.append([label, None if err is None else err.reason])
    else:
        assert (err is None) == valid, (host, label, str(err)[:500])
    row = rows.setdefault(host, dict(valid=0, invalid=0, locations=[]))
    row['valid' if valid else 'invalid'] += 1
    variants.append([path, host, label, xml, valid])


def attributes(t, decls=types):
    return {a.get('name') or a.get('ref'): a for a in decls[t].iter(xs + 'attribute')}


def attrs(node, elem, host):
    saved = dict(elem.attrib)

    def restore():
        elem.attrib.clear()
        elem.attrib.update(saved)

    fields = attributes(host)
    defaults[host] = {k: a.get('default') for k, a in fields.items() if a.get('default') is not None}
    for key, rule in fields.items():
        if rule.get('use') != 'required':
            elem.attrib.pop(rel + 'id' if key == 'r:id' else key, None)
    check(node, host, 'required only')
    restore()
    values = {'xsd:string': 'Test', 'xsd:boolean': 'true', 'xsd:unsignedInt': '1', 's:ST_Xstring': 'Test',
              'ST_Ref': 'A1:A2', 'ST_Sqref': 'A1 C5', 'ST_NumFmtId': '2',
              'ST_FileType':'lin','ST_Qualifier':'singleQuote',
              'xsd:base64Binary': 'QUJD', 'ST_UnsignedShortHex': '0012', 'r:id': 'rTest'}
    for key, rule in fields.items():
        name = rel + 'id' if key == 'r:id' else key
        if name not in elem.attrib:
            elem.set(name, values[rule.get('type') or rule.get('ref')])
    check(node, host, 'all attributes')
    restore()
    bad = {'xsd:boolean': 'on', 'xsd:unsignedInt': '-1', 'ST_NumFmtId': '4294967296',
           'ST_Qualifier':'bad','ST_FileType':'bad','xsd:base64Binary': 'AB=Z', 'ST_UnsignedShortHex': 'ZX00', 'ST_WebSourceType': 'web'}
    for key, rule in fields.items():
        name = rel + 'id' if key == 'r:id' else key
        kind = rule.get('type')
        if rule.get('use') == 'required':
            del elem.attrib[name]
            check(node, host, 'missing ' + key, False)
        if kind in bad:
            elem.set(name, bad[kind])
            check(node, host, 'invalid ' + key, False)
        if kind == 'xsd:unsignedInt':
            for test in ('0', '+007', '4294967295', '4294967296'):
                elem.set(name, test)
                check(node, host, key + '=' + test, int(test) <= 0xffffffff)
        if kind in ('ST_WebSourceType', 'ST_FileType', 'ST_Qualifier'):
            for option in types[kind].iter(xs + 'enumeration'):
                elem.set(name, option.get('value'))
                check(node, host, key + '=' + option.get('value'))
        restore()
    if host == 'CT_TextPr':
        elem.set('codePage', '65001')
        check(node, host, 'codePage', profile == 'transitional')
        restore()
    if host == 'CT_ProtectedRange':
        for key, value in [('password', 'ABCD'), ('securityDescriptor', 'D:(A;;GR;;;BU)')]:
            elem.set(key, value)
            check(node, host, 'legacy ' + key, profile == 'transitional')
            restore()


def structure(node, elem, host, rules):
    oldtext = elem.text
    elem.text = '1+2'
    check(node, host, 'simple text', host == 'CT_DefinedName')
    elem.text = oldtext
    elem.set('unexpected', 'yes')
    check(node, host, 'unknown attribute', False)
    del elem.attrib['unexpected']
    ET.SubElement(elem, ns + 'invalid')
    check(node, host, 'invalid child', False)
    del elem[-1]
    if not rules:
        return
    original = list(elem)
    del elem[:]
    check(node, host, 'empty', all(r.get('minOccurs') == '0' for r in rules.values()))
    elem.extend(original)
    seen = set()
    for child in original:
        k = ET.QName(child).localname
        if k in seen:
            continue
        seen.add(k)
        clone = deepcopy(child)
        elem.insert(elem.index(child), clone)
        check(node, host, 'repeated ' + k, rules[k].get('maxOccurs', '1') != '1')
        elem.remove(clone)
    if 'extLst' in rules and 'extLst' in seen:
        tail = elem[-1]
        elem.insert(0, tail)
        check(node, host, 'out-of-order extLst', False)
        elem.append(tail)


# W3C XML Schema 1.0 Part 2 built-in datatypes, including anySimpleType.
xml_types = sorted("""anySimpleType string boolean decimal float double duration dateTime time date gYearMonth
    gYear gMonthDay gDay gMonth hexBinary base64Binary anyURI QName NOTATION normalizedString token language
    NMTOKEN NMTOKENS Name NCName ID IDREF IDREFS ENTITY ENTITIES integer nonPositiveInteger negativeInteger
    long int short byte nonNegativeInteger unsignedLong unsignedInt unsignedShort unsignedByte positiveInteger""".split())
assert len(xml_types) == 45 and all(k in xmlschema.XMLSchema10.builtin_types() for k in xml_types)
assert types['ST_XmlDataType'].find(xs+'restriction').get('base') == 'xsd:string'


def walk(node, elem, host, location):
    if host not in types:
        return
    rules = {e.get('name'): e for e in types[host].iter(xs + 'element') if e.get('name')}
    if host in ('CT_XmlPr','CT_XmlColumnPr') and (host, location) not in known:
        known.add((host, location))
        assert attributes(host)['xmlDataType'].get('type') == 'ST_XmlDataType'
        original = elem.get('xmlDataType')
        for name in xml_types + ['userDefined']:
            elem.set('xmlDataType', name)
            check(node, 'ST_XmlDataType', host + ' ' + name)
        del elem.attrib['xmlDataType']
        check(node, 'ST_XmlDataType', host + ' missing type', False)
        elem.set('xmlDataType', original)
        rows['ST_XmlDataType']['locations'].append(location+'@xmlDataType')
    if host in targets and (host, location) not in known:
        known.add((host, location))
        check(node, host, location)
        rows[host]['locations'].append(location)
        attrs(node, elem, host)
        structure(node, elem, host, rules)
    for child in elem:
        key = ET.QName(child).localname
        if key in rules and child.tag == ns + key:
            walk(node, child, rules[key].get('type'), location + '/' + key)


mce = []
for label, path, xml in json.load(sys.stdin):
    part = ET.fromstring(xml.encode(), parser)
    name = ET.QName(part).localname
    # Independent, narrow P3 projection for the authored validation UID.
    # Do not erase undeclared namespaces or arbitrary source attributes.
    ignorable = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'
    if ignorable in part.attrib:
        revision = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision'
        assert {part.nsmap[p] for p in part.get(ignorable).split()} == {revision}
        del part.attrib[ignorable]
        fields = part.findall(ns+'dataValidations/'+ns+'dataValidation')
        assert len(fields) == 1 and fields[0].get('{'+revision+'}uid')
        mce.append([path,label,fields[0].attrib.pop('{'+revision+'}uid')])
    check(part, 'part/' + name, label, not label.startswith('space-'))
    if label in ('source', 'edited'):
        walk(part, part, types[name].get('type'), name)
assert targets <= rows.keys(), targets - rows.keys()
assert len(rows['CT_WebPublishItems']['locations']) == len(rows['CT_WebPublishItem']['locations']) == 2
assert attributes('CT_InputCells')['numFmtId'].get('default') is None
assert attributes('CT_InputCells', updated)['numFmtId'].get('default') == '0'
assert 'xml:space' not in attributes('CT_DefinedName') and 'xml:space' in attributes('CT_DefinedName', updated)
assert len(rows['ST_XmlDataType']['locations']) == 2
assert len(mce) == 5 and len({r[-1] for r in mce}) == 1
summary = dict(hosts=rows, mce=mce, xmlTypes=xml_types, defaults=defaults, diagnostics=diagnostics, space=spaces,
               ecma=sha256(old.read_bytes()).hexdigest(), iso=sha256(new.read_bytes()).hexdigest())
print(json.dumps([summary, variants], ensure_ascii=False))
