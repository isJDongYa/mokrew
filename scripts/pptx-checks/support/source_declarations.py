# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Map active schema components back to published XSD lines and authored XML paths."""
from collections import Counter
from copy import deepcopy
from functools import lru_cache
from pathlib import Path
from urllib.parse import unquote, urlsplit
from xml.parsers import expat
from zipfile import ZipFile

from lxml import etree as xml
from xmlschema.validators import XsdAttribute

from typed_hosts import digest, validation_errors
from typed_probes import parse
from vml_hosts import FX, V, O

XS = '{http://www.w3.org/2001/XMLSchema}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
LANG = '{http://www.w3.org/XML/1998/namespace}lang'


def paths(root):
    result = {}

    def visit(node, path):
        result[node] = path
        numbers = Counter()
        for child in node:
            if isinstance(child.tag, str):
                numbers[child.tag] += 1
                visit(child, f'{path}/{child.tag}[{numbers[child.tag]}]')

    visit(root, f'/{root.tag}[1]')
    return result


def locations(name, raw):
    # lxml reports the ending line of a multi-line start tag. The archived
    # declaration address refers to the opening line in the published XSD.
    root = parse(raw)
    parser = expat.ParserCreate(namespace_separator='}')
    parser.SetParamEntityParsing(expat.XML_PARAM_ENTITY_PARSING_NEVER)
    positions = []
    parser.StartElementHandler = lambda tag, attrs: positions.append((tag, parser.CurrentLineNumber))
    parser.Parse(raw, True)
    result = {}
    hash_ = digest(raw)
    for (node, position), (tag, line) in zip(paths(root).items(), positions, strict=True):
        assert node.tag == ('{' + tag if '}' in tag else tag)
        context = next((n.get('name') for n in node.iterancestors() if n.get('name')), None)
        result[node] = dict(xsd=name, xsdSha256=hash_, line=line, position=position, context=context, xsdTag=node.tag)
    return result


class Publisher:
    def __init__(self, installed, official, annexes):
        self.raw = {}
        self.tag_ends = {}
        self.end_line_observations = []
        self.annexes = annexes
        for family in ('Strict', 'Transitional'):
            path = installed / ('OfficeOpenXML-XMLSchema-' + family + '.zip')
            key = 'E' + family[0]
            assert digest(path.read_bytes()) == official['zipSha256'][key]
            with ZipFile(path) as archive:
                self.raw[key] = {name: archive.read(name) for name in official[key]}
            assert {name: digest(b) for name, b in self.raw[key].items()} == official[key]

    @lru_cache(maxsize=256)
    def mapping(self, profile, schema):
        name = Path(unquote(urlsplit(schema.url).path)).name
        if name not in self.raw[profile]:
            return {}
        published = locations(name, self.raw[profile][name])
        effective = [node for node in schema.root.iter() if isinstance(node.tag, str)]
        result = {}
        for (original, value), current in zip(published.items(), effective, strict=True):
            assert original.tag == current.tag
            for key in ('name', 'ref'):
                assert original.get(key) == current.get(key)
            self.tag_ends[profile, name, value['position']] = original.sourceline
            result[id(current)] = value
        return result

    def location(self, profile, component):
        if component is None or component.schema.url is None:
            return None
        return self.mapping(profile, component.schema).get(id(component.elem))

    def check(self, profile, element, declared, active, witness):
        key = witness['attribute']
        attr = declared.get_attributes(active)[key]
        assert isinstance(attr, XsdAttribute) and attr.use != 'prohibited'
        candidates = [self.location(profile, a) for a in [attr, attr.ref]]
        assert witness['declaration'] in candidates and witness['declaration']['xsdTag'] == XS + 'attribute'
        opening = self.location(profile, declared)
        recorded = witness['elementDeclaration']
        if opening != recorded:
            # Early sidecars use the line of the end of a multi-line start tag.
            # Both positions must belong to the very same published element.
            end = self.tag_ends[profile, opening['xsd'], opening['position']]
            assert recorded == dict(opening, line=end), (opening, recorded)
            self.end_line_observations.append(dict(key=witness['key'], start=opening, end=end))
        assert active.name == witness['activeType'] and attr.type.name == witness['attributeType']
        assert element.get(key) == witness['value']
        lineage = []
        current = active
        while current is not None:
            lineage.append(dict(type=current.name, location=self.location(profile, current)))
            parent = getattr(current, 'base_type', None)
            if parent is None or (getattr(parent, 'attributes', None) or {}).get(key) is not attr:
                break
            current = parent
        assert lineage == witness['lineage']

    def bind(self, root, family, indexes, expected):
        schema_key = 'E' + family[0]
        schema = self.annexes.model(schema_key, xml.QName(root).namespace)
        stack, consumed = [], []
        projected = paths(root)

        def start(element, declared):
            stack.append((element, declared))

        def finish(data, declared, active):
            element, owner = stack.pop()
            assert element.tag == data.tag and owner is declared
            for witness in expected.get(indexes[element], []):
                assert witness['projectedPath'] == projected[element]
                assert witness['key'][0] == family
                self.check(schema_key, element, declared, active, witness)
                consumed.append(witness['key'])
            return data

        errors = validation_errors(schema, root, validation_hook=start, element_hook=finish)
        assert not errors and not stack, errors[:2]
        return consumed

    def office(self, root, family, expected):
        physical = paths(root)
        if root.tag != 'xml':
            return self.bind(root, family, physical, expected)
        # An unqualified legacy drawing envelope carries individually typed
        # VML roots. Only the source fixture's declared annotation is ignorable.
        assert family == 'Transitional' and not (root.text or '').strip()
        if root.attrib:
            assert dict(root.attrib) == {MC + 'Ignorable': 'fx'} and root.nsmap['fx'] == FX
        consumed = []
        for node in root:
            uri = xml.QName(node).namespace
            assert not (node.tail or '').strip()
            if uri == FX:
                assert root.get(MC + 'Ignorable') == 'fx' and node.tag == '{' + FX + '}fixtureAnnotation'
                continue
            assert uri in (V, O)
            detached = deepcopy(node)
            indexes = {copy: physical[authored] for authored, copy in zip(node.iter(), detached.iter(), strict=True)}
            consumed.extend(self.bind(detached, family, indexes, expected))
        return consumed


class KeywordLanguage:
    """Follow just the two OPC xml:lang declarations. No other DC property is inferred."""
    def __init__(self, archive, installed, official):
        import xmlschema
        name = 'opc-coreProperties.xsd'
        with ZipFile(archive) as source:
            raw = source.read(name)
        assert digest(raw) == official['PK'][name]
        self.items = locations(name, raw)
        self.by_path = {entry['position']: node for node, entry in self.items.items()}
        with ZipFile(installed / 'W3C-XMLSchema.zip') as source:
            xml_xsd = source.read('xml.xsd')
        assert digest(xml_xsd) == official['aux']['xml.xsd']
        schema = xmlschema.XMLSchema10(xml_xsd, allow='local', use_fallback=False, defuse='always')
        self.language = schema.attributes['lang']

    def locate(self, record):
        node = self.by_path[record['position']]
        assert self.items[node] == record
        return node

    def check(self, element, witness):
        declaration = self.locate(witness['elementDeclaration'])
        assert declaration.tag == XS + 'element' and declaration.get('name') == xml.QName(element).localname
        assert xml.QName(element).namespace == declaration.getroottree().getroot().get('targetNamespace')
        reference = self.locate(witness['declaration'])
        assert reference.tag == XS + 'attribute' and reference.get('ref') == 'xml:lang'
        [binding] = witness['lineage']
        owner = self.locate(binding['location'])
        assert owner.tag == XS + 'complexType' and owner.get('name') == declaration.get('type')
        assert owner in list(reference.iterancestors())
        assert binding['type'] == witness['activeType'] == '{' + xml.QName(element).namespace + '}' + owner.get('name')
        assert witness['attribute'] == self.language.name == LANG
        assert self.language.type.name == witness['attributeType']
        assert self.language.is_valid(element.attrib[LANG])
        assert witness['projectedPath'] == witness['path']
