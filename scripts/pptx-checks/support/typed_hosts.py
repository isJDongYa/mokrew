# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
from functools import lru_cache
from hashlib import sha256
import json

from lxml import etree as xml
import xmlschema

def write(file, data):
    file.write_text(json.dumps(data, ensure_ascii=False, separators=(',', ':')) + '\n')

def read(path):
    return json.loads(path.read_text())

def digest(data):
    return sha256(data).hexdigest()

class Annexes:
    def __init__(self, schemas):
        self.schema_files = {}
        for edition in ('ES', 'ET', 'IS', 'IT'):
            self.schema_files[edition] = {
                xml.parse(file).getroot().get('targetNamespace'): file
                for file in (schemas / edition).glob('*.xsd')
            }

    @lru_cache(maxsize=60)
    def model(self, profile, namespace):
        return xmlschema.XMLSchema10(self.schema_files[profile][namespace],
                                     allow='local', defuse='always', use_fallback=False)

    @lru_cache(maxsize=100)
    def validator(self, profile, namespace):
        return xml.XMLSchema(xml.parse(self.schema_files[profile][namespace], xml.XMLParser(no_network=True, resolve_entities=False)))

def validation_errors(schema, root, **hooks):
    resource = xmlschema.XMLResource(root, allow="local", defuse="always")
    return [{"path": item.path, "reason": item.reason}
            for item in schema.iter_decode(resource, validation="lax", use_defaults=False, use_location_hints=False, **hooks)
            if isinstance(item, xmlschema.XMLSchemaValidationError)]

def position(node):
    indexes = []
    while (parent := node.getparent()) is not None:
        indexes.append([item for item in parent if isinstance(item.tag, str)].index(node))
        node = parent
    return indexes[::-1]

def resolve(root, route):
    node = root
    for index in route:
        node = [child for child in node if isinstance(child.tag, str)][index]
    return node

def walk_typed(schema, root, visit):
    """Resolve active declarations in context, including local and anonymous types."""
    stack = []

    def enter(element, declaration):
        stack.append((element, declaration))

    def bind(data, declaration, active):
        element, parent = stack.pop()
        assert element.tag == data.tag and declaration is parent
        if active is None:
            return data

        def add(kind, name, attr=None):
            visit(element, active, kind, name, attr)

        if declaration.is_global() or declaration.ref is not None:
            add('element', element.tag)
        if active.is_simple():
            add('simpleType', active.name)
        else:
            add('complexType', active.name)
            for name, attribute in active.attributes.items():
                if not name or name not in element.attrib:
                    continue
                add('simpleType', attribute.type.name, name)
                if attribute.is_global() or attribute.ref is not None:
                    add('attribute', name, name)
        return data

    errors = validation_errors(schema, root, validation_hook=enter, element_hook=bind)
    if not errors:
        assert not stack
    return errors
