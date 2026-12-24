# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Resolve real declaration hosts, then ask the independent validators about one change at a time."""
from copy import deepcopy
import json
from lxml import etree as xml
import xmlschema

from declaration_cases import assign, content_cases, lexical_values
from typed_hosts import digest, walk_typed


def parse(payload):
    root = xml.fromstring(payload, xml.XMLParser(no_network=True, resolve_entities=False))
    assert not root.getroottree().docinfo.doctype
    return root


def stable(node):
    return (node.tag, sorted(node.attrib.items()), node.text or '',
            [stable(child) for child in node if isinstance(child.tag, str)])


class Document:
    def __init__(self, root, annexes, family):
        self.root = root
        ns = xml.QName(root).namespace
        self.schema = annexes.model('E' + family, ns)
        self.validators = [annexes.validator(edition + family, ns) for edition in 'EI']
        for validator in self.validators:
            validator.assertValid(root)
        self.active = {}

        def collect(element, component, kind, name, attribute):
            self.active.setdefault((kind, name), []).append((element, attribute))

        errors = walk_typed(self.schema, root, collect)
        assert not errors, errors[:2]

    def fields(self, kind, owner):
        result = {}
        for node, attr in self.active.get((kind, owner), []):
            key = (node.getroottree().getpath(node), attr)
            assert key not in result
            value = node.get(attr) if attr else node.text if kind == 'simpleType' else stable(node)
            result[key] = digest(json.dumps(value, ensure_ascii=False, separators=(',', ':')).encode('utf-8'))
        return result

    def evaluate(self, element, operation, key, value):
        changed = deepcopy(element)
        assign(changed, operation, key, value)
        parent = element.getparent()
        if parent is not None:
            parent.replace(element, changed)
        try:
            valid = [v.validate(changed if parent is None else self.root) for v in self.validators]
            return valid
        finally:
            if parent is not None:
                parent.replace(changed, element)

    def probes(self, element, kind, owner, attribute=None):
        assert (element, attribute) in self.active[kind, owner]
        cases = {}

        def add(operation, key, value, expected=None):
            signature = operation, key, value
            if signature not in cases:
                cases[signature] = self.evaluate(element, *signature)
            # The content model comes from the ECMA declarations. Independently
            # retain the ISO result, including edition-specific differences.
            valid = cases[signature][0]
            assert expected is None or expected == valid, (owner, signature, expected, valid)
            return valid

        def field(key, domain):
            values = [add('field', key, value) for value in lexical_values(domain)]
            assert any(values), (owner, key, 'no legal value')
            if not domain.enumeration and getattr(domain, 'patterns', None) is not None:
                assert not all(values), (owner, key, 'no rejected pattern')

        add('field', 'invalidWitnessAttribute', 'bad', False)
        if kind == 'element':
            add('rename', '', None, False)
            add('nested', '', None, False)
        elif kind in ('simpleType', 'attribute'):
            if attribute:
                add('field', attribute, None)
            component = self.schema.maps.types[owner] if kind == 'simpleType' else self.schema.maps.attributes[owner].type
            field(attribute, component)
        else:
            assert kind == 'complexType'
            component = self.schema.maps.types[owner]
            for name, attr in component.attributes.items():
                assert name and attr.type is not None, (owner, name)
                assert not name.startswith('{') or name in element.attrib, (owner, name)
                add('field', name, None, attr.use != 'required')
                for literal in (attr.default, attr.fixed):
                    if literal is not None:
                        add('field', name, literal, True)
                field(name, attr.type)
            if component.model_group is not None:
                self.children(component.model_group, element, add)
            elif component.has_simple_content():
                field(None, component.simple_type)
        return [[*signature, *valid] for signature, valid in cases.items()]

    @staticmethod
    def children(group, element, add):
        expand = group.model not in ('sequence', 'all') or (group.min_occurs, group.max_occurs) != (1, 1)
        tags = {child.tag for child in element if isinstance(child.tag, str)}
        for particle in group:
            if not isinstance(particle, xmlschema.validators.XsdElement):
                expand = True
                continue
            if particle.name not in tags and particle.local_name != 'extLst':
                expand = True
                continue
            high = particle.max_occurs
            for n in ([0, 1, 2] if high is None else [0, 1, high, high + 1]):
                if n <= 10:
                    add('count', particle.name, n)
                else:
                    expand = True
        if len(tags) > 1:
            add('order', None, None)
        if expand:
            for content, legal in content_cases(group):
                add('content', '', content, True if legal else None)
