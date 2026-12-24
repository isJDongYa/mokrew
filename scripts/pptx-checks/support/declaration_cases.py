# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Positive and negative witnesses for a resolved XSD declaration."""
from copy import deepcopy
from lxml import etree as xml
import xmlschema

DECLARATIONS = '规范条款与值域.json'
SOURCES = '源包与编译.json'

def lexical_values(kind):
    members = getattr(kind, 'member_types', ())
    if members:
        return list(dict.fromkeys(value for member in members for value in lexical_values(member)))
    if kind.enumeration:
        return [str(value) for value in kind.enumeration] + ['unknown-audit-value']
    if kind.local_name == 'boolean':
        return ['1', '0', 'true', 'false', 'yes']
    lower, upper = getattr(kind, 'min_value', None), getattr(kind, 'max_value', None)
    if lower is not None or upper is not None:
        return list(dict.fromkeys(str(value) for endpoint in (lower, upper) if isinstance(endpoint, int)
                                  for value in [endpoint-1, endpoint, endpoint+1])) + ['invalid']
    local = kind.local_name or ''
    if 'Percentage' in local or 'Percent' in local:
        return ['-101%', '-100%', '-1%', '0%', '0.5%', '100%', '101%', '500%', '501%', '1.456%', 'invalid']
    if 'HexColor' in local:
        return ['000000', 'abcdef', 'FFFFFF', '11111', 'ff00zz', '00000000']
    if 'Guid' in local:
        return ['{01234567-89AB-CDEF-8123-0123456789AB}', '12345']
    if 'Measure' in local:
        return ['0mm', '-1.5pt', '3in', '1px', 'none']
    if local in ['double', 'float']:
        return ['-1e4', '0', '1.234E+3', 'INF', '-INF', 'NaN', 'invalid']
    if local in ['dateTime']:
        return ['2000-02-29T00:00:00Z', '2026-01-01T23:59:59+08:00', '2001-02-29T00:00:00Z']
    if local in ['date']:
        return ['2000-02-29', '2001-02-29']
    if local in ['base64Binary']:
        return ['', 'VkFMSUQ=', '%broken']
    if local in ['hexBinary']:
        return ['00', 'ABCD', '123']
    return ['', '  文稿 & A  ', '0', 'invalid']

class IncompleteModel(Exception):
    """An unsupported particle is evidence of a gap, never a passing case."""

def atom(kind):
    candidates = ['1', '0', '10', '50%', '000000', '00000000', 'en-US', 'rId1', 'A', '']
    for value in list(lexical_values(kind)) + candidates:
        if value not in ('invalid', 'unknown-audit-value', 'INF', 'NaN', '-INF') and kind.is_valid(value):
            return value
    raise IncompleteModel('no legal sample for ' + str(kind))

def sample_particle(particle, stack=()):
    """Make the shortest finite witness by following element and group refs."""
    if len(stack) > 24 or particle in stack:
        raise IncompleteModel('cyclic required particle')
    stack = stack + (particle,)
    if isinstance(particle, xmlschema.validators.XsdElement):
        node = xml.Element(particle.name)
        kind = particle.type
        if kind.is_simple():
            node.text = atom(kind)
        else:
            for name, attr in kind.attributes.items():
                if name is not None and attr.use == 'required':
                    node.set(name, attr.fixed if attr.fixed is not None else atom(attr.type))
            if kind.has_simple_content():
                node.text = atom(kind.simple_type)
            elif kind.model_group is not None and kind.model_group.min_occurs:
                for child in sample_particle(kind.model_group, stack) * kind.model_group.min_occurs:
                    node.append(deepcopy(child))
        return [node]
    if not isinstance(particle, xmlschema.validators.XsdGroup):
        raise IncompleteModel('wildcard or unsupported particle')
    if particle.model == 'choice':
        for option in particle:
            try:
                return sample_particle(option, stack) * option.min_occurs if option.min_occurs else []
            except IncompleteModel:
                continue
        raise IncompleteModel('choice without a finite branch')
    nodes = []
    for child in particle:
        if child.min_occurs:
            nodes.extend(sample_particle(child, stack) * child.min_occurs)
    return nodes

def content_cases(group):
    """Expand the actual parent context for a local particle's cardinalities.

    A nested choice can be repeated inside a parent. Independent validation
    decides whether the resulting sequence is legal, including cases where
    a local overflow is accepted as a second occurrence of an outer group.
    """
    samples = {}
    seen = set()

    def sample(part):
        if part not in samples:
            samples[part] = sample_particle(part)
        return samples[part]

    def repeat(part, n):
        if n > 100:
            raise IncompleteModel('finite bound too large for a minimal sample')
        return sample(part) * n if n else []

    def variants(part):
        low, high = part.min_occurs, part.max_occurs
        counts = [0, 1, max(0, low - 1), low, low + 1]
        counts.extend([high, high + 1] if high is not None else [max(2, low + 1)])
        for count in dict.fromkeys(counts):
            yield repeat(part, count), low <= count and (high is None or count <= high)
        if isinstance(part, xmlschema.validators.XsdElement):
            return
        if not isinstance(part, xmlschema.validators.XsdGroup):
            raise IncompleteModel('wildcard')
        if part in seen:
            raise IncompleteModel('recursive group')
        seen.add(part)
        rest = repeat(part, max(0, low - 1))
        if part.model == 'choice':
            for branch in part:
                for items, legal in variants(branch):
                    yield items + rest, legal
            if len(part) > 1:
                pair = repeat(part[0], max(1, part[0].min_occurs)) + repeat(part[1], max(1, part[1].min_occurs))
                yield pair + rest, False
        else:
            required = [repeat(child, child.min_occurs) for child in part]
            complete = []
            for i, child in enumerate(part):
                prefix = sum(required[:i], [])
                suffix = sum(required[i+1:], []) + rest
                for items, legal in variants(child):
                    yield prefix + items + suffix, legal
                complete.extend(repeat(child, max(1, child.min_occurs)))
            if complete:
                yield complete + rest, True
                if len({child.tag for child in complete}) > 1:
                    yield complete[::-1] + rest, part.model == 'all'
        seen.remove(part)

    produced = set()
    for children, expected in variants(group):
        wrapper = xml.Element('content')
        for node in children:
            wrapper.append(deepcopy(node))
        payload = xml.tostring(wrapper, encoding='unicode')
        if payload not in produced:
            produced.add(payload)
            yield payload, expected

def assign(node, operation, key, value):
    if operation == 'field':
        if key is None:
            node.text = value
        elif value is None:
            node.attrib.pop(key, None)
        else:
            node.set(key, value)
    elif operation == 'rename':
        node.tag = '{' + xml.QName(node).namespace + '}unregisteredWitness'
    elif operation == 'content':
        node[:] = list(xml.fromstring(value.encode('utf-8')))
    elif operation == 'nested':
        node.append(deepcopy(node))
    elif operation == 'order':
        node[:] = list(reversed(list(node)))
    elif operation == 'count':
        children = [child for child in node if child.tag == key]
        at = node.index(children[0]) if children else len(node)
        for child in children:
            node.remove(child)
        for _ in range(int(value)):
            node.insert(at, deepcopy(children[0]) if children else xml.Element(key))
    else:
        raise ValueError(operation)
