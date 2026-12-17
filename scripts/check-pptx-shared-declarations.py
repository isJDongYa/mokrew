#!/usr/bin/env python3
"""Bind the shared PPTX checklist to active schema-typed hosts, then independently verify actual files.

Use the same environment as check-pptx-xsd-declarations.py (lxml and xmlschema).
All Office schemas are supplied offline; external relationships are never followed.
"""
from base64 import b64encode
from collections import Counter, defaultdict
from copy import deepcopy
from functools import lru_cache
from hashlib import sha256
from importlib.util import module_from_spec, spec_from_file_location
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as xml
import xmlschema

spec = spec_from_file_location("pptx_xsd", Path(__file__).with_name("check-pptx-xsd-declarations.py"))
bridge_module = module_from_spec(spec)
spec.loader.exec_module(bridge_module)
NS = '{http://www.w3.org/2001/XMLSchema}'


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

    def project(self, bridge, payload, profile, part):
        native = bridge_module.read_xml(payload)
        if not bridge_module.uses_mce(native):
            return native
        response = bridge.ask(mode='effective', part=part, base64=b64encode(payload).decode('ascii'),
                              supported=list(self.schema_files[profile]) + ['http://www.w3.org/XML/1998/namespace'])
        if 'error' in response:
            raise ValueError(response['error'])
        return bridge_module.read_xml(response['value']['xml'].encode('utf-8'))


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

    errors = bridge_module.validation_errors(schema, root, validation_hook=enter, element_hook=bind)
    if not errors:
        assert not stack
    return errors


def index_hosts(fixtures, assets, output, annexes):
    declarations = {k: v for k, v in read(assets / '规范条款与值域.json').items() if not k.startswith('PM-')}
    files = {row['id']: row for row in read(assets / '源包与编译.json')['records'] if row.get('inc')}
    identifiers, priority = {}, set()
    for identifier, entry in declarations.items():
        for family, model in entry['model'].items():
            key = family, model['tag'], '{' + model['target'] + '}' + entry['name']
            assert key not in identifiers
            identifiers[key] = identifier
        priority.update(tuple(item['example']) for item in entry.get('byName', {}).values())
    hosts = defaultdict(list)
    notices = []
    candidates = []
    for index, record in files.items():
        file = fixtures / record['name']
        if not file.is_file() or digest(file.read_bytes()) != record['hash']:
            notices.append([index, 'input changed'])
            continue
        with ZipFile(file) as archive:
            for entry in archive.infolist():
                part = entry.filename
                if not part.endswith('.xml') or part.startswith(('xl/', 'word/')) or part == '[Content_Types].xml':
                    continue
                if entry.file_size > 500000:
                    notices.append([index, part, 'large part deferred'])
                    continue
                rank = 0 if (index, part) in priority else 1 if '/xsd-' in record['name'] else 2
                candidates.append((rank, entry.file_size, index, part))
    print('sources', len(files), 'parts', len(candidates), flush=True)
    graphs = {}
    scanned = Counter()
    seen = set()
    with bridge_module.Bridge() as bridge:
        for n, (rank, size, index, part) in enumerate(sorted(candidates)):
            file = fixtures / files[index]['name']
            with ZipFile(file) as archive:
                raw = archive.read(part)
            if digest(raw) in seen:
                continue
            if index not in graphs:
                response = bridge.ask(mode='graph', file=str(file))
                graphs[index] = response.get('value', {})
                if 'error' in response:
                    notices.append([index, 'graph', response['error']])
            graph = graphs[index]
            if part not in graph.get('reachable', []) or graph.get('signed'):
                continue
            family = graph['family'][0]
            profile = 'E' + family
            seen.add(digest(raw))
            try:
                root = annexes.project(bridge, raw, profile, part)
                uri = xml.QName(root).namespace
                if uri not in annexes.schema_files[profile]:
                    continue
                validator = annexes.validator(profile, uri)
                if not validator.validate(root):
                    notices.append([index, part, 'source does not pass ECMA XML schema'])
                    continue
                schema = annexes.model(profile, uri)
                observations = {}

                def observe(element, active, kind, name, attr):
                    item = identifiers.get((family, kind, name))
                    if not item:
                        return
                    identity = item, family
                    if identity not in observations:
                        observations[identity] = [element, attr, 0, active.name]
                    observations[identity][2] += 1

                errors = walk_typed(schema, root, observe)
                if errors:
                    notices.append([index, part, 'typed decode', errors[0]['reason'][:100]])
                    continue
                scanned[profile] += 1
                for key, (node, attr, count, owner) in observations.items():
                    name, family = key
                    values = hosts[name]
                    if sum(1 for a in values if a['family'] == family and a['count'] > 1) >= 3:
                        continue
                    if count == 1 and sum(1 for a in values if a['family'] == family) >= 3:
                        continue
                    values.append(dict(family=family, file=index, part=part, root=root.tag, path=position(node),
                                       xpath=node.getroottree().getpath(node), owner=owner, tag=node.tag,
                                       attribute=attr, count=count, size=size))
            except (ValueError, xml.XMLSyntaxError, xmlschema.XMLSchemaException) as error:
                notices.append([index, part, type(error).__name__, str(error)[:120]])
                continue
            if n % 60 == 0 or n < 5:
                print(n, 'typed', scanned, 'matched', len(hosts), 'warnings', len(notices), flush=True)
            if n % 80 == 0:
                write(output / 'hosts.json', hosts)
    write(output / 'sources.json', {key: dict(name=row['name'], sha256=row['hash']) for key, row in files.items()})
    write(output / 'hosts.json', hosts)
    write(output / 'notices.json', notices)
    print('typed', scanned, 'groups', Counter(k.split('-')[0] for k in hosts), len(hosts), flush=True)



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


def prepare_cases(fixtures, assets, output, annexes):
    records = read(output / 'sources.json')
    declarations = read(assets / '规范条款与值域.json')
    hosts = read(output / 'hosts.json')
    by_source = defaultdict(list)
    for id_, links in sorted(hosts.items()):
        for family in declarations[id_]['model']:
            selected = [item for item in links if item['family'] == family]
            if selected:
                case = min(selected, key=lambda a: (a['count'] == 1, a['size'], a['file']))
                case['references'] = sum(item['count'] for item in selected if item['file'] == case['file'])
                case['declaration'] = id_
                by_source[case['file']].append(case)
    print('sources', len(by_source), flush=True)
    stats = Counter()
    workspace = output / 'plans'
    workspace.mkdir(exist_ok=True)
    with bridge_module.Bridge() as bridge:
        for source, witnesses in sorted(by_source.items()):
            file = fixtures / records[source]['name']
            with ZipFile(file) as archive:
                documents = {}
                for witness in witnesses:
                    id_ = witness['declaration']
                    family = witness['family']
                    entry = declarations[id_]
                    model = entry['model'][family]
                    kind = model['tag']
                    witness.update(kind=kind, name=entry['name'])
                    profile = 'E' + family
                    part = witness['part']
                    if part not in documents:
                        root = annexes.project(bridge, archive.read(part), profile, part)
                        ns = xml.QName(root).namespace
                        schema = annexes.model(profile, ns)
                        validator = annexes.validator(profile, ns)
                        validator.assertValid(root)
                        documents[part] = root, schema, validator
                    root, schema, validator = documents[part]
                    element = resolve(root, witness['path'])
                    assert element.tag == witness['tag']
                    qname = '{' + model['target'] + '}' + entry['name']
                    probes, omissions = [], []
                    unique = set()

                    def probe(operation, key, value, valid=None):
                        signature = (operation, key, value)
                        if signature in unique:
                            return
                        unique.add(signature)
                        parent = element.getparent()
                        test = deepcopy(element)
                        assign(test, operation, key, value)
                        if parent is not None:
                            parent.replace(element, test)
                            try:
                                accepted = validator.validate(root)
                            finally:
                                parent.replace(test, element)
                        else:
                            accepted = validator.validate(test)
                        if valid is not None and valid != accepted:
                            omissions.append([operation, key, value, 'unexpected independent result'])
                        probes.append([operation, key, value, accepted])
                        stats['valid' if accepted else 'invalid'] += 1

                    def field(attribute, type_):
                        key = attribute
                        values = lexical_values(type_)
                        if not values:
                            omissions.append([key, 'unresolved atomic domain'])
                        for value in values:
                            probe('field', key, value)
                        if not any(p[0] == 'field' and p[1] == key and p[2] is not None and p[3] for p in probes):
                            omissions.append([key, 'no generated legal value'])
                        if not type_.enumeration and getattr(type_, 'patterns', None) is not None and not any(
                                p[0] == 'field' and p[1] == key and p[2] is not None and not p[3] for p in probes):
                            omissions.append([key, 'unresolved lexical pattern'])

                    if kind == 'simpleType':
                        field(witness['attribute'], schema.maps.types[qname])
                        if witness['attribute']:
                            probe('field', witness['attribute'], None)
                        probe('field', 'invalidWitnessAttribute', 'bad', False)
                    elif kind == 'attribute':
                        probe('field', witness['attribute'], None)
                        probe('field', 'invalidWitnessAttribute', 'bad', False)
                        field(witness['attribute'], schema.maps.attributes[qname].type)
                    elif kind == 'element':
                        probe('rename', '', None, False)
                        probe('nested', '', None, False)
                        probe('field', 'invalidWitnessAttribute', 'bad', False)
                    else:
                        component = schema.maps.types[qname]
                        probe('field', 'invalidWitnessAttribute', 'bad', False)
                        for name, attr in component.attributes.items():
                            if name is None or attr.type is None:
                                omissions.append(['anyAttribute'])
                                continue
                            if name.startswith('{') and name not in element.attrib:
                                omissions.append([name, 'unbound optional attribute'])
                                continue
                            probe('field', name, None, attr.use != 'required')
                            if attr.default is not None:
                                probe('field', name, attr.default, True)
                            if attr.fixed is not None:
                                probe('field', name, attr.fixed, True)
                            field(name, attr.type)
                        group = component.model_group
                        if group is not None:
                            if group.model not in ('sequence', 'all') or group.min_occurs != 1 or group.max_occurs != 1:
                                omissions.append(['nonlinear group', group.model])
                            for particle in group:
                                if not isinstance(particle, xmlschema.validators.XsdElement):
                                    omissions.append([str(particle), 'particle group'])
                                    continue
                                tag = particle.name
                                if not any(child.tag == tag for child in element) and particle.local_name != 'extLst':
                                    omissions.append([tag, 'no child'])
                                    continue
                                maximum = particle.max_occurs
                                counts = [0, 1, 2] if maximum is None else [0, 1, maximum, maximum + 1]
                                for count in counts:
                                    if count > 10:
                                        omissions.append([tag, 'large finite limit'])
                                        continue
                                    probe('count', tag, count)
                            if len({n.tag for n in element if isinstance(n.tag, str)}) > 1:
                                probe('order', None, None)
                            gaps = [item for item in omissions if item[0] == 'nonlinear group'
                                    or item[-1] in ('particle group', 'no child', 'large finite limit')]
                            if gaps:
                                try:
                                    # Keep direct tests of the original siblings and add
                                    # generated complete contexts for each missing branch.
                                    for content, required_valid in content_cases(group):
                                        probe('content', '', content, True if required_valid else None)
                                except IncompleteModel as error:
                                    omissions.append(['model expansion', str(error)])
                                else:
                                    omissions = [item for item in omissions if item not in gaps]
                        elif component.has_simple_content():
                            field(None, component.simple_type)
                    witness['probes'] = probes
                    witness['omitted'] = omissions
                    stats['witnesses'] += 1
                    if not omissions:
                        stats['unambiguous'] += 1
            write(workspace / (source + '.json'), dict(source=source, file=records[source], witnesses=witnesses))
            print(source, stats, flush=True)
    write(output / 'plan-counts.json', stats)



def stable_node(node):
    """Compare real XML content, ignoring prefix choice and namespace declarations."""
    return (node.tag, sorted(node.attrib.items()), node.text or '',
            [stable_node(child) for child in node if isinstance(child.tag, str)])


def typed_fields(root, annexes, family, identifiers):
    table = defaultdict(dict)

    def visit(node, active, kind, name, attribute):
        item = identifiers.get((kind, name))
        if item is None:
            return
        locator = (node.getroottree().getpath(node), attribute)
        assert locator not in table[item]
        value = node.get(attribute) if attribute else node.text if kind == 'simpleType' else stable_node(node)
        data = json.dumps(value, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
        table[item][locator] = digest(data)

    model = annexes.model('E' + family, xml.QName(root).namespace)
    errors = walk_typed(model, root, visit)
    if errors:
        raise ValueError(str(errors[:2]))
    return table


def compare_hosts(before, after, split):
    results = {}
    for identifier, original in before.items():
        final = after.get(identifier, {})
        common = [location for location in original if location in final]
        changed = [location for location in common if original[location] != final[location]]
        retained = [location for location in common if original[location] == final[location]]
        if not changed:
            continue
        target = changed[0]
        control = retained[0] if retained else target if split else None
        results[identifier] = dict(target=target, before=original[target], after=final[target], control=control,
                                   retained=len(retained), split=split)
    return results


def assess(index, records):
    """Expose exactly what is missing per family. Never edit checklists."""
    coverage = {}
    for key, entry in index.items():
        if key.startswith('PM-'):
            continue
        coverage[key] = dict(name=entry['name'], families={family: dict(missing=['no typed host'])
                                                           for family in entry['model']})
    for source, record in records.items():
        family = record['family']
        declined = {key for row in record['values'] if 'rejectedReference' in row for key, value in row['values']}
        for key, item in record['witnesses'].items():
            missing = []
            if item['omitted']:
                missing.append('unresolved constraint')
            if not item['report']['rejected']:
                missing.append('no negative control')
            if item['kind'] == 'simpleType' and (key in declined or item['name'] == 'ST_RelationshipId'):
                missing.append('reference semantics')
            paths = []
            for group in ('directed', 'grid', 'transfers'):
                for step, action in enumerate(record.get(group, [])):
                    proof = action.get('edited', {}).get(key)
                    if not proof or not proof['control']:
                        continue
                    assert proof['before'] != proof['after']
                    paths.append([group, step])
            if not paths:
                missing.append('no directed write with a second reference')
            coverage[key]['families'][family] = dict(source=source, paths=paths, missing=missing)
    for entry in coverage.values():
        entry['covered'] = bool(entry['families']) and all(not item['missing'] for item in entry['families'].values())
    return coverage


def verify_results(fixtures, assets, output, annexes):
    results = output / 'results'
    index = read(assets / '规范条款与值域.json')
    stats = Counter()
    records = {}
    failures = []
    typed_cache = {}
    validation_cache = {}

    with bridge_module.Bridge() as bridge:
        for plan_path in sorted((output / 'plans').glob('P*.json')):
            plan = read(plan_path)
            source = plan['source']
            file = fixtures / plan['file']['name']
            assert digest(file.read_bytes()) == plan['file']['sha256']
            witnesses = {item['declaration']: item for item in plan['witnesses']}
            assert len(witnesses) == len(plan['witnesses'])
            family = plan['witnesses'][0]['family']
            assert all(item['family'] == family for item in plan['witnesses'])
            inputs = {}
            parts = sorted({w['part'] for w in plan['witnesses']})
            identifiers = defaultdict(dict)
            for key, w in witnesses.items():
                model = index[key]['model'][family]
                identifiers[w['part']][w['kind'], '{' + model['target'] + '}' + w['name']] = key
            with ZipFile(file) as archive:
                for part in parts:
                    root = annexes.project(bridge, archive.read(part), 'E' + family, part)
                    inputs[part] = typed_fields(root, annexes, family, identifiers[part])
            for key, item in witnesses.items():
                original = inputs[item['part']][key]
                assert len(original) == item['count']
                assert (item['xpath'], item['attribute']) in original

            def verify(record, expected):
                file = results / record['file']
                assert digest(file.read_bytes()) == record['sha256']
                stats['files'] += 1
                statuses = {}
                verified = {}
                with ZipFile(file) as archive:
                    for part in sorted(set(expected)):
                        payload = archive.read(part)
                        root = annexes.project(bridge, payload, 'E' + family, part)
                        verified[part] = root
                        uri = xml.QName(root).namespace
                        for edition in ('E', 'I'):
                            profile = edition + family
                            cache = profile, digest(xml.tostring(root))
                            if cache not in validation_cache:
                                if uri not in annexes.schema_files[profile]:
                                    validation_cache[cache] = 'schema not available'
                                else:
                                    validator = annexes.validator(profile, uri)
                                    validation_cache[cache] = None if validator.validate(root) else str(validator.error_log[0])[:270]
                            error = validation_cache[cache]
                            statuses.setdefault(part, {})[profile] = error or True
                            stats[edition + ('_invalid' if error else '_valid')] += 1
                            if error:
                                failures.append([record['file'], part, profile, error])
                record['verified'] = statuses
                return verified

            source_record = dict(file=plan['file'], family=family, witnesses=witnesses)
            records[source] = source_record
            probes = read(results / (source + '-probes.json'))
            assert len(probes) == len(witnesses)
            for p in probes:
                item = witnesses[p['id']]
                assert item['part'] == p['part'] and not p['mismatches']
                assert p['passed'] == sum(bool(probe[-1]) for probe in item['probes'])
                assert p['rejected'] == len(item['probes']) - p['passed']
                item['report'] = p
                stats['xsd_positive'] += p['passed']
                stats['xsd_negative'] += p['rejected']

            saved = read(results / (source + '-preserve.json'))
            assert len(saved) == 2
            for record in saved:
                hosts = verify(record, parts)
                stats['preserve_files'] += 1
                for key, item in witnesses.items():
                    node = resolve(hosts[item['part']], item['path'])
                    assert node.tag == item['tag']
                    original = inputs[item['part']][key][item['xpath'], item['attribute']]
                    value = node.get(item['attribute']) if item['attribute'] else node.text if item['kind'] == 'simpleType' else stable_node(node)
                    current = digest(json.dumps(value, ensure_ascii=False, separators=(',', ':')).encode('utf-8'))
                    assert original == current, (source, key, record['file'])
            source_record['preserve'] = saved

            lexical = results / (source + '-values.json')
            rounds = read(lexical) if lexical.exists() else []
            ledger = defaultdict(list)
            for row in rounds:
                assert 'error' not in row
                for key, value in row['values']:
                    ledger[key].append(value)
                if 'rejectedReference' in row:
                    assert len(row['values']) == 1 and witnesses[key]['name'] == 'ST_ShapeID'
                    stats['rejected_references'] += 1
                    continue
                hosts = verify(row['saved'], [witnesses[key]['part'] for key, value in row['values']])
                stats['value_files'] += 1
                for key, value in row['values']:
                    item = witnesses[key]
                    node = resolve(hosts[item['part']], item['path'])
                    assert node.tag == item['tag']
                    observed = node.get(item['attribute']) if item['attribute'] else node.text or ''
                    assert observed == value, (source, key, row['saved']['file'], observed, value)
                    stats['read_values'] += 1
            for key, item in witnesses.items():
                if item['kind'] == 'simpleType' and item['name'] != 'ST_RelationshipId':
                    expected = [probe[2] for probe in item['probes']
                                if probe[0] == 'field' and probe[1] == item['attribute'] and probe[3]]
                    assert ledger[key] == expected, (source, key, ledger[key], expected)
            source_record['values'] = rounds

            def typed(part, actual, root):
                cache = source, part, actual, digest(xml.tostring(root))
                if cache not in typed_cache:
                    typed_cache[cache] = typed_fields(root, annexes, family, identifiers[part])
                return typed_cache[cache]

            actions = read(results / (source + '-directed.json'))
            for action in actions:
                assert 'error' not in action, action
                if 'unavailable' in action:
                    assert not action['writes']
                    stats['unavailable'] += 1
                    continue
                original = action['part']
                actual = action['actualPart']
                assert len(action['writes']) == 2
                stats['actions'] += 1
                for record in action['writes']:
                    hosts = verify(record, [actual])
                    stats['directed_files'] += 1
                    final = typed(original, actual, hosts[actual])
                    edits = compare_hosts(inputs.get(original, {}), final, actual != original)
                    assert action.setdefault('edited', edits) == edits
                    if actual != original:
                        with ZipFile(file) as initial, ZipFile(results / record['file']) as final_file:
                            assert initial.read(original) == final_file.read(original)
            source_record['directed'] = actions
            grids = results / (source + '-grid.json')
            if grids.exists():
                source_record['grid'] = read(grids)
                assert len(source_record['grid']) == 8
                for row in source_record['grid']:
                    part = row['part']
                    hosts = verify(row, [part])
                    stats['grid_files'] += 1
                    if 'guides' in row['action']:
                        row['edited'] = compare_hosts(inputs[part], typed(part, part, hosts[part]), False)
                    else:
                        guide = next(w for w in witnesses.values() if w['name'] == 'ST_Coordinate32')
                        assert resolve(hosts[part], guide['path']).get('pos') == row['pos']
            transfers = read(results / (source + '-transfer.json'))
            for transfer in transfers:
                assert 'error' not in transfer, transfer
                assert len(transfer['writes']) == 2
                assert transfer['copyId'] != transfer['shapeId']
                stats['object_copies'] += 1
                paths = sorted({field[name] for field in transfer['fields'] for name in ('part', 'target')})
                for record in transfer['writes']:
                    hosts = verify(record, paths)
                    stats['copy_files'] += 1
                    edited = {}
                    for field in transfer['fields']:
                        origin, target = field['part'], field['target']
                        item = witnesses[field['id']]
                        initial = hosts[origin]
                        delivered = hosts[target]
                        primary = resolve(initial, item['path'])
                        pasted = resolve(delivered, field['path'])
                        assert primary.tag == pasted.tag == item['tag']
                        assert primary is not pasted
                        assert field['before'] != field['value']
                        assert ['field', field['key'], field['value'], True] in item['probes']
                        for node, value in ((primary, field['before']), (pasted, field['value'])):
                            actual = node.get(field['key']) if field['key'] else node.text or ''
                            assert actual == value, (source, field['id'], actual, value)
                        control_table = typed(origin, origin, initial)
                        result_table = typed(origin, target, delivered)
                        for key, witness in witnesses.items():
                            if witness['part'] != origin:
                                continue
                            if item['path'][:len(witness['path'])] != witness['path']:
                                continue
                            if witness['kind'] in ('simpleType', 'attribute') and (item['path'] != witness['path']
                                                                    or field['key'] != witness['attribute']):
                                continue
                            relative = len(item['path']) - len(witness['path'])
                            dest = field['path'][:len(field['path']) - relative]
                            if origin == target and dest == witness['path']:
                                continue
                            node = resolve(delivered, dest)
                            assert node.tag == witness['tag']
                            initial_node = resolve(initial, witness['path'])
                            previous = initial_node.getroottree().getpath(initial_node), witness['attribute']
                            current = node.getroottree().getpath(node), witness['attribute']
                            before = inputs[origin][key][witness['xpath'], witness['attribute']]
                            assert control_table[key][previous] == before, (source, key, field)
                            after = result_table[key][current]
                            assert before != after, (source, key, field)
                            edited.setdefault(key, dict(changedBy=field['id'], control=previous, target=current, part=target,
                                                         before=before, after=after))
                        assert field['id'] in edited
                        stats['copied_fields'] += 1
                    assert transfer.setdefault('edited', edited) == edited
            source_record['transfers'] = transfers
            if len(records) % 5 == 0:
                print('verified', len(records), 'files', stats['files'], 'diagnostics', len(failures), flush=True)
            typed_cache.clear()
    coverage = assess(index, records)
    stats['declarations_with_evidence'] = sum(entry['covered'] for entry in coverage.values())
    summary = dict(counts=stats, issues=failures, coverage=coverage, records=records)
    write(output / 'standard-shared.json', summary)
    print(stats, 'diagnostics', len(failures), flush=True)
    assert not failures, failures[:4]


def alternate_cases(fixtures, assets, output, annexes):
    """Look for an editable slide owner when the first hit was e.g. a master."""
    baseline = read(output / 'standard-shared.json')
    hosts = read(output / 'hosts.json')
    sources = read(output / 'sources.json')
    choices = {}
    for key, row in baseline['coverage'].items():
        if row['covered'] or key not in hosts:
            continue
        selected = []
        for family, state in row['families'].items():
            if not state['missing']:
                continue
            if 'source' not in state:
                break
            original = baseline['records'][state['source']]['witnesses'][key]
            options = [link for link in hosts[key] if link['family'] == family
                       and any(category in link['part'] for category in ('/slides/', '/charts/', '/diagrams/'))
                       and link['part'] != original['part']]
            if not options:
                break
            # Prefer smaller archives with the same host; the initial run
            # has already exercised the 160-slide composite deck.
            selected.append(min(options, key=lambda h: ((fixtures / sources[h['file']]['name']).stat().st_size,
                                                         h['size'], h['file'])))
        else:
            if selected:
                choices[key] = selected
    folder = output / 'alternate'
    folder.mkdir(exist_ok=True)
    write(folder / 'hosts.json', choices)
    write(folder / 'sources.json', sources)
    prepare_cases(fixtures, assets, folder, annexes)


def combine_results(output):
    primary = read(output / 'standard-shared.json')
    extra = read(output / 'alternate/standard-shared.json')
    assert not primary['issues'] and not extra['issues']
    primary['batches'] = dict(primary=primary['counts'], alternate=extra['counts'])
    primary['counts'] = Counter(primary['counts']) + Counter(extra['counts'])
    for source, record in extra['records'].items():
        primary['records']['alternate/' + source] = record
    for key, target in primary['coverage'].items():
        for family, secondary in extra['coverage'][key]['families'].items():
            if 'source' not in secondary:
                continue
            secondary['source'] = 'alternate/' + secondary['source']
            first = target['families'][family]
            if first['missing'] and not secondary['missing']:
                target['families'][family] = secondary
                secondary['prior'] = first
            else:
                first['alternate'] = secondary
        target['covered'] = all(not detail['missing'] for detail in target['families'].values())
    total = sum(row['covered'] for row in primary['coverage'].values())
    primary['counts']['declarations_with_evidence'] = total
    write(output / 'standard-shared-combined.json', primary)
    print('combined', primary['counts'])



# The chart facets are regular expressions in the percent-string branches
# and integer ranges in the transitional, unqualified branches.
PERCENT_RANGES = {
    'ST_HPercentWithSymbol': (5, 500), 'ST_DepthPercentWithSymbol': (20, 2000),
    'ST_GapAmountPercent': (0, 500), 'ST_OverlapPercent': (-100, 100),
    'ST_BubbleScalePercent': (0, 300), 'ST_HoleSizePercent': (1, 90),
    'ST_SecondPieSizePercent': (5, 200), 'ST_LblOffsetPercent': (0, 1000),
    'ST_TextBulletSizePercent': (25, 400),
}


def member_domain(kind):
    values = list(lexical_values(kind))
    if kind.local_name in PERCENT_RANGES:
        low, high = PERCENT_RANGES[kind.local_name]
        for bound in (low, high):
            values.extend(str(number) + '%' for number in (bound - 1, bound, bound + 1))
    if kind.local_name in ('ST_FixedPercentage', 'ST_PositiveFixedPercentage'):
        values.extend(['100.99%', '100.999%', '-100.99%', '-100.999%'])
    if kind.local_name == 'ST_UniversalMeasure':
        values.extend(['0.1cm', '10pc', '3pi', '1e3mm'])
    return list(dict.fromkeys(values))


def member_plans(fixtures, assets, output, annexes):
    baseline = read(output / 'standard-shared-combined.json')
    index = read(assets / '规范条款与值域.json')
    identities = {(family, '{' + model['target'] + '}' + row['name']): key
                  for key, row in index.items() for family, model in row['model'].items()
                  if model['tag'] == 'simpleType'}
    choices = defaultdict(dict)
    with bridge_module.Bridge() as bridge:
        for parent, row in baseline['coverage'].items():
            if not row['covered']:
                continue
            for family, state in row['families'].items():
                source = state['source']
                record = baseline['records'][source]
                original = record['witnesses'][parent]
                if original['kind'] != 'simpleType':
                    continue
                target = index[parent]['model'][family]['target']
                model = annexes.model('E' + family, target)
                kind = model.maps.types['{' + target + '}' + original['name']]
                members = getattr(kind, 'member_types', [])
                if not members:
                    continue
                receipts = [(record[group][step], field)
                            for group, step in state['paths'] if group == 'transfers'
                            for field in record[group][step]['fields'] if field['id'] == parent]
                if not receipts:
                    continue
                action, field = receipts[0]
                with ZipFile(fixtures / record['file']['name']) as archive:
                    root = annexes.project(bridge, archive.read(original['part']), 'E' + family, original['part'])
                validator = annexes.validator('E' + family, xml.QName(root).namespace)
                validator.assertValid(root)
                for member in members:
                    key = identities.get((family, member.name))
                    if not key or key not in baseline['coverage'] or baseline['coverage'][key]['covered']:
                        continue
                    if getattr(member, 'member_types', None):
                        continue
                    witness = {k: v for k, v in original.items() if k not in ('probes', 'report')}
                    host = resolve(root, witness['path'])
                    if parent == 'DS-056':
                        # A union lexical value alone cannot identify a diagram
                        # parameter. Keep the existing parameter discriminator.
                        param = {'ST_DiagramHorizontalAlignment': 'horzAlign', 'ST_VerticalAlignment': 'vertAlign',
                                 'ST_LinearDirection': 'linDir'}.get(member.local_name)
                        if not param:
                            continue
                        host = next((n for n in host.getparent() if n.tag == host.tag and n.get('type') == param), None)
                        if host is None:
                            continue
                        witness['parameter'] = param
                        witness['path'] = position(host)
                        witness['xpath'] = host.getroottree().getpath(host)
                    elif len(members) > 3 or member.local_name == 'ST_GeomGuideName':
                        continue
                    probes, positives, sibling = [], [], []
                    attribute = witness['attribute']
                    if not attribute:
                        continue
                    before = host.get(attribute)
                    for candidate in member_domain(member) + [None]:
                        if candidate is None:
                            host.attrib.pop(attribute, None)
                        else:
                            host.set(attribute, candidate)
                        accepted = validator.validate(root)
                        probes.append(['field', attribute, candidate, accepted])
                        if candidate is None or not accepted:
                            continue
                        if not member.is_valid(candidate):
                            sibling.append(candidate)
                            continue
                        if parent != 'DS-056' and any(branch != member and branch.is_valid(candidate) for branch in members):
                            continue
                        positives.append(candidate)
                    host.set(attribute, before)
                    # Do not infer rejection of a member when the surrounding
                    # union actually accepts every lexical value.
                    if len(positives) < 2 or not any(not p[3] and p[2] is not None for p in probes):
                        continue
                    if member.enumeration and not set(str(n) for n in member.enumeration).issubset(positives):
                        continue
                    depth = next((i for i,(a,b) in enumerate(zip(original['path'],field['path'])) if a != b), None)
                    witness.update(declaration=key, name=member.local_name, parent=parent, probes=probes,
                                   values=positives, acceptedBySibling=sibling, slideId=action['slideId'],
                                   shapeId=action['shapeId'], depth=depth)
                    choices[key].setdefault(family, (source, witness))
    plans = {}
    for key, variants in choices.items():
        if set(variants) != set(index[key]['model']):
            continue
        for source, witness in variants.values():
            sid = source.split('/')[-1]
            info = baseline['records'][source]['file']
            plans.setdefault(sid, dict(source=sid, file=info, members=True, witnesses=[]))['witnesses'].append(witness)
    directory = output / 'members/plans'
    directory.mkdir(parents=True, exist_ok=True)
    for source, plan in plans.items():
        write(directory / (source + '.json'), plan)
    print('union member hosts', sum(len(p['witnesses']) for p in plans.values()), 'sources', len(plans))


def verify_members(fixtures, assets, output, annexes):
    baseline = read(output / 'standard-shared-combined.json')
    index = read(assets / '规范条款与值域.json')
    workspace = output / 'members'
    results = workspace / 'results'
    stats = Counter()
    paths = defaultdict(dict)
    with bridge_module.Bridge() as bridge:
        for plan_file in sorted((workspace / 'plans').glob('P*.json')):
            plan = read(plan_file)
            source = plan['source']
            assert digest((fixtures / plan['file']['name']).read_bytes()) == plan['file']['sha256']
            family = plan['witnesses'][0]['family']
            witnesses = {w['declaration']: w for w in plan['witnesses']}
            actions = read(results / (source + '-members.json'))
            reports = read(results / (source + '-probes.json'))
            assert len(reports) == len(witnesses) and len(actions)
            name = 'members/' + source
            baseline['records'][name] = dict(file=plan['file'], family=family, members=actions, witnesses=witnesses)
            for report in reports:
                item = witnesses[report['id']]
                assert not report['mismatches'] and report['diagnostic']['xpath']
                assert report['passed'] == sum(p[3] for p in item['probes'])
                assert report['rejected'] == len(item['probes']) - report['passed']
                stats['xsd_positive'] += report['passed']
                stats['xsd_negative'] += report['rejected']
                item['report'] = report
            seen = defaultdict(set)
            checked = {}
            for i, action in enumerate(actions):
                assert len(action['writes']) == 2 and action['copyId'] != action['shapeId']
                stats['member_copies'] += 1
                for record in action['writes']:
                    file = results / record['file']
                    assert digest(file.read_bytes()) == record['sha256']
                    stats['files'] += 1
                    verified = {}
                    roots = {}
                    parts = {field[slot] for field in action['fields'] for slot in ('part', 'target')}
                    with ZipFile(file) as archive:
                        for part in sorted(parts):
                            root = annexes.project(bridge, archive.read(part), 'E' + family, part)
                            roots[part] = root
                            uri = xml.QName(root).namespace
                            verified[part] = {}
                            for edition in ('E', 'I'):
                                profile = edition + family
                                annexes.validator(profile, uri).assertValid(root)
                                verified[part][profile] = True
                                stats[edition + '_valid'] += 1
                    record['verified'] = verified
                    for field in action['fields']:
                        key = field['id']
                        item = witnesses[key]
                        parent = item['parent']
                        assert item['family'] == family and item['attribute'] == field['key']
                        assert field['before'] != field['value']
                        assert item['part'] != field['target'] or item['path'] != field['path']
                        for part, route, value in ((field['part'], item['path'], field['before']),
                                                   (field['target'], field['path'], field['value'])):
                            root = roots[part]
                            element = resolve(root, route)
                            assert element.tag == item['tag'] and element.get(item['attribute']) == value
                            if item.get('parameter'):
                                assert element.get('type') == item['parameter']
                            schema = annexes.model('E' + family, xml.QName(root).namespace)
                            parent_name = '{' + index[parent]['model'][family]['target'] + '}' + index[parent]['name']
                            subtype_name = '{' + index[key]['model'][family]['target'] + '}' + index[key]['name']
                            active = schema.maps.types[parent_name]
                            matching = [sub.name for sub in active.member_types if sub.is_valid(value)]
                            assert subtype_name in matching
                            assert len(matching) == 1 or 'parameter' in item
                            cache = digest(xml.tostring(root)), parent_name
                            if cache not in checked:
                                checked[cache] = typed_fields(root, annexes, family, {('simpleType', parent_name): parent})
                            address = (element.getroottree().getpath(element), item['attribute'])
                            assert address in checked[cache][parent]
                            seen[key].add(value)
                        step = paths[key].setdefault(family, dict(source=name, carrier=parent, paths=[], missing=[]))
                        if ['members',i] not in step['paths']:
                            step['paths'].append(['members',i])
            for key, item in witnesses.items():
                assert seen[key] == set(item['values']), (source, key, seen[key], item['values'])
                stats['member_values'] += len(seen[key])
    for key, families in paths.items():
        assert set(index[key]['model']) == set(families)
        assert not baseline['coverage'][key]['covered']
        baseline['coverage'][key] = dict(name=index[key]['name'], families=families, covered=True)
    stats['declarations_with_evidence'] = len(paths)
    baseline['batches']['members'] = stats
    baseline['counts'] = Counter(baseline['counts']) + stats
    write(output / 'standard-shared-final.json', baseline)
    print('members', stats)
    print('total', baseline['counts'])


# Complex models whose first run used one mutation in the native owner.
PML_COMPLEX = {f'PM-{n:03d}' for n in (
    15,16,17,18,19,23,26,27,28,35,39,44,45,46,47,50,54,58,60,61,64,67,72,76,77,
    79,80,83,84,87,89,92,95,98,104,110,116,118,120,122,123,124,128,130,131,132,
    137,141,145,148,152,153,158,161)}


def pml_plans(fixtures, assets, output, annexes):
    base = output / 'pml'
    project = output / 'pml-shared'
    inputs = project / 'input'
    inputs.mkdir(parents=True, exist_ok=True)
    declarations = read(assets / '规范条款与值域.json')
    hosts, files = defaultdict(list), {}
    with bridge_module.Bridge() as bridge:
        for entry_path in sorted(base.glob('[XY][0-9]*.json')):
            row = read(entry_path)
            if not isinstance(row, dict) or row.get('id') not in PML_COMPLEX:
                continue
            entry = row['id']
            case = row['case']
            label = 'P' + ('9' if case.startswith('X') else '8') + case[1:]
            result = row['accepted'][0]
            if result.get('lockedPreview'):
                source = fixtures / row['source']
                assert digest(source.read_bytes()) == row['sourceSha256']
            else:
                source = base / (result['label'] + '.pptx')
                assert digest(source.read_bytes()) == result['sha256']
            family = 'S' if row['family'] == 'strict' else 'T'
            part = row['part']
            with ZipFile(source) as archive:
                raw = archive.read(part)
            root = annexes.project(bridge, raw, 'E' + family, part)
            namespace = xml.QName(root).namespace
            model = annexes.model('E' + family, namespace)
            declaration = declarations[entry]
            wanted = '{' + declaration['model'][family]['target'] + '}' + declaration['name']
            matched = []

            def observe(element, active, kind, name, attr):
                if kind == 'complexType' and name == wanted:
                    matched.append(element)

            errors = walk_typed(model, root, observe)
            assert not errors and matched, (case, entry, errors[:2])
            target = next((node for node in matched if node.getroottree().getpath(node) == row['context']), None)
            if target is None:
                raise ValueError((entry, case, row['context'], [n.getroottree().getpath(n) for n in matched[:3]]))
            file = inputs / (case + '.pptx')
            file.write_bytes(source.read_bytes())
            files[label] = dict(name=file.name, sha256=digest(file.read_bytes()), case=case, source=row['source'],
                                sourceSha256=row['sourceSha256'], context=row['context'], locked=bool(result.get('lockedPreview')))
            hosts[entry].append(dict(family=family, file=label, part=part, root=root.tag, path=position(target),
                                     xpath=row['context'], owner=wanted, tag=target.tag, attribute=None,
                                     count=len(matched), size=len(raw)))
    write(project / 'hosts.json', hosts)
    write(project / 'sources.json', files)
    print('PML hosts', len(files), 'declarations', len(hosts), 'absent', sorted(PML_COMPLEX - hosts.keys()))
    prepare_cases(inputs, assets, project, annexes)


if __name__ == '__main__':
    action = sys.argv[1]
    fixtures, assets, output, schemas = map(Path, sys.argv[2:])
    output.mkdir(parents=True, exist_ok=True)
    annexes = Annexes(schemas)
    if action == 'index':
        index_hosts(fixtures, assets, output, annexes)
    elif action == 'plan':
        prepare_cases(fixtures, assets, output, annexes)
    elif action == 'verify':
        verify_results(fixtures, assets, output, annexes)
    elif action == 'alternate':
        alternate_cases(fixtures, assets, output, annexes)
    elif action == 'verify-members':
        verify_members(fixtures, assets, output, annexes)
    elif action == 'pml':
        pml_plans(fixtures, assets, output, annexes)
    elif action == 'members':
        member_plans(fixtures, assets, output, annexes)
    elif action == 'combine':
        combine_results(output)
    else:
        raise SystemExit('Expected index, plan, alternate, verify, combine, members or verify-members')
