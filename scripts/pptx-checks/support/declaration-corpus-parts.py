# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Resolve typed hosts in physical package parts and retain only source-backed attributes."""
from collections import Counter, defaultdict
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile
import json
import runpy
import sys
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from equation_runs import check_runs
from declaration_cases import SOURCES
from shared_declarations import cases, identity
from schema_archives import Schemas, schema_directory
from source_declarations import KeywordLanguage, LANG, Publisher, XS, locations, paths
from typed_hosts import Annexes, digest, position, read, walk_typed, write
from typed_probes import parse
from vml_hosts import V, O


def packages(out, assets, fixtures):
    rows = {r['id']: r for r in read(assets / SOURCES)['records']}
    opc = runpy.run_path(str(Path(__file__).with_name('visibility-parts.py')))
    result, payloads, restricted = {}, {}, []
    for source in read(out / 'files.json'):
        row = rows.pop(source['id'])
        path = fixtures / row['name']
        payload = path.read_bytes()
        assert digest(payload) == row['hash'] == source['hash']
        assert bool(row.get('inc')) == bool(source.get('family'))
        if row.get('inc'):
            archive = opc['Package'](payload, {})
            for part, sha in source['hosts'].items():
                data = archive.parts[opc['part_key'](part)]
                assert digest(data) == sha
                payloads[sha] = data
            result[source['id']] = source
        elif source['status'] == 'read-only':
            restricted.append((source, path))
    assert not rows
    return result, payloads, restricted


def indexed(declarations):
    result = {}
    for key, entry in declarations.items():
        for family, model in entry['model'].items():
            name = '{' + model['target'] + '}' + entry['name']
            slot = family, model['tag'], name
            assert slot not in result
            result[slot] = key
    return result


def packaging(opc, installed, official):
    assert digest(opc.read_bytes()) == 'e5a0a7c1f43ac8b8f66d850f48545c2ead09f6d632bb8539fab79962c7fd55df'
    schemas = {}
    with ZipFile(opc) as package:
        for member, sha in official['PK'].items():
            data = package.read(member)
            assert digest(data) == sha
            schema = parse(data)
            namespace = schema.get('targetNamespace')
            elements = {node.get('name'): node.get('type') for node in schema.iter(XS + 'element') if node.get('name')}
            slots = {}
            for node, loc in locations(member, data).items():
                if node.tag == XS + 'attribute':
                    name = node.get('name') or LANG
                    assert node.get('name') or node.get('ref') == 'xml:lang'
                    slots[loc['context'], name] = ('OPC', member, loc['line'], name)
            # The independent DC schemas are not implied by the OPC archive.
            # Only the two published keyword language references can be bound here.
            core = member == 'opc-coreProperties.xsd'
            schema = KeywordLanguage(opc, installed, official).language if core else xml.XMLSchema(schema)
            schemas[namespace] = (schema, core, elements, slots)
    return schemas


def package_fields(root, part, published):
    schema, core, elements, slots = published
    if not core and not schema.validate(root):
        return dict(status='invalid-package', error=schema.error_log.last_error.message)
    fields = []
    for node, path in paths(root).items():
        owner = xml.QName(node)
        if owner.namespace != xml.QName(root).namespace:
            continue
        for name, value in node.attrib.items():
            if core:
                if name != LANG or owner.localname not in ('keywords', 'value'):
                    continue
                assert schema.is_valid(value)
            key = slots[elements[owner.localname], name]
            fields.append(dict(part=part, key=key, path=path, owner=node.tag, attribute=name, value=value))
    return dict(status='keyword-only' if core else 'package', attributes=fields)


def align(original, projected, mapping):
    physical = paths(original)
    nodes = list(physical)
    targets = paths(projected)
    indexes = mapping if mapping is not None else range(len(nodes))
    result = {}
    for node, index in zip(targets, indexes, strict=True):
        source = nodes[index]
        assert source.tag == node.tag
        result[node] = source
    return physical, result


def regions(original, projected, envelope):
    for node in projected if envelope else [projected]:
        assert not envelope or xml.QName(node).namespace in (V, O)
        yield node, False
    # The base consumer can select a fallback even when the native math
    # consumer reads a different branch. Validate those formula roots separately.
    for formula in original.iter('{http://schemas.microsoft.com/office/drawing/2010/main}m'):
        for block in formula:
            if xml.QName(block).localname in ('oMath', 'oMathPara', 'mathPr'):
                yield block, True


def resolve_part(item, raw, publisher, identifiers, opc):
    profile = 'E' + item['family']
    annexes = publisher.annexes
    projected = parse(item['xml'].encode())
    original = parse(raw)
    assert original.tag == projected.tag
    uri = xml.QName(original).namespace
    if uri in opc:
        return package_fields(original, item['part'], opc[uri])
    envelope = item['part'].endswith('.vml') and projected.tag == 'xml'
    if not envelope and uri not in annexes.schema_files[profile]:
        return {'status': 'unindexed', 'root': original.tag}
    physical, origins = align(original, projected, item.get('mapping'))
    found, fields = {}, {}
    for region, formula in regions(original, projected, envelope):
        namespace = xml.QName(region).namespace
        validator = annexes.validator(profile, namespace)
        root = deepcopy(region) if envelope or formula else region
        indexes = dict(zip(root.iter(), region.iter(), strict=True))
        if formula:
            [drawing] = [uri for uri, schema in annexes.schema_files[profile].items() if schema.name == 'dml-main.xsd']
            issues = check_runs(root, '{' + namespace + '}', '{' + drawing + '}',
                                annexes.validator(profile, drawing), Counter())
            assert not issues, (item['id'], item['part'], issues)
        if not validator.validate(root):
            return {'status': 'invalid', 'error': validator.error_log.last_error.message}

        def visit(node, active, kind, name, attr):
            declared = identifiers.get((item['family'], kind, name))
            current = indexes[node]
            if declared and not formula:
                if declared not in found:
                    found[declared] = dict(path=position(current), owner=active.name,
                                           tag=current.tag, attribute=attr, count=0)
                found[declared]['count'] += 1
            if kind != 'simpleType' or not attr:
                return
            source = current if formula else origins[current]
            path = physical[source]
            assert attr in source.attrib and source.get(attr) == node.get(attr)
            typ = active.attributes[attr]
            for candidate in (typ, typ.ref):
                where = publisher.location(profile, candidate)
                if where:
                    family = 'Strict' if profile == 'ES' else 'Transitional'
                    key = (family, where['xsd'], where['line'], attr)
                    fields.setdefault(key, dict(part=item['part'], key=key, path=path,
                                                owner=source.tag, attribute=attr, value=source.get(attr)))

        errors = walk_typed(annexes.model(profile, namespace), root, visit)
        if errors:
            return {'status': 'invalid-typed', 'error': errors[0]['reason']}
    return dict(status='validated', declarations=found, attributes=list(fields.values()))


def restricted_keys(restricted, publisher, opc):
    """Count declaration positions only. Never output protected values or authorize changes."""
    covered = {}
    for source, file in restricted:
        with ZipFile(file) as archive:
            if 'signature' in source:
                root = parse(archive.read(source['signature']))
                for node in root.iter():
                    uri = xml.QName(node).namespace
                    if uri in opc and xml.QName(node).localname in ('RelationshipReference', 'RelationshipsGroupReference'):
                        result = package_fields(node, source['signature'], opc[uri])
                        assert result['status'] == 'package'
                        for field in result['attributes']:
                            covered[field['key']] = source['id']
                continue
            root = parse(archive.read(source['main']))
        family = source['profile'].capitalize()
        profile = 'E' + family[0]
        uri = xml.QName(root).namespace
        publisher.annexes.validator(profile, uri).assertValid(root)
        [gate] = root.findall('{' + uri + '}modifyVerifier')
        names = set()

        def visit(node, active, kind, name, attr):
            if node is gate and kind == 'simpleType' and attr:
                loc = publisher.location(profile, active.attributes[attr])
                assert loc['context'] == 'CT_ModifyVerifier'
                names.add(attr)
                covered.setdefault((family, loc['xsd'], loc['line'], attr), source['id'])

        assert not walk_typed(publisher.annexes.model(profile, uri), root, visit)
        assert names == set(gate.attrib)
    assert len(covered) == 22
    return [dict(key=key, id=code) for key, code in sorted(covered.items())]


def verify_records(records, declarations, identifiers, files, parts):
    matched = Counter()
    for record in records.values():
        for key, witness in record['witnesses'].items():
            source = files[witness['file']]
            assert source['family'] == witness['family']
            part = parts[source['family'] + source['hosts'][witness['part']]]
            entry = identifiers[source['family'], *identity(declarations, witness)]
            assert entry == witness.get('parent', key)
            match = part['declarations'][entry]
            assert all(witness[k] == value for k, value in match.items()), (key, match)
            matched[key] += 1
    assert len(matched) == 624 and sum(matched.values()) == 1342


def main(assets, fixtures, out, opc, installed, alternate):
    files, payloads, restricted = packages(out, assets, fixtures)
    records, declarations = cases(assets, out)
    identifiers = indexed(declarations)
    official = read(assets / '来源与版本.json')
    validators = packaging(opc, installed, official)
    archives = {family: Schemas(installed, alternate, family) for family in 'ST'}
    parts, seen, fields = {}, set(), defaultdict(list)
    with schema_directory(archives) as folder:
        publisher = Publisher(installed, official, Annexes(folder))
        protected = restricted_keys(restricted, publisher, validators)
        write(out / 'restricted.json', protected)
        for item in read(out / 'hosts.json'):
            source = files[item['id']]
            assert source['family'] == item['family'] and source['hosts'][item['part']] == item['sha']
            raw = payloads[item['sha']]
            record = resolve_part(item, raw, publisher, identifiers, validators)
            for field in record.pop('attributes', []):
                if field['key'] not in seen:
                    seen.add(field['key'])
                    fields[item['id']].append(field)
            key = item['family'] + item['sha']
            assert key not in parts
            parts[key] = dict(id=item['id'], part=item['part'], **record)
    assert set(parts) == {s['family'] + sha for s in files.values() for sha in s['hosts'].values()}
    write(out / 'parts.json', parts)
    write(out / 'attributes.json', fields)
    summary = dict(attributes=len(seen), restricted=len(protected), parts=len(parts), occurrences=sum(len(s['hosts']) for s in files.values()),
                   declarations=len({d for part in parts.values() for d in part.get('declarations', {})}),
                   status=Counter(part['status'] for part in parts.values()))
    verify_records(records, declarations, identifiers, files, parts)
    # Pin the declaration addresses, not the spelling of values. Distinct
    # owners can use the same local attribute name, especially in charts.
    keys = seen | {entry['key'] for entry in protected}
    assert len(seen) == 2438 and len(keys) == 2460
    assert digest(json.dumps(sorted(keys), separators=(',', ':')).encode()) == (
        '04d30a7a04cef751070acc197cc0622fa36a8ea14fba3e81219b50955cb63209')
    # Known-invalid input parts cannot furnish positive type bindings.
    invalid = sorted([row['id'], row['part'], row['status']] for row in parts.values()
                     if row['status'].startswith('invalid'))
    assert digest(json.dumps(invalid, separators=(',', ':')).encode()) == (
        'c0b138c04570f5a333a03b70a14a48b22fa94597571fdfad20257c3976ea3f69')
    assert summary['occurrences'] == 12493 and summary['parts'] == 1838
    assert summary['declarations'] == 1014
    assert summary['status'] == {'validated': 1092, 'package': 646, 'unindexed': 40, 'invalid': 21,
                                 'invalid-package': 2, 'keyword-only': 37}
    write(out / 'summary.json', summary)
    print(summary, flush=True)


if __name__ == '__main__':
    main(*map(Path, sys.argv[1:]))
