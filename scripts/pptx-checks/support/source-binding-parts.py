# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Link native attribute query results and saved positions to the published declaration owners."""
from collections import Counter, defaultdict
from pathlib import Path
import re
import sys
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent))
from declaration_cases import SOURCES
from schema_archives import Schemas, schema_directory
from source_declarations import Publisher, KeywordLanguage, paths
from typed_hosts import Annexes, read, write, digest
from typed_probes import parse


def lexical(data, offsets, stored, item):
    # Inspector positions count UTF-16 code units. The fixture XML is UTF-8.
    start, end = (2 * offsets[name] for name in ('position', 'end'))
    prefix = data[:start].decode('utf-16le')
    token = data[start:end].decode('utf-16le')
    assert token == stored['lexical'] and token.endswith(stored['quote'] + stored['raw'] + stored['quote'])
    lines = re.split(r'\r\n|[\r\n]', prefix)
    assert len(lines) == offsets['line'] and len(lines[-1].encode('utf-16le')) // 2 + 1 == offsets['column']
    for key in ('part', 'owner', 'attribute', 'path', 'value', 'key'):
        assert stored[key] == item[key]


def inspect(package, observations, native, publisher, keywords, counts, copy=None):
    by_part = defaultdict(list)
    assert len(observations) == len(native['observations'])
    for index, item in enumerate(observations):
        by_part[item['part']].append((index, item))
    for part, expected in by_part.items():
        root = parse(package[part])
        data = package[part].decode('utf-8').encode('utf-16le')
        by_path = {path: element for element, path in paths(root).items()}
        pending = defaultdict(list)
        for index, item in expected:
            stored = native['observations'][index]
            offsets = copy['offsets'][index] if copy else stored
            lexical(data, offsets, stored, item)
            node = by_path[item['path']]
            assert node.tag == item['owner'] and node.attrib[item['attribute']] == item['value']
            if not copy:
                assert node.sourceline == item['line']
            published = item['declaration']
            assert item['key'][1:] == [published['xsd'], published['line'], item['attribute']]
            pending[item['path']].append(item)
        families = {item['key'][0] for _, item in expected}
        [family] = families
        if family == 'OPC':
            assert part == 'docProps/core.xml'
            for _, item in expected:
                keywords.check(by_path[item['path']], item)
                counts['keywordLanguage'] += 1
        else:
            result = publisher.office(root, family, pending)
            assert Counter(map(tuple, result)) == Counter(tuple(item['key']) for _, item in expected)
            counts['office'] += len(result)
        counts['bindings'] += len(expected)
        counts['parts'] += 1
    counts['packages'] += 1


def checked_package(file, expected):
    assert digest(file.read_bytes()) == expected
    with ZipFile(file) as package:
        assert len(set(package.namelist())) == len(package.namelist())
        return {name: package.read(name) for name in package.namelist() if not name.endswith('/')}


def main(assets, fixtures, prior, out, opc, installed, alternate):
    official = read(assets / '来源与版本.json')
    archives = {family: Schemas(installed, alternate, family) for family in 'ST'}
    metadata = read(prior / 'metadata.json')
    assert len(metadata) == 35
    keywords = KeywordLanguage(opc, installed, official)
    counts = Counter()
    with schema_directory(archives) as folder:
        publisher = Publisher(installed, official, Annexes(folder))
        for row in read(assets / SOURCES)['records']:
            file = row['name']
            sidecar = file[:-5] + '.json'
            if sidecar not in metadata:
                continue
            assert digest((fixtures / sidecar).read_bytes()) == metadata[sidecar]
            reference = read(fixtures / sidecar)
            native = read(prior / (row['id'] + '.json'))
            assert reference['sha256'] == row['hash'] == native['hash']
            assert native['name'] == file and native['id'] == row['id']
            original = checked_package(fixtures / file, row['hash'])
            items = reference['observations']
            inspect(original, items, native, publisher, keywords, counts)
            assert {c['mode'] for c in native['copies']} == {'full', 'incremental'}
            for copy in native['copies']:
                assert Path(copy['file']).name == copy['file']
                saved = checked_package(prior / copy['file'], copy['sha256'])
                assert saved.keys() == original.keys()
                assert [n for n in saved if original[n] != saved[n]] == [native['changed']]
                visible = parse(saved[native['changed']]).get('show') not in ('0', 'false')
                assert visible != native['action']['hidden']
                inspect(saved, items, native, publisher, keywords, counts, copy)
        counts['closingLines'] = len(publisher.end_line_observations)
        write(out / 'multiline.json', publisher.end_line_observations)
    assert counts == dict(office=3828, keywordLanguage=6, bindings=3834, parts=240, packages=105, closingLines=36)
    write(out / 'independent.json', dict(counts=counts))
    print('Source attribute declarations', dict(counts))


main(*map(Path, sys.argv[1:]))
