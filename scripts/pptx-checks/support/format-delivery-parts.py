# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Revalidate physical NT-08 saved copies using the offline PML annexes."""
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
from runpy import run_path
from sys import argv, path
from zipfile import ZipFile

from lxml import etree as xml

path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

support, out, installed, alternate = map(Path, argv[1:])
schemas = Schemas(installed, alternate, 'T')
assert sha256((support / 'standard-independent.py').read_bytes()).hexdigest() == '4d1af956af018f6d1218abbbb037ba330eba907c43e1ec244c860cd286a4c4ed'
model = run_path(str(support / 'standard-independent.py'))
project = model['project']
parser = xml.XMLParser(no_network=True, resolve_entities=False, remove_comments=True, remove_pis=True)
report_path = out / 'standard-format-delivery.json'
report = loads(report_path.read_text())
results = []
for edition, key in [('ecma-2016','E'), ('iso-2026','I')]:
    _, files = schemas.profiles[key]
    namespaces = {xml.fromstring(raw, parser).get('targetNamespace') for raw in files.values()}
    _, schema = schemas.compile(key, 'pml.xsd')
    for case in report['cases']:
        name = case['name']
        for stage in ['original', 'before', 'control-full', 'control-incremental', 'fixed-full',
                      'fixed-incremental', 'imported-full', 'imported-incremental']:
            file = out / (name + '-' + stage + '.pptx')
            key = stage.split('-')[0]
            failed = key in ('control', 'imported')
            if key in ('before', 'original'):
                digest = case['source' if key == 'original' else 'preEdit']
                part = 'ppt/slides/slide1.xml'
            else:
                group, mode = stage.split('-')
                entries = case[{'control': 'controls', 'fixed': 'repaired', 'imported': 'imported'}[group]]
                if key == 'imported':
                    entries = [record['currentReport'] for record in entries]
                [entry] = [record for record in entries if record['summary']['edition'] == edition
                           and record['summary']['archiveMode'] == mode]
                digest = entry['summary']['sha256']
                part = entry['summary']['scope']
            assert sha256(file.read_bytes()).hexdigest() == digest
            with ZipFile(file) as archive:
                [effective] = project(xml.fromstring(archive.read(part), parser), namespaces | {model['XML']})
            ok = schema.validate(effective)
            assert ok != failed, (file, edition, schema.error_log)
            record = dict(file=file.name, edition=edition, part=part, valid=ok)
            if failed:
                [error] = list(schema.error_log)
                xpath = entry['diagnostics'][0]['target']['xpath']
                assert error.path == xpath, (error.path, xpath)
                record.update(xpath=xpath, reason=error.type_name)
            results.append(record)

assert len(results) == 32 and sum(item['valid'] for item in results) == 16
report.update(independent=results, schemaHashes=schemas.archives)
report_path.write_text(dumps(report, indent=2, ensure_ascii=False) + '\n')
print('16 valid and 16 invalid targets, every failing XPath matched')
