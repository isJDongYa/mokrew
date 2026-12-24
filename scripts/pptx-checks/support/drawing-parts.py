# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Exercise embedding, nested pictures, native shapes and chart hosts on disk."""
import subprocess
import sys
from pathlib import Path

support = Path(__file__).resolve().parent
sys.path.insert(0, str(support))
import chart_hosts
import drawing_hosts
import graphic_payloads
from declaration_cases import DECLARATIONS, SOURCES
from schema_archives import Schemas, schema_directory
from typed_hosts import Annexes, digest, read, write

def verify(root, fixtures, node, assets, installed, alternate):
    sources = [assets / DECLARATIONS, assets / SOURCES]
    hashes = {path.name: digest(path.read_bytes()) for path in sources}
    catalogs = {family: Schemas(installed, alternate, family) for family in 'ST'}
    counts = {}
    owners = {}
    with schema_directory(catalogs) as folder:
        annexes = Annexes(folder)
        for label, module, script in [
            ('drawing', drawing_hosts, 'drawing-imports.mjs'),
            ('payload', graphic_payloads, 'drawing-imports.mjs'),
            ('chart', chart_hosts, 'chart-imports.mjs'),
        ]:
            out = root / label
            module.plan(assets, annexes, fixtures, out)
            subprocess.run([node, support / script, out], check=True)
            module.verify(assets, annexes, fixtures, out)
            report = read(out / ('standard-' + label + '-declarations.json'))
            for key in report['accepted']:
                if key in owners:
                    raise ValueError(f'{key} already checked under {owners[key]}')
                owners[key] = label
            counts[label] = dict(declarations=len(report['accepted']), checks=report['counts'])
    assert hashes == {path.name: digest(path.read_bytes()) for path in sources}
    write(root / 'report.json', dict(inputs=hashes, counts=counts, declarations=owners,
                                    archives={k: v for item in catalogs.values() for k, v in item.archives.items()}))
    print('Verified', len(owners), 'distinct drawing and chart declarations')

if __name__ == '__main__':
    verify(*map(Path, sys.argv[1:]))
