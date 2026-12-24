# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Enumerate the actual change owners independently of the native source inspector."""
from collections import Counter, defaultdict
from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

out, part = Path(sys.argv[1]), sys.argv[2]
source = out / 'source.pptx'
with ZipFile(source) as package:
    root = xml.fromstring(package.read(part), xml.XMLParser(no_network=True, resolve_entities=False))

owners = defaultdict(list)

def visit(node, path):
    for name, value in node.attrib.items():
        owners[node.tag].append(dict(owner=node.tag, name=name, path=path, value=value))
    counts = Counter()
    for child in node:
        counts[child.tag] += 1
        visit(child, f'{path}/{child.tag}[{counts[child.tag]}]')

visit(root, f'/{root.tag}[1]')
assert len(owners) == 19
assert sum(map(len, owners.values())) == 57
report = dict(sha256=sha256(source.read_bytes()).hexdigest(),
              owners=[dict(key=key, witnesses=rows) for key, rows in owners.items()])
(out / 'attributes.json').write_text(json.dumps(report) + '\n')
