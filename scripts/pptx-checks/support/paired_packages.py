# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Load each package once, using the same OPC piece assembler as the saved-pair audit."""
from collections import defaultdict
from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

reader = run_path(str(Path(__file__).with_name('saved-pair-parts.py')))
digest, relation_id, inspect_parts = (reader[name] for name in ('digest', 'rid', 'inspect_parts'))


def dump(value):
    return json.dumps(value, sort_keys=True, ensure_ascii=False, separators=(',', ':')).encode()


def guard(condition, message):
    if not condition:
        raise ValueError(message)


class Package(reader['Package']):
    def __init__(self, raw):
        super().__init__(raw)
        # Preserve the physical piece names for the relationship inventory.
        self.fragments = {}
        if b'.piece' in raw.lower():
            sequence = defaultdict(list)
            with ZipFile(BytesIO(raw)) as archive:
                for name in archive.namelist():
                    match = reader['opc']['PIECE'].fullmatch(name)
                    if match:
                        path, order, _ = match.groups()
                        sequence[self.resolve(path)].append((int(order), name))
            self.fragments = {path: [name for _, name in sorted(items)] for path, items in sequence.items()}


def read_package(path, expected):
    raw = path.read_bytes()
    guard(digest(raw) == expected, 'File content changed: ' + path.name)
    return Package(raw)


def compare_record(label, actual, expected):
    # Tuples and integer keys use the same JSON forms as the archived evidence.
    encoded = dump(actual)
    value = json.loads(encoded)
    if value != expected:
        delta = [k for k in value if value[k] != expected.get(k)] if isinstance(value, dict) else []
        raise ValueError(f'{label} differs at {delta[:8]} ({digest(encoded)} != {digest(dump(expected))})')
    return digest(encoded)
