# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Revalidate archive members and compare all retained references to an edited field."""
from zipfile import ZipFile
from shared_declarations import document, identity
from typed_hosts import digest


def closed(path, row, prior, family, annexes, parts):
    assert digest(path.read_bytes()) == row['sha256']
    assert set(prior['verified']) == parts
    assert all(checked == {version + family: True for version in 'EI'} for checked in prior['verified'].values())
    with ZipFile(path) as package:
        return {part: document(package.read(part), annexes, family) for part in parts}


def edited_fields(base, result, declarations, row, part, split=False):
    edited = {}
    for code, item in row['witnesses'].items():
        if item['part'] != part:
            continue
        key = identity(declarations, item)
        before, after = base.fields(*key), result.fields(*key)
        assert len(before) == item['count']
        common = [path for path in before if path in after]
        changed = [path for path in common if before[path] != after[path]]
        if changed:
            retained = [path for path in common if before[path] == after[path]]
            first = changed[0]
            control = retained[0] if retained else first if split else None
            edited[code] = dict(target=list(first), before=before[first], after=after[first],
                                retained=len(retained), control=list(control) if control else None, split=split)
    return edited
