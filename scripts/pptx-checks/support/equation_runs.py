# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check DrawingML run properties before validating an isolated Office Math copy."""
from lxml import etree as xml


def check_runs(formula, m, a, drawing, counts):
    statuses = []
    for run in formula.iter(m + 'r'):
        if run.find(m + 't') is None:
            statuses.append('missing-text')
        if any(k.tag not in (m + 'rPr', m + 't', a + 'rPr') for k in run):
            statuses.append('foreign-run-content')
        for style in run.findall(a + 'rPr'):
            table = xml.fromstring(('<a:tbl xmlns:a="' + a[1:-1] + '"><a:tblGrid><a:gridCol w="1"/></a:tblGrid>'
                '<a:tr h="1"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl>').encode())
            table.find('.//' + a + 'r').insert(0, style)
            if not drawing.validate(table):
                statuses.append('bad-run-style')
            counts['drawingStyles'] += 1
    return statuses
