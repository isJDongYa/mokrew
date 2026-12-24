# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently check the stored hosts and every node in the workbook theme."""
import hashlib
import json
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

if not __debug__:
    raise RuntimeError('Workbook checks require enabled assertions')

directory=Path(sys.argv[1])
report=json.loads((directory/'hosts.json').read_text())
def signature(xml):
    root=ET.fromstring(xml)
    def content(text):
        return text if text and text.strip() else ''
    def visit(element):
        return (element.tag,sorted(element.attrib.items()),content(element.text),content(element.tail),
                list(map(visit,element)))
    return visit(root)

def data(artifact):
    path=directory/artifact['file']
    assert hashlib.sha256(path.read_bytes()).hexdigest()==artifact['digest']
    with ZipFile(path) as package:
        sheet=ET.fromstring(package.read('xl/worksheets/sheet1.xml'))
        chart=ET.fromstring(package.read('xl/charts/chart1.xml'))
        table=ET.fromstring(package.read('xl/tables/table1.xml'))
        theme=package.read('xl/theme/theme1.xml')
        return {
            'formula':sheet.find(".//{*}c[@r='C1']/{*}f").text,
            'table':table.get('ref'),
            'filter':table.find('{*}autoFilter').get('ref'),
            'validation':sheet.find('.//{*}dataValidation').get('sqref'),
            'condition':sheet.find('.//{*}conditionalFormatting').get('sqref'),
            'series':[node.text for node in chart.findall('.//{*}f')],
            'theme':hashlib.sha256(theme).hexdigest(),
            'tree':hashlib.sha256(json.dumps(signature(theme)).encode()).hexdigest()
        }

before=data(report['source'])
assert before['formula']=='SUM(B5:B7)'
result=[before]
for copy in report['copies']:
    current=data(copy)
    assert current['tree']==before['tree']
    assert current['formula']=='SUM(B6:B8)'
    assert current['table']==current['filter']=='A4:B8'
    assert current['validation']=='D6:D8' and current['condition']=='F6:F8'
    assert all("'Data'!$"+k+'$6:$'+k+'$8' in current['series'] for k in 'AB')
    result.append(current)
assert result[0]['theme']==result[1]['theme']
print('checked saved cell, validation, conditional formatting, table, chart, filter and complete theme tree')
(directory/'stored.json').write_text(json.dumps(result,indent=2)+'\n')
