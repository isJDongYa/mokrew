# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check the two independent K2 External round trips, without trusting a cached comparison."""
import hashlib
import json
from fractions import Fraction
from pathlib import Path
import runpy
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

# Source and native save must be the exact pair captured on the local External machine.
PAIRS = {
    'Mokrew-Core2.xlsx': 'a89354ec387fdccfe3c1f4e0552105b6c58b194b5c6bec4ad2c81fcff3dd30b4',
    'External-Core2.xlsx': '8f6690e6fb4455c9e881a98837e453d37ce2fcb7784806497f5ff257956bfd7d',
    '图表-隐藏列.xlsx': 'ad730fded8d227a536a7f60277689007807aaf93236b9036f8222a86c1f61083',
    '图表-External.xlsx': 'fc478511465255e48432f64c9036d6d4d67caf91cbd3665c1cca8de37924b7bb',
}
package = runpy.run_path(str(Path(__file__).with_name('audit-xlsx-package.py')))


def require(ok, message):
    if not ok:
        raise ValueError(message)


def numeric(file, reference, driver):
    with ZipFile(file) as archive:
        sheet = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
    cells = {c.get('r'): c for c in sheet.findall('.//{*}c')}
    def value(address):
        c = cells[address]
        require(c.get('t', 'n') == 'n', address + ' numeric type')
        return c.findtext('{*}v')
    values = [Fraction(value(key)) for key in ('H3', 'H4', 'H5')]
    require(values == [10**16, 1, -10**16] and Fraction(value('A1')) == driver, 'X14 inputs')
    total = sum(values)
    expected = [float(total), float(total / 3), float(total)] if reference else [0, 0, 0]
    expressions = ['SUM(H3:H5)', 'AVERAGE(H3:H5)', 'SUM(1E16,1,-1E16)']
    for n, (expr, result) in enumerate(zip(expressions, expected), 29):
        address = 'J' + str(n)
        formula = cells[address].findtext('{*}f', '').replace('10000000000000000', '1E16')
        require(formula == 'IF($A$1=0,0,' + expr + ')', 'X14 changed formula ' + address)
        require(float(value(address)) == result, 'X14 wrong result ' + address)


def chart(file):
    parts = package['read'](file)
    view = package['inspect'](parts)
    view['axes'] = {}
    for path in view['charts']:
        plot = ET.fromstring(parts[path]).find('.//{*}plotArea')
        axes = [n for n in plot if n.tag.endswith('Ax')]
        ids = {n.find('{*}axId').get('val') for n in axes}
        links = {n.get('val') for n in plot.iter() if n.tag.endswith(('}axId', '}crossAx'))}
        require(len(ids) == len(axes) and ids == links, 'X15 axis links')
        view['axes'][path] = [n.tag.split('}')[-1] for n in axes]
    return view


def check_drawings(sent, saved, again):
    key = 'xl/charts/chart1.xml'
    for view, label, marker in [(sent, 'Output quantity', '9'), (saved, 'Output', '17'), (again, 'Output', '17')]:
        require(view['cells']['M1'][2] == marker, 'X15 marker')
        series = view['charts'][key]
        require(len(series) == 1, 'X15 series')
        require(series[0]['formulas'][-2:] == ["'Chart revision'!$A$5:$A$8", "'Chart revision'!$B$5:$B$8"], 'X15 range')
        points = [v for _, v in series[0]['points']]
        require(points[0] == label and points[-8:] == ['Q1','Q2','Q3','Q4','4','8','6','10'], 'X15 series cache')
    require(again['cells']['M2'][2] == '29', 'X15 edit')
    for key in ('charts', 'axes', 'drawings', 'themes', 'relations'):
        require(saved[key] == again[key], 'X15 lost ' + key)
    drawing = 'xl/drawings/drawing1.xml'
    require(sent['drawings'][drawing][1]['kind'] == 'absoluteAnchor' and
            saved['drawings'][drawing][1]['kind'] == 'twoCellAnchor', 'X15 shape anchors')
    require(sent['themes'] != saved['themes'], 'X15 changed theme observation')
    for label in ('rIdClassicStyle', 'rIdClassicColors'):
        link = 'xl/charts/_rels/chart1.xml.rels#' + label
        require(link in sent['relations'] and link not in saved['relations'], 'X15 style relations')


def verify(folder):
    for name, digest in PAIRS.items():
        require(hashlib.sha256((folder/name).read_bytes()).hexdigest() == digest, 'uncertified External pair ' + name)
    numeric(folder/'Mokrew-Core2.xlsx', False, 0)
    numeric(folder/'External-Core2.xlsx', False, 1)
    for stem in ['Mokrew', 'External']:
        numeric(folder/(stem+'-复算.xlsx'), True, 1)
    print('X14 J29:J31 mathematical sum and mean verified against native and both recalculations')
    sent, saved = [chart(folder/f) for f in ('图表-隐藏列.xlsx', '图表-External.xlsx')]
    for suffix in ('', '-full'):
        check_drawings(sent, saved, chart(folder/('图表-重开'+suffix+'.xlsx')))
    print('X15 chart, axes, cache, anchor, theme and relations verified after both compile modes')


if __name__ == '__main__':
    verify(Path(sys.argv[1]))
