# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check P130/P131 transforms and line stations on disk, without importing the editor."""
from copy import deepcopy
from math import dist
from pathlib import Path
import gzip
import json
import sys
import xml.etree.ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parent))
from geometry import add, project, read_box, transform
from paired_packages import compare_record, digest, dump, read_package

if not __debug__:
    raise RuntimeError("run without -O")
SLIDE = "ppt/slides/slide3.xml"
BINDINGS = {73: [(71, 1), (72, 3)], 77: [(72, 1), (75, 3)]}


def drawing(page):
    shapes = {}

    def visit(container, parents):
        for obj in container:
            kind = obj.tag.rsplit('}', 1)[-1]
            if kind not in ('sp', 'cxnSp', 'grpSp', 'pic', 'graphicFrame'):
                continue
            ident = int(obj.find('./*/{*}cNvPr').get('id'))
            assert ident not in shapes
            xf = obj.find('./*/{*}xfrm')
            if xf is None:
                xf = obj.find('./{*}xfrm')
            box = read_box(xf) if xf is not None else {}
            geom = obj.find('./*/{*}prstGeom')
            sites = []
            if kind == 'cxnSp':
                for key in ('stCxn', 'endCxn'):
                    tag = obj.find('./{*}nvCxnSpPr/{*}cNvCxnSpPr/{*}'+key)
                    sites.append((int(tag.get('id')), int(tag.get('idx'))))
            shapes[ident] = dict(kind=kind, parents=parents, box=box, sites=sites,
                                 preset=geom.get('prst') if geom is not None else None)
            if kind == 'grpSp':
                visit(obj, [ident]+parents)

    visit(page.find('./{*}cSld/{*}spTree'), [])
    return shapes


def inspect(shapes):
    def station(ident, point):
        box = shapes[ident]['box']
        parents = [transform(shapes[i]['box'], True) for i in shapes[ident]['parents']]
        return project(transform(box), parents, add(box['off'], point))

    observations = []
    assert {k for k, v in shapes.items() if v['kind'] == 'cxnSp'} == set(BINDINGS)
    for line, pairs in BINDINGS.items():
        assert shapes[line]['sites'] == pairs, ('binding', line)
        assert shapes[line]['preset'] == 'straightConnector1'
        for end, (target, index) in enumerate(pairs):
            assert shapes[target]['preset'] == 'rect'
            w, h = shapes[target]['box']['ext']
            expected = station(target, (0 if index == 1 else w, h/2))
            actual = station(line, shapes[line]['box']['ext'] if end else (0, 0))
            error = dist(expected, actual)
            assert error < 3, ('endpoint', line, end, expected, actual, error)
            observations.append(dict(line=line, target=target, site=index, expected=expected,
                                     actual=actual, errorEMU=error))
    return observations


def check_change(code, baseline, current, step):
    expected = deepcopy(baseline)
    # Endpoints can be recomputed, but group membership and site references must not change.
    for line in BINDINGS:
        expected[line]['box'] = current[line]['box']
    if step:
        moved = 78 if code == 'P130' else 71
        expected[moved]['box']['off'][0] += 127000
        if step >= 2:
            if code == 'P130':
                expected[79]['box']['rot'] = 31*60000
            else:
                expected[92]['box']['ext'][0] += 254000
        if step == 3:
            expected[moved]['box']['off'][1] += 63500
    assert expected == current, (code, step, [k for k in expected if expected[k] != current.get(k)])


def negatives(shapes):
    caught = []
    for which, why in [('wrong site','binding'), ('moved endpoint','endpoint'),
                       ('unaccounted parent offset','endpoint')]:
        trial = deepcopy(shapes)
        if which == 'wrong site':
            trial[73]['sites'][1] = (72, 1)
        elif which == 'moved endpoint':
            trial[77]['box']['off'][0] += 127000
        else:
            trial[78]['box']['chOff'][1] += 254000
        try:
            inspect(trial)
        except AssertionError as error:
            assert error.args[0][0] == why
            caught.append([which, error.args[0]])
        else:
            raise AssertionError(which)
    return caught


def receipts(data, name, code, folder, build):
    report = data['sources'][name]
    native, ui = report['native'][code], report['desktop']
    assert native['tree'] == ui['tree'] == data['sources']['original']['desktop']['tree']
    assert not ui['pilots'] and not ui['superseded'] and len(ui['records']) == 4
    current = json.loads((folder/'report.json').read_bytes())
    assert current == dict(native, tree=build)
    initial = native['source']
    stages = [('input', 0, initial, 'input.pptx')]
    assert [s['step'] for s in native['stages']] == list('ABC')
    previous = initial
    for i, edit in enumerate(native['stages'], 1):
        assert edit['from'] == previous and edit['parts'] == [SLIDE]
        previous = edit['to']
        stages.append(('incremental', i, previous, edit['step']+'.pptx'))
        stages.append(('full', i, edit['full'], edit['step']+'-full.pptx'))
    for mode in ('inplace', 'saveAs'):
        record, = [r for r in ui['records'] if r['code'] == code and r['mode'] == mode]
        assert record['source'] == initial and record['tree'] == ui['tree']
        if name != 'original':
            link, = [v for k, v in record.items() if k.endswith('NoEdit')]
            source = data['sources']['original']['native'][code]['source']
            assert link == dict(input=source, output=initial)
        for i, (edit, target) in enumerate(zip(record['stages'], native['stages'], strict=True), 1):
            assert edit['step'] == target['step'] and edit['prior'] == target['from']
            assert edit['output'] == edit['reference'] == target['to']
            assert not edit['referenceDelta'] and edit['parts'] == [SLIDE]
            order = ['start', 'live', 'undo', 'redo', 'saved', 'reopened']
            assert [edit[key]['dirty'] for key in order] == [False, True, False, True, False, False]
            stages.append((mode, i, edit['output'], None))
    assert len(stages) == 13
    return stages


def starting_drawings(package, report, code):
    size = ET.fromstring(package.read('ppt/presentation.xml')).find('./{*}sldSz')
    assert (int(size.get('cx')), int(size.get('cy'))) == (12192000, 6858000)
    pages = [drawing(ET.fromstring(package.read(f'ppt/slides/slide{i}.xml'))) for i in range(1, 4)]
    baseline = pages[2]
    assert baseline[78]['parents'] == [79] and baseline[71]['parents'] == [78, 79]
    assert baseline[75]['parents'] == ([] if code == 'P130' else [92])
    assert baseline[77]['parents'] == [79]
    props = 'ppt/viewProps.xml'
    actual = dict(pageDrawings=pages, size=size.attrib,
                  viewProps=package.read(props).decode() if props in package.names.values() else None)
    compare_record(code, actual, report)
    return pages


def verify_positions(actual, prior):
    for left, right in zip(actual, prior, strict=True):
        for field in ('line', 'target', 'site'):
            assert left[field] == right[field]
        for field in ('expected', 'actual'):
            assert dist(left[field], right[field]) < 1e-7
        assert abs(left['errorEMU'] - right['errorEMU']) < 1e-7


def main(directory, output, build):
    data = json.loads(gzip.decompress((directory/'connections.json.gz').read_bytes()))
    comparisons = {(x['source'], x['code'], x['mode'], x['step']): x for x in data['rows']}
    assert len(comparisons) == len(data['rows']) == 52
    references, drawings, controls, rows = {}, {}, {}, []
    for source in data['sources']:
        label = 'original' if source == 'original' else 'resaved'
        for code in ('P130', 'P131'):
            folder = output/label/code
            for mode, step, expected, path in receipts(data, source, code, folder, build):
                old = comparisons.pop((source, code, mode, step))
                assert expected == old['sha256']
                package = read_package(directory/(expected+'.pptx'), expected)
                if path:
                    assert digest((folder/path).read_bytes()) == package.digest
                if not step:
                    initial = package
                    pages = starting_drawings(initial, data['crossChecks'][source+code], code)
                    order = [list(items.items()) for items in pages]
                    assert drawings.setdefault(code, order) == order
                    baseline = pages[2]
                assert package.names == initial.names
                changed = [p for p in initial.names.values() if package.read(p) != initial.read(p)]
                assert changed == ([SLIDE] if step else [])
                slide = package.read(SLIDE)
                assert digest(slide) == old['slideSha256']
                shapes = drawing(ET.fromstring(slide))
                compare_record(code, shapes, old['shapes'])
                check_change(code, baseline, shapes, step)
                assert references.setdefault((code, step), list(shapes.items())) == list(shapes.items())
                sites = inspect(shapes)
                verify_positions(sites, old['sites'])
                if mode == 'saveAs' and step == 3:
                    caught = negatives(shapes)
                    assert [(k, e[:2]) for k, e in caught] == [(k, tuple(e[:2])) for k, e in data['negatives'][source+code]]
                    controls[label+code] = caught
                rows.append(dict(source=label, code=code, mode=mode, step=step, sha256=expected,
                                 slideSha256=digest(slide), shapes=shapes, sites=sites))
    assert not comparisons and len(controls) == 4 and len(references) == 8
    errors = [s['errorEMU'] for r in rows for s in r['sites']]
    assert len(errors) == 208
    result = dict(build=build, rows=rows, negatives=controls, maxErrorEMU=max(errors))
    (output/'independent.json').write_bytes(dump(result))
    print(len(rows), 'packages,', len(errors), 'endpoints, maximum error', max(errors), 'EMU')


if __name__ == '__main__':
    main(Path(sys.argv[1]), Path(sys.argv[2]), sys.argv[3])
