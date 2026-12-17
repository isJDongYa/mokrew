"""Check P130/P131 transforms and line stations on disk, without importing the editor."""
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from math import cos, sin, radians, dist
from pathlib import Path
from zipfile import ZipFile
import gzip
import json
import sys
import xml.etree.ElementTree as ET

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
            box = {}
            if xf is not None:
                for key in ('off', 'ext', 'chOff', 'chExt'):
                    pair = xf.find('{*}'+key)
                    if pair is not None:
                        fields = ('cx', 'cy') if key.endswith(('ext', 'Ext')) else ('x', 'y')
                        box[key] = [int(pair.get(field)) for field in fields]
                box.update(rot=int(xf.get('rot', 0)), h=xf.get('flipH') in ('true', '1'),
                           v=xf.get('flipV') in ('true', '1'))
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
    def project(ident, point):
        # Use shape-local distances and the complete chain of group coordinate maps.
        for i, node in enumerate([ident]+shapes[ident]['parents']):
            box = shapes[node]['box']
            w, h = box['ext']
            x, y = point
            if i:
                x = (x-box['chOff'][0])*w/box['chExt'][0]
                y = (y-box['chOff'][1])*h/box['chExt'][1]
            u = (x-w/2)*(-1 if box['h'] else 1)
            v = (y-h/2)*(-1 if box['v'] else 1)
            angle = radians(box['rot']/60000)
            point = (box['off'][0]+w/2+cos(angle)*u-sin(angle)*v,
                     box['off'][1]+h/2+sin(angle)*u+cos(angle)*v)
        return point

    observations = []
    assert {k for k, v in shapes.items() if v['kind'] == 'cxnSp'} == set(BINDINGS)
    for line, pairs in BINDINGS.items():
        assert shapes[line]['sites'] == pairs, ('binding', line)
        assert shapes[line]['preset'] == 'straightConnector1'
        for end, (target, index) in enumerate(pairs):
            assert shapes[target]['preset'] == 'rect'
            w, h = shapes[target]['box']['ext']
            station = project(target, (0 if index == 1 else w, h/2))
            actual = project(line, shapes[line]['box']['ext'] if end else (0, 0))
            error = dist(station, actual)
            assert error < 3, ('endpoint', line, end, station, actual, error)
            observations.append(dict(line=line, target=target, site=index, expected=station,
                                     actual=actual, errorEMU=error))
    return observations


def parts(blob):
    with ZipFile(BytesIO(blob)) as z:
        paths = [p for p in z.namelist() if not p.endswith('/')]
        assert len(paths) == len(set(paths))
        return {p: z.read(p) for p in paths}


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

def main(original, external, output):
    evidence = dict(sources={}, rows=[], negatives={}, crossChecks={})
    reference = {}
    for name, root in (('original', original), ('external', external)):
        ui = json.loads((root/'handoff-ui-stages.json').read_bytes())
        evidence['sources'][name] = dict(desktop=ui, native={})
        assert not ui['pilots'] and not ui['superseded']
        assert ui['tree'] == evidence['sources']['original']['desktop']['tree']
        for code in ('P130', 'P131'):
            folder = root/'reference'/code
            manifest = json.loads((folder/'report.json').read_bytes())
            assert manifest['tree'] == ui['tree']
            evidence['sources'][name]['native'][code] = manifest
            source = (folder/'input.pptx').read_bytes()
            assert sha256(source).hexdigest() == manifest['source']
            initial = parts(source)
            size = ET.fromstring(initial['ppt/presentation.xml']).find('./{*}sldSz')
            assert (int(size.get('cx')), int(size.get('cy'))) == (12192000,6858000)
            pages = [drawing(ET.fromstring(initial[f'ppt/slides/slide{i}.xml'])) for i in range(1,4)]
            baseline = pages[2]
            assert baseline[78]['parents'] == [79] and baseline[71]['parents'] == [78,79]
            assert baseline[75]['parents'] == ([] if code == 'P130' else [92])
            assert baseline[77]['parents'] == [79]
            props = 'ppt/viewProps.xml'
            evidence['crossChecks'][name+code] = dict(pageDrawings=pages, size=size.attrib,
                viewProps=initial[props].decode() if props in initial else None)
            files = [('input', 0, folder/'input.pptx', manifest['source'])]
            for i, edit in enumerate(manifest['stages'],1):
                letter = edit['step']
                files.append(('incremental',i,folder/(letter+'.pptx'),edit['to']))
                files.append(('full',i,folder/(letter+'-full.pptx'),edit['full']))
            for mode in ('inplace', 'saveAs'):
                record, = [r for r in ui['records'] if r['code']==code and r['mode']==mode]
                assert record['source']==manifest['source']
                if name == 'external':
                    assert record['externalNoEdit'] == dict(input=evidence['sources']['original']['native'][code]['source'],
                                                        output=manifest['source'])
                for i, edit in enumerate(record['stages'],1):
                    path = root/'runs'/code/mode/code/mode/(edit['step']+'.pptx')
                    files.append((mode,i,path,edit['output']))
            assert len(files) == 13
            for mode, step, path, expected in files:
                blob = path.read_bytes()
                assert sha256(blob).hexdigest() == expected
                archive = parts(blob)
                assert archive.keys() == initial.keys()
                assert [k for k in initial if initial[k] != archive[k]] == ([SLIDE] if step else [])
                shapes = drawing(ET.fromstring(archive[SLIDE]))
                check_change(code,baseline,shapes,step)
                sites = inspect(shapes)
                key = code,step
                assert list(reference.setdefault(key, shapes).items()) == list(shapes.items()), (name, code, mode, step)
                if mode=='saveAs' and step==3:
                    evidence['negatives'][name+code]=negatives(shapes)
                evidence['rows'].append(dict(source=name,code=code,mode=mode,step=step,sha256=expected,
                    slideSha256=sha256(archive[SLIDE]).hexdigest(),shapes=shapes,sites=sites))
    for code in ('P130','P131'):
        a,b=[evidence['crossChecks'][name+code]['pageDrawings'] for name in ('original','external')]
        matches = [list(x.items()) == list(y.items()) for x, y in zip(a, b, strict=True)]
        assert all(matches), (code, matches)
        print(code, 'same page drawing fields and order', matches)
    errors = [s['errorEMU'] for r in evidence['rows'] for s in r['sites']]
    print(len(evidence['rows']), len(errors), 'max EMU', max(errors), 'caught',
          sum(map(len,evidence['negatives'].values())))
    with output.open('xb') as f:
        f.write(gzip.compress(json.dumps(evidence, ensure_ascii=False, separators=(',',':')).encode(),mtime=0))


if __name__ == '__main__':
    main(*map(Path,sys.argv[1:]))
