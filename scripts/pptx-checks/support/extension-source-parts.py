# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent MC fallback selection, chart cache, and diagram association checks."""
from collections import Counter
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

out, installed, alternate = map(Path, sys.argv[1:])
schemas = Schemas(installed, alternate, 'T')
parser = xml.XMLParser(resolve_entities=False, no_network=True, remove_comments=True)
mc = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
modern = '{http://schemas.microsoft.com/office/drawing/2007/8/2/chart}'
drawing = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
chart = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
diagram = '{http://schemas.openxmlformats.org/drawingml/2006/diagram}'
cached = '{http://schemas.microsoft.com/office/drawing/2008/diagram}'
body = 'ppt/charts/chart1.xml'
validators = {kind: [schemas.compile(edition, 'dml-' + kind + '.xsd')[1] for edition in 'EI']
              for kind in ('chart','diagram')}
counts = Counter()


def read(name, digest):
    path = out/name
    assert sha256(path.read_bytes()).hexdigest() == digest, path
    with ZipFile(path) as package:
        assert package.testzip() is None
        return {n: package.read(n) for n in package.namelist() if not n.endswith('/')}


def node(el):
    return el.tag, dict(el.attrib), el.text or '', list(map(node,el))


def check_schema(kind, root, valid=True):
    for schema in validators[kind]:
        assert schema.validate(root) == valid, schema.error_log
        if not valid:
            assert 'maxInclusive' in str(schema.error_log), schema.error_log
        counts[kind + ('Valid' if valid else 'OutOfRange')] += 1


def check_chart(parts, example, after):
    root = xml.fromstring(parts[body], parser)
    alternate = root.find(mc+'AlternateContent')
    if example.startswith('conflict-'):
        assert alternate is None
        assert root.find(chart+'style').get('val') == ('45' if after else '10')
        keep = root.find('.//{http://schemas.microsoft.com/office/drawing/2012/chart}filteredBarSeries')
        assert keep is not None and any(el.text=='999' for el in keep.iter(chart+'v'))
        assert root.find('.//'+chart+'ser/'+chart+'val//'+chart+'pt/'+chart+'v').text == '42'
    else:
        assert root.find(chart+'style') is None
        choices = alternate.findall(mc+'Choice')
        eligible = [branch for branch in choices if all(branch.nsmap[p] == modern[1:-1] for p in branch.get('Requires').split())]
        assert len(eligible)==1
        primary = int(eligible[0].find(modern+'style').get('val'))
        if example=='style-1':
            assert choices[0].find('{urn:unavailable}style').get('val')=='121'
        fallback = alternate.find(mc+'Fallback/'+chart+'style')
        old = None if fallback is None else int(fallback.get('val'))
        if example.startswith('style-'):
            i = int(example.split('-')[1])
            expected = 49-i if after else i
            assert (primary,old)==(100+expected,expected)
        else:
            values={'mismatch':(110,10 if after else 20),'missing':(110,None),'low':(100,10),'high':(149,10),'bad-fallback':(110,49)}
            assert (primary,old)==values[example]
        if fallback is not None:
            root.replace(alternate,fallback)
        else:
            root.remove(alternate)
        overrides = root.findall('.//'+chart+'ser/'+chart+'dPt')
        index = [int(item.find(chart+'idx').get('val')) for item in overrides]
        assert index == ([0] if after and example!='mismatch' else [0,1])
        assert overrides[0].find('.//'+drawing+'srgbClr').get('val')=='880044'
    check_schema('chart',root,example!='bad-fallback')
    series = root.findall('.//'+chart+'barChart/'+chart+'ser')
    assert len(series)==2
    return [(node(s.find(chart+'idx')),node(s.find(chart+'order')),node(s.find(chart+'cat')),node(s.find(chart+'val')),
             node(s.find(chart+'tx'))) for s in series]


def check_diagram(parts,case,after):
    description = case['result']
    data = xml.fromstring(parts[description['parts']['data']],parser)
    view = xml.fromstring(parts[description['parts']['drawing']],parser)
    check_schema('diagram',data)
    points = {item.get('modelId'):item for item in data.findall('.//'+diagram+'pt')}
    target = description['node']
    ids = {target}
    for key, point in points.items():
        properties = point.find(diagram+'prSet')
        if properties is not None and properties.get('presAssocID')==target:
            ids.add(key)
    draws = [s for s in view.iter(cached+'sp') if s.get('modelId') in ids and s.find(cached+'txBody') is not None]
    changed = after and case['id']=='cache-direct'
    text = lambda el: ''.join(n.text or '' for n in el.iter(drawing+'t'))
    assert text(points[target])==('Valve record 8' if changed else 'Pressure log')
    assert len(draws)==1 and text(draws[0])==('Valve record 8' if changed else 'Stale record')
    return [s.get('modelId') for s in draws]


examples = ['style-'+str(i) for i in range(1,49)] + ['mismatch','low','high','missing','bad-fallback',
            'conflict-idx','conflict-order','cache-direct','cache-adjacent']
records=[]
for example in examples:
    case=loads((out/(example+'.json')).read_text())
    before=read(example+'.pptx',case['source'])
    is_diagram=example.startswith('cache-')
    reference=check_diagram(before,case,False) if is_diagram else check_chart(before,example,False)
    assert len(case['writes'])==2
    for saved in case['writes']:
        written=read(saved['file'],saved['sha256'])
        assert before.keys()==written.keys()
        assert sorted(n for n in before if before[n]!=written[n])==sorted(case['allowed'])
        current=check_diagram(written,case,True) if is_diagram else check_chart(written,example,True)
        assert current==reference,example
        if example.startswith('conflict-'):
            extract=lambda data:node(xml.fromstring(data[body],parser).find('.//'+chart+'barChart/'+chart+'extLst'))
            assert extract(written)==extract(before)
    records.append(case)
summary={'counts':dict(counts),'cases':records}
(out/'standard-extension-sources.json').write_text(dumps(summary,ensure_ascii=False,indent=2)+'\n')
print(len(records),counts)
