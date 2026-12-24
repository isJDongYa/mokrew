# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently inspect disk copies and render page invariants."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import xml.etree.ElementTree as ET

import pikepdf

root = Path(sys.argv[1])
def digest(data):
    return hashlib.sha256(data).hexdigest()

def inspect(pdf, case, after):
    root = pdf.Root
    if case == 'S04-008':
        line = pdf.get_object(12, 0)
        appearance = line.AP.N.read_bytes()
        if after:
            assert b'(35 cm) Tj' in appearance
            assert float(line.Measure.X[0].C) == .35 and line.Measure.D[0].C == 1
            assert str(line.Measure.X[0].U) == str(line.Measure.D[0].U) == 'cm'
            assert '/Y' not in line.Measure and '/CYX' not in line.Measure
        else:
            assert line.Measure.objgen == (8, 0)
        assert pdf.get_object(14, 0).Measure.objgen == (8, 0)
        return {'appearance':digest(appearance), 'shared':str(pdf.get_object(8, 0).R)}
    if case == 'S04-015':
        spec = root.AF[0]
        assert spec.objgen == pdf.get_object(11, 0).FS.objgen == (8, 0)
        assert str(spec.F) == str(spec.UF) == ('清单-北.csv' if after else 'manifest.csv')
        assert spec.EF.F.objgen == spec.EF.UF.objgen
        assert spec.EF.DOS.read_bytes() == b'platform version'
        data = spec.EF.F.read_bytes()
        assert data == b'item,weight\ncrane,' + (b'31' if after else b'18') + b'\n'
        assert pdf.get_object(14, 0).EF.F.read_bytes() == b'item,weight\ncrane,18\n'
        return {'filename':str(spec.F), 'stream':spec.EF.F.objgen, 'bytes':digest(data)}
    if case == 'S04-016':
        links = [[(v.objgen[0],str(v.AFRelationship)) for v in p.AF] for p in pdf.pages]
        assert links == [[(8,'/Data'),(12,'/Supplement')],[(14,'/Source' if after else '/Alternative')]]
        return {'pages':links}
    if case.startswith('S04-021'):
        xml = ET.fromstring(root.Metadata.read_bytes())
        ns = {'dc':'http://purl.org/dc/elements/1.1/','rdf':'http://www.w3.org/1999/02/22-rdf-syntax-ns#'}
        titles = {v.attrib['{http://www.w3.org/XML/1998/namespace}lang']:v.text
                  for v in xml.findall('.//dc:title/rdf:Alt/rdf:li',ns)}
        old = 'Harbor XMP index'
        assert titles == {'x-default':'码头归档 & Pier <3>' if after else old,
                         'de-DE':old if case.endswith('-equal') else 'Hafenakte'}
        survey = '{https://example.invalid/ns/survey}'
        if case.endswith('-equal'):
            assert xml.find('.//rdf:Description',ns).attrib[survey+'Region'] == 'West'
        assert xml.find('.//'+survey+'SurveyId').text == 'HARBOR-43'
        assert pdf.pages[0].Metadata.objgen == (8,0)
        return {'titles':titles, 'page':digest(pdf.pages[0].Metadata.read_bytes())}
    assert case == 'S04-022'
    assert root.DPartRoot.DPartRootNode.objgen == (9,0)
    links = [p.DPart.objgen[0] for p in pdf.pages]
    assert links == [10,10 if after else 11,11]
    for v in (10,11):
        part = pdf.get_object(v,0)
        assert part.Parent.objgen == (9,0)
        indices = [i for i,x in enumerate(links) if x == v]
        assert part.Start.objgen == pdf.pages[indices[0]].objgen
        assert part.get('/End',part.Start).objgen == pdf.pages[indices[-1]].objgen
    assert pdf.get_object(10,0).DPM.Copies == 18
    return {'pages':links}

def measure(case, part):
    source = root/(case+'-'+part+'.pdf')
    with pikepdf.open(source,attempt_recovery=False) as pdf:
        details = inspect(pdf,case,part=='out')
        for number in range(1,len(pdf.pages)+1):
            prefix = root/(source.stem+'-'+str(number))
            subprocess.run(['pdftoppm','-singlefile','-f',str(number),'-l',str(number),'-r','86',
                            '-png',str(source),str(prefix)],check=True)
            details['page'+str(number)] = digest(prefix.with_suffix('.png').read_bytes())
    return details

results = {}
for key in ['S04-008','S04-015','S04-016','S04-021','S04-021-equal','S04-022']:
    before, after = [measure(key,part) for part in ['in','out']]
    assert before != after
    for k in before:
        if (k.startswith('page') and k != 'pages') or k == 'shared':
            assert (before[k] != after[k]) == (key == 'S04-008' and k=='page1')
    results[key] = {'before':before,'after':after}
(root/'independent.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print('PASS',list(results))
