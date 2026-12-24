# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read the actual array boundaries and denominators without repair."""
import json
import sys
from pathlib import Path
import pikepdf

folder = Path(sys.argv[1])
trials = json.loads((folder/'unit-cases.json').read_text())
report = {}
for row in trials:
    if 'file' in row:
        for suffix in ['longer', 'restored']:
            name = row['file']+'-'+suffix
            with pikepdf.open(folder/(name+'.pdf'),attempt_recovery=False) as pdf:
                formats = pdf.get_object(row['n'],0)['/'+row['key']]
                assert len(formats) == row['index'] + (2 if suffix=='longer' else 1)
                unit = formats[row['index']]
                if row['file']=='F239':
                    assert unit.objgen == (7,0) and str(unit.F)=='/D' and unit.D==100 and unit.FD
                else:
                    assert unit.D==10 and '/F' not in unit
                if suffix=='longer':
                    assert formats[-1].C==10 and formats[-1].D==10 and formats[-1].FD
                report[name] = dict(count=len(formats),D=unit.D)
    else:
        with pikepdf.open(folder/(row['id']+'.pdf'),attempt_recovery=False) as pdf:
            unit = pdf.get_object(8,0).D[-1]
            assert unit.objgen == (7,0)
            assert str(unit.F)=='/'+row['mode'] and unit.FD==row['keep']
            assert unit.get('/D')==row.get('denominator')
            report[row['id']]=dict(F=str(unit.F),FD=unit.FD,D=unit.get('/D'))
with pikepdf.open(folder/'invalid-decimal.pdf',attempt_recovery=False) as pdf:
    bad = pdf.get_object(7,0).X[0]
    assert bad.D==16 and '/F' not in bad
    report['invalid-decimal']=bad.D
assert len(report)==12
(folder/'units-checked.json').write_text(json.dumps(report,indent=2))
print('verified',len(report))
