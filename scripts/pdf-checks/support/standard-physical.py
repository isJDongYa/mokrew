# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read immutable physical-stream witnesses without PDF repairs."""
from hashlib import sha256
import json
from pathlib import Path
import re
import sys
import zlib
import pikepdf

base=Path(sys.argv[1])
def digest(data):
    return sha256(data).hexdigest()


def examine(stem):
    path=base/(stem+'.pdf')
    with pikepdf.open(path,attempt_recovery=False,inherit_page_attributes=False) as pdf:
        blocks=[]
        for n in [7,8,12]:
            obj=pdf.get_object((n,0))
            stored=obj.read_raw_bytes()
            assert len(stored)==obj.Length
            if '/F' in obj:
                assert n==8 and obj.Length==0 and obj.F.objgen==(9,0)
                assert obj.F.EF.F.objgen==obj.F.EF.UF.objgen==(11,0)
                data=obj.F.EF.F.read_bytes()
                assert obj.F.EF.F.Params.Size==len(data)
                if '/FFilter' in obj:
                    assert '/FlateDecode' in str(obj.FFilter)
                    data=zlib.decompress(data)
                else:assert stem=='raw-embedded'
            else:
                data=obj.read_bytes()
            if n!=12:
                assert obj.Type==pikepdf.Name('/ObjStm') and obj.N==1
                assert data[:obj.First].split()==([b'4',b'0'] if n==7 else [b'10',b'0'])
                # qpdf does not automatically follow a separate EF data stream
                # when looking up a compressed object. Resolve the declared
                # source, then parse the actual payload as a PDF dictionary.
                if n==8:
                    assert obj.Extends.objgen==(7,0)
                    member=pikepdf.Object.parse(data[obj.First:])
                    assert member.Type==pikepdf.Name('/ExtGState') and float(member.ca)==.3
                else:
                    assert b'/Fade 10 0 R' in data
                    assert pdf.pages[0].Resources.Font.F.BaseFont==pikepdf.Name('/Helvetica')
            else:
                assert obj.Type==pikepdf.Name('/XRef') and obj.Root.objgen==(1,0)
                assert list(obj.W)==[1,4,2] and obj.Size==13
                assert list(obj.get('/Index',[0,13]))==[0,13] and len(data)==13*7
                for target,stream in ((4,7),(10,8)):
                    row=data[target*7:(target+1)*7]
                    assert row[0]==2 and int.from_bytes(row[1:5],'big')==stream and row[5:]==b'\0\0'
            assert obj.DL==len(data)
            blocks.append(dict(physical=digest(stored),decoded=digest(data),length=len(data),keys=sorted(obj.keys())))
        if stem=='F167-edited':assert str(pdf.docinfo.Title)=='Physical stream probe'
        return blocks


results={}
for stem in ['F167','F167-edited','S11-126-set','S11-126-output','raw-inline','raw-embedded',
             'inline-switch','raw-table','paired-table','paired-objects','indirect-object']:
    blocks=examine(stem)
    results[stem]=blocks
    assert [v['decoded'] for v in blocks]==[v['decoded'] for v in results['F167']]
assert results['F167']==results['F167-edited']
assert results['S11-126-set']==results['S11-126-output']
reports={}
original=(base/'F167.pdf').read_bytes()
for path in sorted(base.glob('S11-*.json')):
    row=json.loads(path.read_bytes())
    span=row['before']['source']['valueSpan']
    start,end=span['startOffset'],span['endOffset']
    # All mutations share the slot in the unmodified source. A compact
    # spelling of the explicit Index pair can end before the slot boundary.
    end=original.index(b'>>\nstream',start)+2
    cases=[]
    for r in row['results']:
        data=(base/(path.stem+'-'+r['tag']+'.pdf')).read_bytes()
        assert digest(data)==r['sha256'] and data[:start]==original[:start] and data[end:]==original[end:]
        match=re.search(rb'/'+row['key'].encode()+rb'(?=[\s/[\]<>])',data[start:end])
        assert bool(match)==(r['tag']!='omit')
        if r['tag']=='type':
            assert data[start+match.end():].lstrip().startswith(b'false')
        if r['tag']=='indirect':
            assert data[start+match.end():].lstrip().startswith(b'6 0 R')
        cases.append(r['tag'])
    reports[path.stem]=cases
assert len(reports)==20
(base/'independent.json').write_text(json.dumps(dict(pikepdf=pikepdf.__version__,recovery=False,
    payload='read the EF stream, inflate the separate payload, parse the dictionary',blocks=results,controls=reports),indent=2))
print('checked physical fields',len(reports))
