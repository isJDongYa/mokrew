# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Physical positions checked with an independent page tree and hint stream."""
import json
import re
import struct
from hashlib import sha256
from pathlib import Path
import subprocess
import sys
import pikepdf

folder = Path(sys.argv[1])
report = json.loads((folder/'history.json').read_bytes())
results = {}


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def raster(stem, count):
    source = folder / (stem+'.pdf')
    images = []
    for i in range(1,count+1):
        prefix = folder / (stem+'-'+str(i))
        subprocess.run(['pdftoppm','-png','-singlefile','-f',str(i),'-l',str(i),'-r','72',
                        str(source),str(prefix)],check=True)
        images.append(digest(prefix.with_suffix('.png')))
    return images


def original(stem, key):
    path=folder/(stem+'.pdf')
    data=path.read_bytes()
    claimed=report[key]['fields']
    with pikepdf.Pdf.open(path,attempt_recovery=False) as pdf:
        params=pdf.get_object(tuple(map(int,report[key]['report']['parameterRef'].split(':'))))
        for k,v in claimed.items():
            assert params['/'+k]==v,k
        pages=[p.objgen for p in pdf.pages]
        assert params.Linearized==1 and params.L==len(data) and params.N==len(pages)
        index=params.get('/P',0)
        assert pages[index]==(params.O,0)
        offset,size=map(int,params.H)
        hint=data[offset:offset+size]
        assert hint.rstrip().endswith(b'endobj')
        number=int(hint.split(None,1)[0])
        stream=pdf.get_object((number,0)).read_bytes()
        minimum,first,object_bits,min_len,length_bits=struct.unpack_from('>IIHIH',stream)
        assert minimum>0 and 0<=object_bits<=32 and 0<=length_bits<=32
        lengths=36+(object_bits*len(pages)+7)//8
        mask=int.from_bytes(stream[lengths:lengths+4].ljust(4,b'\x00'),'big')
        expected=min_len+(mask>>(32-length_bits))
        start=first+size if first>=offset else first
        assert data[start:].startswith(('%d 0 obj'%params.O).encode())
        assert start+expected==params.E and data[:params.E].rstrip().endswith(b'endobj')
        target=data[params.T:].lstrip()
        if key=='first':
            assert re.match(rb'\d+\s+0\s+obj',target)
            assert b'/XRef' in target.split(b'stream')[0]
        else:
            assert re.match(rb'0000000000\s+65535\s+f',target)
        ok=pdf.check_linearization()
        warnings=[v.replace(str(path),stem) for v in pdf.get_warnings()]
        if key=='ordinary':assert ok and not warnings
        return dict(wholeFileCheck=ok,warnings=warnings,pages=pages,index=index,start=start,
                    boundary=start+expected,mainEntry=params.T,sha256=digest(path))


for stem,key in [('F206','nonzero'),('F123-revision','first'),('first-page','ordinary')]:
    result=original(stem,key)
    results[stem]=result
    if key=='first':
        continue
    result['renders']=raster(stem,len(result['pages']))
    for suffix in ('-edit','-full'):
        path=folder/(stem+suffix+'.pdf')
        with pikepdf.Pdf.open(path,attempt_recovery=False) as pdf:
            assert not pdf.is_linearized and len(pdf.pages)==len(result['pages'])
            assert str(pdf.docinfo.Title)=='Linearization proof '+stem
            assert result['renders']==raster(stem+suffix,len(result['pages']))
        result[suffix]=digest(path)

assert (folder/'F123-current.pdf').read_bytes().startswith((folder/'F123-revision.pdf').read_bytes())
for record in folder.glob('entry-*.json'):
    case=json.loads(record.read_bytes())
    for label,item in case['record'].items():
        path=folder/(case['key']+'-'+label+'.pdf')
        assert item['hash']==digest(path)
        with pikepdf.open(path,attempt_recovery=False) as pdf:
            assert [p.objgen for p in pdf.pages]==[(1,0),(7,0)]
            obj=pdf.get_object((4,0))
            key='/'+case['key']
            if label=='missing': assert key not in obj
            elif label=='indirect': assert obj[key].objgen==(1,0)
            elif label=='wrongType': assert obj[key] is False
            else: assert obj[key]!=case['value']
(folder/'independent.json').write_text(json.dumps(results,indent=2))
print('all parameter, order and raster comparisons passed')
