# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Recompute cached results from the independently reopened sheet XML."""
from decimal import Decimal, ROUND_HALF_UP
from hashlib import sha256
from pathlib import Path
import json
import sys
import zipfile
import xml.etree.ElementTree as xml

def table(book, index=1):
    with zipfile.ZipFile(book) as package:
        assert package.testzip() is None
        tree=xml.fromstring(package.read(f'xl/worksheets/sheet{index}.xml'))
        return {c.attrib['r']:(c.findtext('{*}f'),c.findtext('{*}v'),c.get('t','n')) for c in tree.findall('.//{*}c')}

def verify(book,receipt):
    assert sha256(book.read_bytes()).hexdigest()==receipt['output']
    cells=table(book)
    results={}
    def test(ref,expected):
        expr,value,kind=cells[ref]
        assert expr and kind=='n' and value is not None,(ref,cells[ref])
        assert abs(Decimal(value)-expected)<Decimal('0.00000000000001'),(ref,expr,value,expected)
        results[ref]=value
    factor=int(table(book,2)['B1'][1])
    a=int(cells['A1'][1])
    test('B1',a+1)
    test('C1',(a+1)*factor)
    test('D1',(a+1)*factor*(1 if a>500 else -1))
    test('E1',Decimal(1)/(a-417) if a!=417 else -99)
    total=0
    for i in range(3,16003):
        v=i-2
        assert int(cells['A'+str(i)][1])==v
        amount=(v+a)*factor
        total+=amount
        test('B'+str(i),v+a)
        test('C'+str(i),amount)
        test('D'+str(i),amount if v%2==0 else -amount)
        test('E'+str(i),(Decimal(amount)/7).quantize(Decimal('.001'),rounding=ROUND_HALF_UP))
    test('F1',total)
    assert len(results)==sum(v[0]!=None for v in cells.values())==64005
    return dict(build=receipt['build'],sha=receipt['output'],factor=factor,a=a,total=total,
                count=len(results),resultHash=sha256(json.dumps(results,sort_keys=True).encode()).hexdigest())

if __name__=='__main__':
    if not __debug__:
        sys.exit('Assertions required')
    root,build=Path(sys.argv[1]),sys.argv[2]
    results={}
    for key in ('threshold','rate'):
        results[key]=verify(root/(key+'.xlsx'),json.loads((root/(key+'.json')).read_text()))
        row=results[key]
        assert row['build']==build
        assert (row['a'],row['factor'])==((501,3) if key=='threshold' else (417,7))
        print(key,row['count'],row['total'])
    (root/'independent.json').write_text(json.dumps(results,indent=2)+'\n')
