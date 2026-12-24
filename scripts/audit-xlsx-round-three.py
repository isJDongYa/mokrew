# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read the package structure independently and mutate in-memory copies as negative controls."""
from pathlib import Path
import sys, runpy, hashlib, json, posixpath
from xml.etree import ElementTree as E
from urllib.parse import unquote

A=Path(sys.argv[1])
read=runpy.run_path(str(Path(__file__).with_name('audit-xlsx-package.py')))['read']
sheet='xl/worksheets/sheet1.xml'
anchor='xl/drawings/drawing1.xml'
x='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
opaque='{urn:mokrew:third:opaque}'
def require(condition,why):
    if not condition:raise ValueError(why)
def tree(element):
    return (element.tag,sorted(element.attrib.items()),element.text or '',tuple(tree(c) for c in element))
def inspect(parts):
    rels={}
    for k,buf in parts.items():
        if not k.endswith('.rels'):continue
        parent=posixpath.dirname(posixpath.dirname(k))
        for n in E.fromstring(buf):
            if n.get('TargetMode')=='External':continue
            dst=posixpath.normpath(posixpath.join(parent,unquote(n.get('Target')).split('#')[0])).lstrip('/')
            require(dst in parts,'dangling reference')
            key=k+'#'+n.get('Id')
            require(key not in rels,'duplicate id')
            rels[key]=(n.get('Type'),dst)
    s=E.fromstring(parts[sheet])
    protected=s.find('.//'+opaque+'c')
    require(protected is not None,'opaque element lost')
    cells={c.get('r'):c for c in s.iter(x+'c')}
    original={k:tree(c) for k,c in cells.items() if not k.startswith('T')}
    return {'relations':rels,'opaque':tree(protected),'drawing':tree(E.fromstring(parts[anchor])),
       'binary':{k:hashlib.sha256(v).hexdigest() for k,v in parts.items() if k.startswith(('xl/media/','xl/embeddings/'))},
       'metadata':{k:tree(E.fromstring(v)) for k,v in parts.items() if k.startswith('xl/richData/') and k.endswith('.xml')},
       'unrelated':original,'metadata-index':cells['D2'].get('vm'),
       'formula':{k:(c.get('t','n'),c.findtext(x+'f'),c.findtext(x+'v')) for k,c in cells.items() if k.startswith('T')}}
def compare(before,after):
    actual=inspect(after)
    for k,v in before.items():
        if k!='formula':require(actual[k]==v,'changed '+k)
    f=actual['formula']
    require(len(f)==8 and all(v[1] and 'FIELDVALUE' in v[1] for v in f.values()),'unexpected formulas')
    require([f['T'+str(i)][0] for i in range(1,9)]==['n','b','e','e','e','str','str','e'],'changed result type')
    return actual
baseline=inspect(read(A/'rich-source.xlsx'))
# Formula edits invalidate the dependency cache, never the source cells.
chain=baseline['relations'].pop('xl/_rels/workbook.xml.rels#rCalculationOrder')
require(chain[0].endswith('/calcChain'),'unexpected relationship type')
left=read(A/'rich-incremental.xlsx')
require(chain[1] not in left,'stale calculation chain')
a=compare(baseline,left)
b=compare(baseline,read(A/'rich-full.xlsx'))
require(a==b,'AST outputs disagree')
relations='xl/worksheets/_rels/sheet1.xml.rels'
for name,path,old,new in [
 ('missing relationship target',relations,b'calibration-notes.xlsx',b'absent.xlsx'),
 ('wrong type',sheet,b'r="T2" t="b"',b'r="T2" t="str"'),
 ('extension collision',sheet,b'sealed',b'replaced'),
 ('anchor mismatch',anchor,b'<xdr:col>6</xdr:col>',b'<xdr:col>8</xdr:col>'),
 ('wrong metadata',sheet,b'vm="1"',b'vm="8"'),
 ('attachment loss','xl/embeddings/calibration-notes.xlsx',b'PK',b'XX')]:
    require(old in left[path],name+' mutation not exercised')
    try:compare(baseline,{**left,path:left[path].replace(old,new,1)})
    except ValueError as e:print(name,'rejected',str(e))
    else:raise AssertionError(name)
print('XML extensions, metadata, anchors, relationships, other cells and',len(a['binary']),'binary digests OK')
