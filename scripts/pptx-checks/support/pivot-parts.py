# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently verify the chart, embedded workbook and cache references."""
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import posixpath
import sys
from zipfile import ZipFile

from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

output, installed, alternate = map(Path, sys.argv[1:])
schemas = Schemas(installed,alternate,'T')
records = json.loads((output / 'standard-chart-pivot.json').read_text())
digest = lambda data: sha256(data).hexdigest()
chart = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
sheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ns = dict(c=chart, s=sheet, r=rel,
          x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
          x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main',
          c14='http://schemas.microsoft.com/office/drawing/2007/8/2/chart',
          c15='http://schemas.microsoft.com/office/drawing/2012/chart',
          c16='http://schemas.microsoft.com/office/drawing/2014/chart')
chart_schemas={v:schemas.compile(v[0],'dml-chart.xsd')[1] for v in ('ET','IT')}
workbook_schema=schemas.compile('E','sml.xsd')[1]
def find(root,path):
    item=root.find(path,ns)
    assert item is not None, path
    return item

def values(root,path):
    return root.xpath(path,namespaces=ns)

def link(z,source,kind,rid=None):
    directory,base=posixpath.split(source)
    key=posixpath.join(directory,'_rels',base+'.rels')
    rows=[entry for entry in xml.fromstring(z.read(key)) if entry.get('Type')==rel+'/'+kind
          and (not rid or entry.get('Id')==rid)]
    assert len(rows)==1 and rows[0].get('TargetMode','Internal')=='Internal'
    target=posixpath.normpath(posixpath.join(directory,rows[0].get('Target'))).lstrip('/')
    assert target in z.namelist()
    return target

def validate_workbook(content):
    z=ZipFile(BytesIO(content))
    main=link(z,'','officeDocument')
    root=xml.fromstring(z.read(main))
    worksheets=[]
    for item in root.findall('s:sheets/s:sheet',ns):
        worksheets.append(link(z,main,'worksheet',item.get('{'+rel+'}id')))
    assert len(worksheets)==1
    for part in z.namelist():
        if part.endswith('.rels'):
            assert not any(row.get('TargetMode')=='External' for row in xml.fromstring(z.read(part)))
            if part!='xl/_rels/workbook.xml.rels':
                assert not any(row.get('Type')==rel+'/pivotTable' for row in xml.fromstring(z.read(part)))
    ref=find(root,'s:extLst/s:ext/x15:pivotTableReferences/x15:pivotTableReference')
    part=link(z,main,'pivotTable',ref.get('{'+rel+'}id'))
    table=xml.fromstring(z.read(part))
    assert table.get('name')=='PivotAudit' and find(table,'s:location').get('ref')=='A1:C3'
    cache_ref=find(root,'s:extLst/s:ext/x15:pivotCaches/s:pivotCache')
    assert cache_ref.get('cacheId')==table.get('cacheId')=='7'
    cache_path=link(z,main,'pivotCacheDefinition',cache_ref.get('{'+rel+'}id'))
    assert cache_path==link(z,part,'pivotCacheDefinition')
    cache=xml.fromstring(z.read(cache_path))
    connection=link(z,main,'connections')
    settings=find(xml.fromstring(z.read(connection)),'s:connection')
    source=find(cache,'s:cacheSource')
    assert source.get('type')=='external' and source.get('connectionId')==settings.get('id')
    assert settings.get('refreshOnLoad')=='0' and cache.get('enableRefresh')=='0'
    assert find(settings,'s:olapPr').get('local')=='1'
    assert find(cache,'s:extLst/s:ext/x15:pivotCacheIdVersion').get('cacheIdCreatedVersion')=='6'
    data=find(table,'s:extLst/s:ext/x15:pivotTableData')
    assert data.get('cacheId')==find(cache,'s:extLst/s:ext/x14:pivotCacheDefinition').get('pivotCacheId')=='21'
    rows=data.findall('x15:pivotRow',ns)
    assert len(rows)==int(data.get('rowCount'))==int(find(table,'s:rowItems').get('count'))==2
    assert len(find(table,'s:colItems'))==int(data.get('columnCount'))==2
    matrix=[[int(n) for n in values(row,'x15:c/x15:v/text()')] for row in rows]
    assert matrix==[[9,15],[12,16]]
    parts=[main,part,cache_path,connection,*worksheets]
    for path in parts:
        workbook_schema.assertValid(xml.fromstring(z.read(path)))
    return {'parts':parts,'matrix':matrix,'status':'local OLAP cache, refresh disabled'}

def check_file(path,expected,absent):
    raw=(output/path).read_bytes()
    assert digest(raw)==expected
    deck=ZipFile(BytesIO(raw))
    root=xml.fromstring(deck.read(records['part']))
    for schema in chart_schemas.values():
        schema.assertValid(root)
    data=deck.read(records['workbook'])
    assert digest(data)==records['bookHash']
    nested=validate_workbook(data)
    assert find(root,'c:pivotSource/c:name').text=='Sheet1!PivotAudit'
    assert find(root,'.//c:valAx/c:numFmt').get('formatCode')=='General'
    assert find(root,'.//c:valAx/c:axId').get('val')=='100002'
    for name,pathspec in {
        'pivotSource':'c:extLst/c:ext/c15:pivotSource',
        'pivotOptions':'c:extLst/c:ext/c14:pivotOptions',
        'pivotOptions16':'c:extLst/c:ext/c16:pivotOptions16',
        'numFmt':'.//c:valAx/c:extLst/c:ext/c15:numFmt',
    }.items():
        assert len(root.findall(pathspec,ns))==int(name not in absent)
    series=root.findall('.//c:barChart/c:ser',ns)
    assert [find(member,'c:idx').get('val') for member in series]==['0','1']
    for i,member in enumerate(series):
        points=member.findall('c:val/c:numRef/c:numCache/c:pt',ns)
        assert [int(p.get('idx')) for p in points]==[0,1]
        assert [int(find(p,'c:v').text) for p in points]==[row[i] for row in nested['matrix']]
    return {'file':path,'sha256':expected,'removed':list(absent),'workbook':nested}

result={'chartProfiles':['ET','IT'],'embeddedProfile':'ET','samples':[check_file('pivot-source.pptx',records['input'],[])]}
removed=[]
for step in records['steps']:
    removed.append(step['name'])
    for item in step['writes']:
        result['samples'].append(check_file(item['file'],item['sha256'],removed))
assert len(result['samples'])==9
(output/'standard-chart-pivot-owner.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n')
print('Verified 18 independent chart schema checks, 45 nested spreadsheet parts and 9 cache bindings.')
