# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent checks over emitted package parts. Uses no Mokrew parser or compiler."""
import json, re, posixpath, hashlib, sys
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZipFile
from xml.etree import ElementTree as ET

def require(test,why):
    if not test: raise ValueError(why)

def read(file):
    with ZipFile(file) as z:
        require(len(z.namelist())==len(set(z.namelist())), 'duplicate package part')
        require(z.testzip() is None,'invalid package checksum')
        return {n:z.read(n) for n in z.namelist() if not n.endswith('/')}

def inspect(parts):
    require('[Content_Types].xml' in parts,'content types missing')
    xml={k:ET.fromstring(data) for k,data in parts.items() if k.endswith(('.xml','.rels'))}
    rels={}
    for path,r in xml.items():
        if not path.endswith('.rels'): continue
        base=posixpath.dirname(posixpath.dirname(path))
        seen=set()
        for c in r:
            if not c.tag.endswith('}Relationship'):continue
            ident=c.get('Id')
            require(ident and ident not in seen,'duplicate relationship')
            seen.add(ident)
            if c.get('TargetMode')=='External':continue
            target=unquote(c.get('Target').split('#')[0])
            dest=posixpath.normpath(posixpath.join(base,target)).lstrip('/')
            require(dest in parts,'dangling relationship '+dest)
            rels[path+'#'+ident]=dest
    styles=xml['xl/styles.xml']
    xfs=list(styles.find('{*}cellXfs'))
    sheet=xml['xl/worksheets/sheet1.xml']
    cells={}
    for c in sheet.findall('.//{*}c'):
        ref=c.get('r')
        require(ref not in cells, 'duplicate cell')
        style=int(c.get('s','0'))
        require(0<=style<len(xfs), 'invalid style')
        cells[ref]=[c.get('t','n'),c.findtext('{*}f'),c.findtext('{*}v'),style,c.findtext('{*}is/{*}t')]
    drawings={}
    charts={}
    for path,r in xml.items():
        if re.fullmatch(r'xl/drawings/drawing\d+\.xml',path):
            drawings[path]=[{'kind':a.tag.split('}')[-1],
                'from':[x.text for x in a.findall('{*}from/*')],
                'to':[x.text for x in a.findall('{*}to/*')],
                'extent':[x.attrib for x in a.findall('{*}ext')],
                'crop':[x.attrib for x in a.findall('.//{*}srcRect')]} for a in r]
        if re.fullmatch(r'xl/charts/chart\d+\.xml',path):
            charts[path]=[{'formulas':[x.text for x in series.iterfind('.//{*}f')],
                'order':series.find('{*}order').get('val') if series.find('{*}order') is not None else None,
                'points':[[p.get('idx'),p.findtext('{*}v')] for p in series.iterfind('.//{*}pt')]}
                for series in r.iterfind('.//{*}ser')]
    return {'cells':cells,'relations':rels,'drawings':drawings,'charts':charts,
        'themeBytes':{p:hashlib.sha256(v).hexdigest() for p,v in parts.items() if p.startswith('xl/theme/')},
        'themes':{p:hashlib.sha256(ET.canonicalize(v,strip_text=True).encode()).hexdigest() for p,v in parts.items() if p.startswith('xl/theme/')},
        'styles':[x.attrib for x in xfs]}

def verify(parts,expected=None):
    row=inspect(parts)
    if expected is None:
        require(row['cells']['A1']==['n',None,'7',1,None],'style or scalar')
        require(row['cells']['B1']==['n','A1*3','21',0,None],'formula or cache')
        require(row['cells']['A2'][4]=='拼音🦋','Unicode')
        styles=ET.fromstring(parts['xl/styles.xml'])
        font=int(row['styles'][1]['fontId'])
        require(list(styles.find('{*}fonts'))[font].find('{*}b') is not None,'font')
    else:
        require(row['cells']['M1'][2]=='17','M1')
        for k in ['drawings','charts','themes','relations']:
            require(expected[k]==row[k],k)
    return row

def audit(V,P):
    stages={}
    for stem in ('Mokrew-对象输入','External-对象往返'):
        stages[stem]=inspect(read(P/(stem+'.xlsx')))
        for mode in ('incremental','full'):
            file=stem+'-'+mode
            stages[file]=verify(read(V/(file+'.xlsx')),stages[stem])
    require(stages['Mokrew-对象输入']['cells']['M1'][2]=='9','initial M1')
    require(stages['External-对象往返']['cells']['M1'][2]=='17','native M1')
    for mode in ('incremental','full'):
        cells=read(V/('单元格-'+mode+'.xlsx'))
        verify(cells)
        obj=read(V/('Mokrew-对象输入-'+mode+'.xlsx'))
        for key,parts,path,before,after in [
            ('style',cells,'xl/worksheets/sheet1.xml',b's="1"',b's="0"'),
            ('cache',cells,'xl/worksheets/sheet1.xml',b'<v>21</v>',b'<v>23</v>'),
            ('formula',cells,'xl/worksheets/sheet1.xml',b'A1*3',b'A1*2'),
            ('relationship',cells,'xl/_rels/workbook.xml.rels',b'worksheets/sheet1.xml',b'worksheets/missing.xml'),
            ('anchor',obj,'xl/drawings/drawing1.xml',None,None),
        ]:
            bad=parts.copy()
            if key=='anchor':
                root=ET.fromstring(bad[path])
                target=root.find('.//{*}from/{*}col')
                target.text=str(int(target.text)+1)
                bad[path]=ET.tostring(root)
            else:
                require(before in bad[path],'fixture setup '+key)
                bad[path]=bad[path].replace(before,after,1)
            try:verify(bad,stages['Mokrew-对象输入'] if key=='anchor' else None)
            except ValueError as e: print(mode,key,'rejected',str(e))
            else: raise AssertionError('Missed fault '+key)
    (V/'图表与锚点.json').write_text(json.dumps(stages,ensure_ascii=False,indent=2))
    print('External changes',[k for k in stages['External-对象往返'] if stages['Mokrew-对象输入'][k]!=stages['External-对象往返'][k]])
if __name__=='__main__':audit(*map(Path,sys.argv[1:]))
