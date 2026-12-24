# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Trace shared types through a Transitional VML text box, including its local image relationships."""
from copy import deepcopy
from pathlib import Path
from zipfile import ZIP_DEFLATED,ZipFile
import posixpath
import sys
from collections import Counter
from lxml import etree as xml

sys.path.insert(0,str(Path(__file__).resolve().parent))
import catalog_parts
import vml_hosts as vml
from typed_hosts import read, write, digest

V,R,A=['{'+ns+'}' for ns in (vml.V,vml.R,vml.O)]
W='{'+vml.W+'}'
M='{'+vml.M+'}'
source='regressions/xsd-vml-office-math/pptx-v004-transitional-vml-equation-array-and-matrix.pptx'
part='ppt/drawings/legacyIndicator1.vml'
ns=xml.SubElement

def domain(annexes,name,model='shared-commonSimpleTypes'):
    values=[]
    for edition in ['ET','IT']:
        file=next(p for p in annexes.schema_files[edition].values() if p.stem==model)
        tree=xml.parse(str(file))
        item=tree.find('.//{*}simpleType[@name="'+name+'"]')
        values.append([v.get('value') for v in item.iter('{*}enumeration')])
    assert values[0]==values[1] and values[0]
    return values[0]

def fields(root):
    def find(tag):
        return root.find('.//'+tag)
    return {
        'RR-010':(find(V+'imagedata'),R+'pict'),
        'RR-011':(find(V+'imagedata'),R+'href'),
        'RR-012':(find(W+'top'),R+'topLeft'),
        'RR-013':(find(W+'top'),R+'topRight'),
        'RR-014':(find(W+'bottom'),R+'bottomLeft'),
        'RR-015':(find(W+'bottom'),R+'bottomRight'),
        'SV-004':(find(W+'calendar'),W+'val'),
        'SV-008':(find(W+'customXml'),W+'element'),
        'SV-011':(find(W+'vertAlign'),W+'val'),
        'SV-013':(find(M+'mcJc'),M+'val'),
        'SV-025':(find(V+'fill'), 'color'),
        'SV-027':(find(V+'fill'), 'on'),
        'SV-028':(find(V+'h'), 'switch'),
        'VO-112':(find(A+'callout'),'drop'),
    }

def domains(annexes):
    return {
        'SV-004':domain(annexes,'ST_CalendarType'),
        'SV-008':['A','零','a_1','X'*255],
        'SV-011':domain(annexes,'ST_VerticalAlignRun'),
        'SV-013':domain(annexes,'ST_XAlign'),
        'SV-025':['','red','#FFCC99','  样式 & <x>  '],
        'SV-027':domain(annexes,'ST_TrueFalse'),
        'SV-028':domain(annexes,'ST_TrueFalseBlank'),
        'VO-112':domain(annexes,'ST_CalloutPlacement','vml-officeDrawing'),
    }

def augment(tree,values):
    box=tree.find('.//'+W+'txbxContent')
    p=ns(box,W+'p')
    borders=ns(ns(ns(p,W+'pPr'),W+'sectPr'),W+'pgBorders')
    for name in ['top','bottom']: ns(borders,W+name,{W+'val':'custom'})
    ns(ns(ns(ns(p,W+'sdt'),W+'sdtPr'),W+'date'),W+'calendar')
    ns(p,W+'customXml',{W+'element':'alpha'})
    ns(ns(ns(p,W+'r'),W+'rPr'),W+'vertAlign',{W+'val':'baseline'})
    shape=ns(tree,V+'shape',{'id':'shared-colors','style':'width:45pt;height:12pt'})
    ns(shape,V+'fill',{'color':'#257780','on':'t'})
    ns(ns(shape,V+'handles'),V+'h',{'switch':'t'})
    ns(shape,A+'callout',{'drop':'center'})
    for key,(target,field) in fields(tree).items():
        assert target is not None,key
        target.set(field,'rIdRaster' if key.startswith('RR-') else values[key][0])
    return tree

def valid(tree,annexes):
    for edition in ['ET','IT']:
        for child in tree:
            validator=annexes.validator(edition,xml.QName(child).namespace)
            assert validator.validate(child), (edition,validator.error_log)

def plan(assets,annexes,F,output):
    vml.plan(assets,annexes,F,output)
    O=output/'shared'
    O.mkdir()
    values=domains(annexes)
    with ZipFile(F/source) as archive:
        raw=archive.read(part)
        root=augment(xml.fromstring(raw),values)
        valid(root,annexes)
        anchor=dict(id='P255',source=source,part=part,sha256=digest((F/source).read_bytes()),drawing=digest(raw))
        previous=read(output/'P255.json')['anchor']
        assert all(previous[key]==value for key,value in anchor.items())
        cases=[]
        def probe(code,action,value,accepted=True):
            tree=deepcopy(root)
            target,field=fields(tree)[code]
            if action=='misplaced':
                target.attrib.pop(field)
                ns(tree,V+'shape').set(field,'bad')
            elif value is None: target.attrib.pop(field)
            else: target.set(field,value)
            raw=vml.payload(tree)
            structural=vml.valid_root(tree,annexes)
            assert structural==(accepted or code.startswith('RR-') and action!='misplaced'),(code,action,structural)
            cases.append(dict(id=code,action=action,valid=accepted,schema=structural,value=value,
                              sha256=digest(raw),xml=raw.decode()))
        for key in fields(root):
            required=key in ['SV-008','SV-011','SV-013']
            probe(key,'missing',None,not required)
            probe(key,'misplaced','',False)
            if key.startswith('RR-'):
                probe(key,'absent relationship','rIdMissing',False)
                probe(key,'empty relationship','',False)
                probe(key,'wrong relationship','rWrongKind',False)
            elif key=='SV-008':
                for value in ['',':invalid','2noName','with space','x'*256]:
                    probe(key,'invalid',value,False)
            elif key not in ['SV-025','VO-112']:
                probe(key,'unknown','never',False)
            elif key=='VO-112':
                # drop actually binds to ST_CalloutDrop, an unrestricted string.
                probe(key,'other drop string','24pt',True)
        files=[]
        for i in range(max(map(len,values.values()))):
            donor=deepcopy(root)
            for key,(target,field) in fields(donor).items():
                if key in values:
                    sequence=values[key]
                    target.set(field,sequence[i%len(sequence)])
                elif i%2:target.attrib.pop(field)
            valid(donor,annexes)
            raw=vml.payload(donor)
            path=O/('P255-shared-%02d.pptx'%i)
            with ZipFile(path,'w',compression=ZIP_DEFLATED) as out:
                for name in archive.namelist():out.writestr(name,raw if name==part else archive.read(name))
            files.append(dict(file=path.name,digest=digest(path.read_bytes()),drawing=digest(raw)))
        write(O/'P255.json',dict(anchor=anchor,files=files,probes=cases))
        print(len(files),len(cases))

def verify(assets,annexes,fixtures,output):
    vml.verify(assets,annexes,fixtures,output)
    O=output/'shared'
    values=domains(annexes)
    sourceInfo=read(O/'P255.json')
    evidence=read(O/'P255-probes.json')
    assert len(evidence)==len(sourceInfo['probes'])
    for observed,expected in zip(evidence,sourceInfo['probes']):
        assert observed['sha256']==expected['sha256']
        assert len(observed['reports'])==2
        for report in observed['reports']:
            assert report['valid']==expected['valid']
            if not expected['valid']:
                assert report['xpath'].startswith('/xml/')
                if expected['schema']:
                    assert report['code']=='vml-reference'
                    assert report['xpath'].endswith('/@r:'+['pict','href','topLeft','topRight','bottomLeft','bottomRight'][int(expected['id'][-3:])-10])
    seen={key:set() for key in values}
    counts=Counter()
    records=[]
    for donor in sourceInfo['files']:
        label=donor['file'][:-5]
        with ZipFile(O/donor['file']) as archive:
            root=xml.fromstring(archive.read(part))
            for key,(target,attr) in fields(root).items():
                if key in values:seen[key].add(target.get(attr))
        for mode in ['preserve','import']:
            run=read(O/(mode+'-'+label+'-results.json'))
            assert len(run['writes'])==2
            for item in run['writes']:
                path=O/item['filename']
                assert digest(path.read_bytes())==item['sha256']
                owner=item['part']
                _, observed=vml.inspect_archive(path,owner,donor['drawing'],annexes,counts)
                assert len(item['reports'])==2
                for report in item['reports']:
                    assert report['part']==owner
                    assert report['roots']==observed['roots']
                    assert report['references']==observed['references']
                with ZipFile(path) as archive:
                    raw=archive.read(owner)
                    assert digest(raw)==donor['drawing']
                    if mode=='import':
                        assert owner!=part and digest(archive.read(part))==sourceInfo['anchor']['drawing']
                    tree=xml.fromstring(raw)
                    valid(tree,annexes)
                    rel=posixpath.join(posixpath.dirname(owner),'_rels',posixpath.basename(owner)+'.rels')
                    relationships={n.get('Id'):n for n in xml.fromstring(archive.read(rel))}
                    for key,(node,attr) in fields(tree).items():
                        if not key.startswith('RR-') or attr not in node.attrib:continue
                        link=relationships[node.get(attr)]
                        assert link.get('Type')==vml.R+'/image'
                        target=posixpath.normpath(posixpath.join(posixpath.dirname(owner),link.get('Target'))).lstrip('/')
                        assert archive.read(target).startswith(b'\x89PNG')
                        counts['additionalImageLinks']+=1
                counts[mode]+=1
            records.append(run)
    assert all(set(values[key])==found for key,found in seen.items())
    counts['probes']=len(evidence)
    assert counts['additionalImageLinks']==7*4*6
    write(O/'standard-vml-shared.json',dict(counts=counts,fields=values,source=sourceInfo['anchor'],
        inputs=sourceInfo['files'],probes=evidence,roundTrips=records))
    print(counts)

catalog_parts.run(plan, verify)
