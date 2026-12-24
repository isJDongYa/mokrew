# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check actual OPC relationships and slide targets without calling the editor."""
from collections import Counter
from pathlib import Path,PurePosixPath
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import hashlib,json,posixpath,sys

root,fixtures,rebound,media=map(Path,sys.argv[1:])
directories={'output':root,'source':fixtures,'rebound':rebound,'media':media}
digest=lambda raw:hashlib.sha256(raw).hexdigest()
def graph(entry):
    file=directories[entry['origin']]/entry['name']
    assert digest(file.read_bytes())==entry['hash']
    with ZipFile(file) as package:
        names=set(package.namelist())
        assert len(names)==len(package.namelist())
        edges={}
        for path in sorted(n for n in names if n.endswith('.rels')):
            part=PurePosixPath(path)
            owner=str(part.parent.parent/part.name[:-5]) if path!='_rels/.rels' else ''
            assert not owner or owner in names
            local=edges.setdefault(owner,{})
            for relation in ET.fromstring(package.read(path)):
                key=relation.attrib['Id']
                assert key not in local
                target=relation.attrib['Target']
                assert relation.get('TargetMode')!='External'
                dest=posixpath.normpath(posixpath.join(posixpath.dirname(owner),target)).lstrip('/')
                assert dest in names,(path,key,dest)
                local[key]=[relation.attrib['Type'].split('/')[-1],dest]
        links=[]
        for part in sorted(n for n in names if n.endswith('.xml')):
            for element in ET.fromstring(package.read(part)).iter():
                for k,v in element.attrib.items():
                    if not k.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'):continue
                    if not v:continue
                    assert v in edges[part],(part,k,v)
                    links.append([part,element.tag.split('}')[-1],k.split('}')[-1],*edges[part][v]])
        def kind(part,role):
            return sorted(path for r,path in edges.get(part,{}).values() if r==role)
        pages=entry['pages']
        targets=[]
        for page in pages:
            part=page['partPath']
            assert edges['ppt/presentation.xml'][page['relationshipId']]==['slide',part]
            assert kind(part,'slideLayout')==[page['layout']]
            assert kind(part,'notesSlide')==([page['notes']] if page['notes'] else [])
            if page['notes']:
                assert kind(page['notes'],'slide')==[part]
                assert len(kind(page['notes'],'notesMaster'))==1
            doc=ET.fromstring(package.read(part))
            ids={v.get('id')for v in doc.iterfind('.//{*}cNvPr')}
            timed=[element.get('spid')for element in doc.iterfind('.//{*}timing//{*}spTgt')]
            assert all(t in ids for t in timed)
            targets.append(timed)
        media={path:digest(package.read(path))for path in names if path.startswith('ppt/media/')}
        return dict(hash=entry['hash'],edges=edges,links=sorted(links),targets=targets,media=media)

def normalized(g):
    return Counter((owner,role,path)for owner,refs in g['edges'].items()for role,path in refs.values())

result={}
for tag in ['media','rebound']:
    current=json.loads((root/(tag+'.json')).read_text())
    phases=list(map(graph,current['progress']))
    first,alt,edited,cold=phases
    for snapshot in [edited,cold]:
        for field in ['edges','links','targets','media']:
            assert snapshot[field]==alt[field],(tag,field)
    a,b=map(normalized,[first,alt])
    lost=list((a-b).elements())
    extra=list((b-a).elements())
    if tag=='media':
        assert not lost and not extra
        assert len(first['media'])==1 and first['targets'][0]
        assert sum(a.values())==33
        assert all(not set(ids).intersection(alt['edges'][owner])for owner,ids in first['edges'].items())
        assert all(first[k]==alt[k] for k in ['media','links','targets'])
    else:
        assert [key[1] for key in lost]==['printerSettings']
        assert [key[1] for key in extra]==['custom-properties']
    result[tag]=dict(build=current['build'],lost=lost,extra=extra,phases=phases)
    print(tag,'relations',sum(a.values()),'timing targets',len(first['targets'][0]),'changed',lost,extra)
(root/'graphs.json').write_text(json.dumps(result,indent=2)+'\n')
