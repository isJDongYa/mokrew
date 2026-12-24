# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check active effects against the static table and fallback XML against both editions."""
from collections import Counter
from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
TYPES = {'p14':'http://schemas.microsoft.com/office/powerpoint/2010/main',
         'p15':'http://schemas.microsoft.com/office/powerpoint/2012/main',
         'p159':'http://schemas.microsoft.com/office/powerpoint/2015/09/main'}
DURATION = '{'+TYPES['p14']+'}dur'


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def branches(path, part):
    with ZipFile(path) as package:
        root=xml.fromstring(package.read(part),xml.XMLParser(no_network=True,resolve_entities=False))
    assert len(root.findall(MC+'AlternateContent'))==1
    group = root.find(MC+'AlternateContent')
    assert [item.tag for item in group]==[MC+'Choice',MC+'Fallback']
    choice,fallback=group
    assert len(choice)==len(fallback)==1
    active,basic=choice[0],fallback[0]
    assert active.tag==basic.tag==P+'transition' and len(active)==len(basic)==1
    required = choice.nsmap[choice.get('Requires')]
    return root,group,active,basic,required


def effect(node,uri,name,fields):
    assert node.tag=='{'+uri+'}'+name
    assert len(node)==0
    assert dict(node.attrib)==fields,(name,dict(node.attrib),fields)


def validate(root,group,fallback,validators,counts):
    root.replace(group,fallback)
    assert len(root.findall(P+'transition'))==1
    for validator in validators:
        validator.assertValid(root)
        counts['independentFallbackSchema']+=1


def main(fixtures, controls, out, installed, alternate):
    profiles=Schemas(installed,alternate,'T')
    validators=[profiles.compile(profile,'pml.xsd')[1] for profile in ('E','I')]
    counts=Counter()
    results={}
    for file in sorted(out.glob('MX-???.json')):
        row=json.loads(file.read_text())
        source=fixtures/row['name']
        assert digest(source)==row['sha256']
        assert row['invalid'] and len(row['outputs'])>=4
        _,_,_,baseline,_=branches(source,row['part'])
        results[row['key']]=row
        counts['invalidCommands']+=len(row['invalid'])
        counts['edits']+=len(row['outputs'])//2
        for item in row['outputs']:
            path=out/item['file']
            assert digest(path)==item['sha256']
            root,group,active,legacy,required=branches(path,row['part'])
            transition=item['transition']
            duration=transition['durationMs']
            assert active.attrib=={'spd':'slow','advClick':'1',DURATION:str(duration)}
            assert dict(legacy.attrib)==dict(baseline.attrib)
            assert DURATION not in legacy.attrib
            if item['label']=='replaced':
                assert transition['type']=='wipe'
                for mark in (active,legacy):
                    effect(mark[0],P[1:-1],'wipe',{'dir':'u'})
            else:
                name=row['type']
                profile={'morph':'p159','prstTrans':'p15'}.get(name,'p14')
                assert required==TYPES[profile]
                assert transition['type']==name
                fields={}
                for k,v in transition.items():
                    if k in ['type','advanceOnClick','durationMs','speed']:
                        continue
                    fields[{'morphOption':'option','direction':'dir','preset':'prst','throughBlack':'thruBlk'}.get(k,k)]=str(int(v) if isinstance(v,bool) else v)
                effect(active[0],required,name,fields)
                assert legacy[0].tag==baseline[0].tag and legacy[0].attrib==baseline[0].attrib
            validate(root,group,legacy,validators,counts)
            counts['writes']+=1

    matrix=json.loads((out/'entry-effects.json').read_text())
    source=controls/matrix['name']
    oracle=source.with_suffix('.oracle.json')
    assert digest(oracle)==matrix['oracle'] and digest(source)==matrix['sha256']
    table={item['entryEffect']:item for item in json.loads(oracle.read_text())['entryEffectTable'] if item['modernOnly']}
    assert len(table)==len(matrix['rows'])==95
    assert {r['entryEffect'] for r in matrix['rows']}==table.keys()
    assert {r['key'] for r in matrix['rows']}==results.keys()
    for row in matrix['rows']:
        expected=table[row['entryEffect']]
        assert results[row['key']]['type']==row['element']==expected['element']
        assert len(row['writes'])==2
        counts['staticRows']+=1
        for output in row['writes']:
            path=out/output['file']
            assert digest(path)==output['sha256']
            root,group,active,legacy,required=branches(path,'ppt/slides/slide1.xml')
            assert required==TYPES[expected['ns']]
            ignorable=active.get(MC+'Ignorable')
            assert ignorable and active.nsmap[ignorable]==TYPES['p14']
            assert active.attrib=={DURATION:'1250',MC+'Ignorable':ignorable}
            effect(active[0],required,expected['element'],expected['variant'])
            assert not legacy.attrib
            effect(legacy[0],P[1:-1],'fade',{})
            validate(root,group,legacy,validators,counts)
            counts['staticWrites']+=1
    assert len(results)==21
    assert counts['invalidCommands']==50 and counts['edits']==85 and counts['writes']==170
    assert counts['staticRows']==95 and counts['staticWrites']==190
    assert counts['independentFallbackSchema']==2*(counts['staticWrites']+counts['writes'])
    print('accepted',len(results),counts)
    evidence=dict(counts=counts,accepted=sorted(results),results=results,staticReference=matrix,schemas=profiles.archives)
    (out/'transition-variants.json').write_text(json.dumps(evidence,ensure_ascii=False,separators=(',',':'))+'\n')


if __name__=='__main__':
    main(*map(Path,sys.argv[1:]))
