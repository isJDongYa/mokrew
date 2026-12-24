#!/usr/bin/env python3
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently follow OOXML part relationships and revision references in
the actual output files. Restrict the checks to the exercised owner types."""
from collections import Counter
from hashlib import sha256
import json
from pathlib import Path
from posixpath import dirname, basename, normpath, join
import sys
from zipfile import ZipFile

from lxml import etree as X

P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
P14='{http://schemas.microsoft.com/office/powerpoint/2010/main}'
P15='{http://schemas.microsoft.com/office/powerpoint/2012/main}'
THREAD='{http://schemas.microsoft.com/office/powerpoint/2018/8/main}'
PC='{http://schemas.microsoft.com/office/powerpoint/2013/main/command}'
AC='{http://schemas.microsoft.com/office/drawing/2013/main/command}'
A16='{http://schemas.microsoft.com/office/drawing/2014/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
MAIN='ppt/presentation.xml'
TYPES={'connector':'cxnSp','graphicFrame':'graphicFrame','group':'grpSp','ink':'contentPart','picture':'pic','shape':'sp'}
LISTS={'connector':'cxnSp','graphicFrame':'graphicFrame','group':'grpSp','ink':'ink','picture':'pic','shape':'sp'}
KEYS={'owners':['MX-052','MX-053','MX-054','MX-055','MX-057','MX-058','MX-059','MX-068','MX-069'],
      'legacy':['MX-042','MX-045'],'anchors':['OX-080','OX-086'],
      'object-connector':['OX-079'],'object-graphicFrame':['OX-081'],'object-group':['OX-082'],
      'object-ink':['OX-083'],'object-picture':['OX-084'],'object-shape':['HX-15','OX-085']}


def digest(payload):
    return sha256(payload).hexdigest()


def tree(pkg,path):
    return X.fromstring(pkg.read(path),X.XMLParser(no_network=True,resolve_entities=False))


def relationships(pkg,part):
    path=join(dirname(part),'_rels',basename(part)+'.rels')
    for edge in tree(pkg,path):
        if edge.get('TargetMode')=='External':
            continue
        target=normpath(join(dirname(part),edge.get('Target'))).lstrip('/')
        yield edge.get('Id'),edge.get('Type'),target


def resolve(pkg,part,name):
    mapping={i:t for i,_,t in relationships(pkg,part)}
    return {x.get('id'):mapping[x.get(R)] for x in tree(pkg,part).findall('./'+P+name+'IdLst/'+P+name+'Id')}


def comments(pkg,part,modern=False):
    roots=[]
    for _,role,target in relationships(pkg,part):
        if role.endswith('/comments') and ('microsoft.com' in role)==modern:
            roots.append(tree(pkg,target))
    return roots


def p14_id(pkg,part):
    path='./'+P+'cSld/'+P+'extLst/'+P+'ext/'+P14+'creationId'
    node=tree(pkg,part).find(path)
    return int(node.get('val')) if node is not None else None


def object_path(node):
    groups=[]
    shape=node.getparent().getparent()
    for ancestor in shape.iterancestors(P+'grpSp'):
        groups.append(ancestor.find(P+'nvGrpSpPr/'+P+'cNvPr').get('id'))
    return '/'.join(groups[::-1]+[node.get('id')])


def history(pkg,row,items):
    assert digest(pkg.read(row['part']))==row['history']
    assert any(t==row['part'] and role.endswith('/changesInfo') for _,role,t in relationships(pkg,MAIN))
    change=tree(pkg,row['part'])
    assert change.tag==PC+'chgInfo'
    slides=resolve(pkg,MAIN,'sld')
    masters=resolve(pkg,MAIN,'sldMaster')
    # The original verifier predated the slide-base branch. Resolve each
    # direct extension independently, ignoring the nested opaque vendor case.
    bases = change.findall('./'+PC+'docChgLst/'+PC+'docChg/'+PC+'extLst/'+P+'ext/'+PC+'sldBaseMkLst')
    projected = [item for item in items if item['kind']=='slideBase']
    assert len(bases)==len(projected)==(15 if row['id']=='slide-base' else 0)
    for ref, item in zip(bases, projected):
        seq = [node.tag[len(PC):] if node.tag.startswith(PC) else 'foreign' for node in ref]
        assert seq == item['sequence']
        kind = {('docMk','sldMk'):'slide', ('docMk','sldMasterMk'):'master',
                ('docMk','sldMasterMk','sldLayoutMk'):'layout'}.get(tuple(seq),'invalid')
        if kind!='invalid':
            low, high = (256,2**31) if kind=='slide' else (2**31,2**32)
            if any(len(node) or not low<=int(node.get('sldId'))<high or not 0<=int(node.get('cId'))<2**32
                   for node in ref[1:]):
                kind='invalid'
        assert item['ownerKind']==kind
        expected='invalid'
        if kind!='invalid':
            owners = slides if kind=='slide' else masters
            for node in ref[1:]:
                part=owners.get(node.get('sldId'))
                expected='missing' if not part else 'matched' if p14_id(pkg,part)==int(node.get('cId')) else 'stale'
                if expected!='matched':
                    break
                if node.tag==PC+'sldMasterMk' and kind=='layout':
                    owners=resolve(pkg,part,'sldLayout')
            if expected=='matched':
                assert item['part']==part
                if kind=='slide':
                    assert item['page']==list(slides).index(ref[1].get('sldId'))+1
        assert item['status']==expected
        if expected!='matched':
            assert 'part' not in item and 'page' not in item
    for item in items:
        kind=item['kind']
        if kind=='slideBase':
            continue
        expected='matched'
        if kind=='author':
            if not any(x.get('id')==str(item['authorId']) for x in tree(pkg,'ppt/review-roster.xml')):
                expected='missing'
        elif kind in ('master','layout'):
            master=masters[item['masterId']]
            if kind=='master':
                if p14_id(pkg,master)!=item['creationId']:
                    expected='stale'
            else:
                layout=resolve(pkg,master,'sldLayout')[item['slideLayoutId']]
                if p14_id(pkg,master)!=item['masterCreationId'] or p14_id(pkg,layout)!=item['creationId']:
                    expected='stale'
        elif 'slideId' in item:
            part=slides.get(item['slideId'])
            if part:
                assert item['page']==list(slides).index(item['slideId'])+1
            creation=item.get('creationId' if kind=='slide' else 'slideCreationId')
            if not part:
                expected='missing'
            elif creation is not None and p14_id(pkg,part)!=creation:
                expected='stale'
            elif kind=='comment':
                found=[x for root in comments(pkg,part) for x in root if x.get('idx')==str(item['index']) and x.get('authorId')==str(item['authorId'])]
                if not found:
                    expected='missing'
            elif kind in ('modernComment','reply'):
                found=[x for root in comments(pkg,part,True) for x in root if x.get('id')==item['commentId']]
                if not found or kind=='reply' and not any(x.get('id')==item['replyId'] for x in found[0].iter(THREAD+'reply')):
                    expected='missing'
            elif kind in TYPES:
                tag=LISTS[kind]
                path='.//'+PC+('grp' if kind=='group' else 'cxn' if kind=='connector' else tag)+'Chg/'+AC+tag+'MkLst'
                monikers=change.find(path)
                assert [m.tag for m in monikers]==[PC+'docMk',PC+'sldMk',AC+tag+'Mk']
                assert monikers[1].get('sldId')==item['slideId'] and monikers[-1].get('id')==item['objectId']
                assert monikers[-1].get('creationId')==item.get('creationId')
                assert item['hasExtensions'] and change.find('.//{urn:test1:unknown}future').text=='Tagged witness'
                nodes=tree(pkg,part).xpath('//*[local-name()="cNvPr" and @id=$id]',id=item['objectId'])
                found=[node for node in nodes if node.getparent().getparent().tag==P+TYPES[kind]]
                if not found:
                    expected='missing'
                else:
                    assert len(found)==1 and object_path(found[0])==item['objectPath']
                    if 'creationId' in item:
                        assert found[0].find('.//'+A16+'creationId').get('id')==item['creationId']
        assert item['status']==expected,(row['id'],kind,expected,item['status'])


def legacy(pkg,item):
    part=resolve(pkg,MAIN,'sld')['256']
    reply=[x for root in comments(pkg,part) for x in root if x.get('authorId')=='1'][0]
    thread=reply.find('.//'+P15+'threadingInfo')
    assert thread.get('timeZoneBias')=='0' and thread[0].attrib=={'authorId':'0','idx':'1'}
    parents=[x for root in comments(pkg,part) for x in root if x.get('authorId')=='0' and x.get('idx')=='1']
    assert len(parents)==int(item['label']!='orphan')
    author=tree(pkg,'ppt/review-roster.xml').find(P+'cmAuthor[@id="0"]')
    assert author.get('name')=='Updated narrator'
    presence=author.find('.//'+P15+'presenceInfo')
    pair=(presence.get('userId'),presence.get('providerId'))
    assert pair==(('mira-quay','fictional-local') if item['label']=='preserved' else ('synthetic-local-id','test-fixture'))


def anchors(pkg,item):
    slides=resolve(pkg,MAIN,'sld')
    assert list(slides)[0]==item['duplicate']
    for name in ('slideId','duplicate'):
        identifier=item[name]
        root=comments(pkg,slides[identifier],True)[0]
        targets=[node for node in root.iter() if node.tag in (AC+'deMkLst',AC+'txMkLst')]
        assert [t.tag for t in targets]==[AC+'deMkLst']*2+[AC+'txMkLst']*3
        assert [t[-1].tag for t in targets]==[AC+x for x in ['spMk','picMk','txMk','spMk','txMk']]
        assert [t[-1].get('id') for t in targets]==['2','5',None,'3',None]
        assert targets[2][-1][0].get('hash')=='838292189'
        for group in targets:
            assert group[0].tag==PC+'docMk' and group[1].tag==PC+'sldMk'
            assert group[1].get('sldId')==identifier


def main(fixtures,out):
    counts=Counter()
    results={}
    for record in sorted(out.glob('*.json')):
        if record.name in ('invalid.json','standard-change-targets.json','input-hashes.json'):
            continue
        data=json.loads(record.read_text())
        key=record.stem
        assert digest((fixtures/data['name']).read_bytes())==data.get('parent',data.get('sha256'))
        if key not in ('legacy','anchors'):
            path=out/(key+'-source.pptx')
            assert digest(path.read_bytes())==data['source']
            with ZipFile(path) as pkg:
                history(pkg,data,data['initial'])
                counts['sourceOwners']+=len(data['initial'])
        for item in data['writes']:
            path=out/item['file']
            assert digest(path.read_bytes())==item['sha256']
            with ZipFile(path) as pkg:
                if key in ('legacy','anchors'):
                    (legacy if key=='legacy' else anchors)(pkg,item)
                else:
                    history(pkg,data,item['items'])
                    counts['reopenedOwners']+=len(item['items'])
            counts['outputs']+=1
        results[key]=data
    expected=set(KEYS) | {'slide-base'} | {'absent-'+kind for kind in TYPES}
    expected.update('bad-'+kind for kind in ('author','comment','layout','reply','master','slide','modernComment'))
    assert set(results)==expected
    invalid=json.loads((out/'invalid.json').read_text())
    assert len(invalid)==8
    accepted=sorted({item for group in KEYS.values() for item in group})
    print('accepted',len(accepted),counts)
    summary=dict(counts=counts,accepted=accepted,witnesses=KEYS,results=results,invalid=invalid)
    (out/'standard-change-targets.json').write_text(json.dumps(summary,ensure_ascii=False,separators=(',',':'))+'\n')


if __name__=='__main__':
    main(*map(Path,sys.argv[1:]))
