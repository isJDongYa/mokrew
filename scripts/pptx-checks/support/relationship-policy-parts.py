# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""PT-11. Independently inventory all relationship sources and verify actual changed and adverse packages."""
from collections import Counter,defaultdict
from csv import DictReader
from hashlib import sha256
from json import dumps,loads
from pathlib import Path
from posixpath import basename,dirname,join,normpath
from runpy import run_path
from sys import argv
from zipfile import ZipFile
import re

from lxml import etree as xml

fixtures,index,ledger,out,desktop=map(Path,argv[1:])
rules=ledger/'pptx-relationship-rules.py'
assert sha256(rules.read_bytes()).hexdigest()=='1d0675b4d306eb370c9570800494cb6a1220d9b4ae6f8da2593f61026f28df6a'
rule_for=run_path(str(rules))['rule_for']
parser=xml.XMLParser(resolve_entities=False,no_network=True,remove_comments=True,remove_pis=True)
relationship_namespaces={'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
                         'http://purl.oclc.org/ooxml/officeDocument/relationships'}
def load(path):
    return loads(path.read_text())
def digest(data):
    return sha256(data).hexdigest()
def read(path,sha=None):
    if sha:
        assert digest(path.read_bytes())==sha,path
    data={}
    pieces={}
    with ZipFile(path) as package:
        for name in package.namelist():
            if name.endswith('/'):
                continue
            piece=re.fullmatch(r'(.+)/\[(\d+)\](?:\.last)?\.piece',name)
            if piece:
                pieces.setdefault(piece[1],[]).append((int(piece[2]),package.read(name)))
            else:
                data[name]=package.read(name)
        for path,blocks in pieces.items():
            data[path]=b''.join(content for _,content in sorted(blocks))
    return data
def root(data):
    return xml.fromstring(data,parser)
def q(element):
    return xml.QName(element).localname

def source(part):
    if part=='_rels/.rels':
        return '/'
    return join(dirname(dirname(part)),basename(part)[:-5])
def inventory(data):
    types=root(data['[Content_Types].xml'])
    defaults={node.get('Extension').lower():node.get('ContentType') for node in types if node.get('Extension')}
    names={node.get('PartName')[1:].lower():node.get('ContentType') for node in types if node.get('PartName')}
    paths={path.lower():path for path in data}
    def mime(path):
        return names.get(path.lower(),defaults.get(path.rsplit('.',1)[-1].lower(),''))
    actual={}
    custom=set()
    entries=[]
    for path,content in data.items():
        if not path.endswith('.rels'):
            continue
        owner=source(path)
        for link in root(content):
            entry=dict(owner=owner,mode=link.get('TargetMode','Internal'),type=link.get('Type'),target=link.get('Target'))
            if entry['mode']=='Internal':
                path_only=re.split('[?#]',entry['target'],maxsplit=1)[0]
                dest=normpath(join(dirname(owner),path_only)).lstrip('/') if path_only else owner
                dest=paths.get(dest.lower(),dest)
                entry.update(dest=dest,mime=mime(dest))
                if entry['type'].endswith('/customXml'):
                    custom.add(dest)
            key=(path,link.get('Id'))
            assert key not in actual,key
            actual[key]=entry
    docs={}
    def get(path):
        if path not in docs:
            if path=='/':
                docs[path]=('/',{})
            elif mime(path).endswith('digital-signature-origin'):
                docs[path]=('digital-signature-origin',{})
            elif path not in data or not mime(path).endswith(('xml','vmlDrawing')):
                docs[path]=('',{})
            else:
                doc=root(data[path])
                references=defaultdict(list)
                for node in doc.iter():
                    for attr,value in node.attrib.items():
                        prop=xml.QName(attr)
                        name=q(node)+':'+prop.localname
                        if prop.namespace in relationship_namespaces or (prop.namespace=='urn:schemas-microsoft-com:office:office' and prop.localname=='relid') or (not prop.namespace and name in ('dataModelExt:relId','textdata:id')):
                            references[value].append(name)
                docs[path]=(q(doc),references)
        return docs[path]
    for key,item in actual.items():
        path=item['owner']
        kind,refs=get(path)
        item['kind']='customXml' if path in custom else kind
        item['references']=refs.get(key[1],[])
        if 'dest' in item:
            item['root']=get(item['dest'])[0]
    return actual,get

d=load(out/'inventory.json')
baseline=load(index)
policies={item['type']:item for item in d['policies']}
catalog={row['type']:row for row in DictReader(open(ledger/'pptx-relationship-coverage.tsv'),delimiter='\t')}
assert set(policies)==set(catalog)==set(baseline['relations']) and len(policies)==109
stats=Counter()
owners=defaultdict(Counter)
matches=defaultdict(Counter)
targets=defaultdict(Counter)
cardinality=defaultdict(Counter)
fileList=[]
issues=[]
missing=[]
for record in d['records']:
    name=record['name']
    data=read(fixtures/name,record['hash'])
    actual,get=inventory(data)
    grouped=Counter((item['owner'],policies[item['type']]['role']) for item in actual.values())
    assert len(record['rows'])==len(actual)
    for row in record['rows']:
        x=row['detail']
        key=x['part'],row['key']
        entry=actual[key]
        uri=x['type']
        policy=policies[uri]
        assert (entry['type'],entry['mode'],entry['target'])==(uri,x['mode'],x['target'])
        assert (entry['owner'],entry['kind'])==(x['source'],x['sourceKind']),(name,key)
        assert entry['mode'] in catalog[uri]['intendedMode'].split('/')
        assert (entry.get('root'),entry.get('mime'))==(x.get('targetRoot'),x.get('contentType')),(name,key)
        count=grouped[entry['owner'],policy['role']]
        assert x['roleCount']==count
        if x['roleLimit'] in ('1','0..1'):
            assert count==1
        refs=entry['references']
        if x['relationshipUse']=='diagram-data-reference' and not refs:
            for link in actual.values():
                if link['owner']==entry['owner'] and link['type'].endswith('/diagramData'):
                    refs=refs+get(link['dest'])[1].get(row['key'],[])
        identified=[name for name in refs if name in policy['references'].split()]
        assert identified==x['referenceElements'].split(),(record['id'],key)
        assert len(identified)==x['referenceCount']
        if x['relationshipUse']=='explicit' and not identified:
            assert 'reference' in x['roleIssues']
        owners[uri][entry['kind']]+=1
        matches[uri][x['relationshipUse']]+=1
        targets[uri][x['mode']]+=1
        cardinality[uri][entry['kind']]=max(cardinality[uri][entry['kind']],count)
        if x.get('roleIssues'):
            issues.append([record['id'],x['part'],row['key'],x['roleIssues']])
        stats['links']+=1
    for row in record['missing']:
        x=row['detail']
        if x['roleIssues']=='missing-reference':
            assert (x['part'],row['key']) not in actual
            assert get(x['source'])[1][row['key']]==x['referenceElements'].split()
        else:
            assert x['roleIssues']=='missing-required'
            assert grouped[x['source'],row['key']]==0
        missing.append([record['id'],x['source'],row['key'],x['roleIssues']])
    fileList.append(dict(id=record['id'],name=name,sha256=record['hash'],links=len(actual),
                         fingerprint=digest(dumps(record['rows'],sort_keys=True).encode())))
for uri,policy in policies.items():
    independent=rule_for(uri)
    assert independent,uri
    assert policy['mode']==catalog[uri]['intendedMode']
    assert policy['targetRoot']==independent.target_root,uri
    assert sum(owners[uri].values())==baseline['relations'][uri]['count']
    assert targets[uri]['External']==baseline['relations'][uri]['external']
    policy.update(sourceCounts=dict(owners[uri]),maximumObserved=dict(cardinality[uri]),actualModes=dict(targets[uri]),uses=dict(matches[uri]))

saved=load(out/'owners.json')
assert sum(r['references']for r in saved)==124
for record in saved:
    data=read(fixtures/record['name'],record['hash'])
    for row in record['outputs']:
        package=read(out/row['file'],row['sha256'])
        changes=[path for path in set(package)|set(data) if data.get(path)!=package.get(path)]
        if record['signed']:
            assert not changes and record['hash']==row['sha256']
        else:
            assert changes==[record['slide']],changes
            old=root(data[record['slide']]).get('show','1') in ('1','true')
            after=root(package[record['slide']]).get('show','1') in ('1','true')
            assert old!=after
        stats['saved']+=1

adverse=load(out/'adverse.json')
assert {item['type']for item in adverse}==set(catalog)
for row in adverse:
    data=read(out/row['file'],row['sha256'])
    actual,get=inventory(data)
    role=row['kind']
    policy=policies[row['type']]
    if role=='missing-reference':
        assert (row['part'],row['key']) not in actual
        assert get(source(row['part']))[1][row['key']]
    else:
        failure=actual[row['part'],row['key']]
        assert failure['type']==row['type']
        if role=='mode':
            assert failure['mode'] not in policy['mode'].split('/')
        elif role=='owner':
            assert failure['kind'] not in policy['owners'].split()
        elif role=='target-root':
            assert failure['root']!=policy['targetRoot']
        elif role=='cardinality':
            assert sum(item['owner']==failure['owner'] and item['type']==row['type'] for item in actual.values())>1
        elif role=='reference':
            assert not failure['references']
        else:
            raise ValueError(role)
    stats[role]+=1
physical=[]
for file in sorted(desktop.glob('*.pptx')):
    seed=next(row for row in d['records'] if basename(row['name'])==file.name)
    data=read(fixtures/seed['name'],seed['hash'])
    updated=read(file)
    changes=[path for path in set(data)|set(updated) if data.get(path)!=updated.get(path)]
    assert len(changes)==1 and q(root(updated[changes[0]]))=='sld',changes
    physical.append(dict(id=seed['id'],source=seed['hash'],result=digest(file.read_bytes()),changed=changes))
assert len(physical)==6
assert {item['id'] for item in physical} == {'P126','P170','P173','P174','P178','P179'}
assert dict(stats)=={'links':13868, 'saved':54, 'mode':94, 'cardinality':62, 'owner':105,
                     'target-root':74, 'reference':50, 'missing-reference':1}
print(dict(stats),len(issues),len(missing),len(physical))
result=dict(tree=d['digest'],policies=d['policies'],totals=dict(stats),cases=d['checked'],packages=fileList,
            exceptions=issues,missing=missing,owned=saved,adverse=adverse,desktop=physical)
(out/'standard-relationship-policy.json').write_text(dumps(result,ensure_ascii=False)+'\n')

use={
    'explicit':'显式','implicit':'隐式','package':'包级','package-or-part':'包或部件',
    'diagram-data-reference':'图示数据引用','compatibility-only':'兼容分支','example':'示例拼写',
}
limits={'0..1':'0 或 1','0..n':'0 或多','1':'1','1..n':'至少 1','per-object':'按对象'}
descriptions={
    'notesMaster':'主文稿显式 0 或 1，备注页隐式 1，文稿内共用同一目标',
    'slide':'备注页隐式 1，主文稿每页显式 1，其他显式链接可有多条',
    'slideLayout':'母版显式至少 1，幻灯片隐式 1',
    'slideMaster':'主文稿显式至少 1，版式隐式 1',
    'customXml':'默认隐式，内容对象和自定义数据可显式，0 或多',
    'vmlDrawing':'幻灯片隐式，图表显式，每来源 0 或 1',
    'htmlPubSaveAs':'每个发布关联 1 条，仅外部',
    'chart':'每个图表对象 1 个目标',
    'chartEx':'每个扩展图表对象 1 个目标',
    'diagramColors':'每个图示 1 个颜色定义',
    'diagramData':'每个图示 1 个数据模型',
    'diagramLayout':'每个图示 1 个布局定义',
    'diagramQuickStyle':'每个图示 1 个样式定义',
    'legacyDiagramText':'每个旧图示文本片段 1 个目标',
}
lines=['# PT-11　关系来源、目标与数量','',
    '范围为 来源表 收录的 109 种完整 URI。序号沿用逐类登记表。按实际 URI 区分大小写。下方使用根元素的局部名表示角色，根与声明的命名空间由各自的模式检查另验。',
    '',
    '来源中的 / 表示包，* 表示不限于单一宿主。目标列优先列出内部根名及媒体类型，外部链接只查目标模式和词法，无网络访问。来源后括号内为实际件数。标准示例拼写与兼容分支分别记录，不推断为严格原生支持。',
    '',
    '数量列按同一来源统计，必要时另列对象、文稿或页面的范围。规则检查核对适用的来源、模式、绑定、内部目标和数量。按对象的计数要结合具体宿主是否存在，不因页面中有多个对象就拒绝。详见[逐件结果](standard-relationship-policy.json)。',
    '',
    '|序号|关系类型与依据|允许来源|模式|用法及数量|内部目标|实测来源|',
    '|---:|---|---|---|---|---|---|']
for index,p in enumerate(d['policies'],1):
    mode=p['mode'].replace('Internal','内部').replace('External','外部')
    target=' '.join([p['targetRoot'],p['media']]).strip() or '仅外部'
    if p['use'] in ('compatibility-only','example'):
        amount=use[p['use']]+'，'+descriptions.get(p['role'],limits[p['count']])
    else:
        amount=descriptions.get(p['role'],use[p['use']]+'，'+limits[p['count']])
    matched='、'.join(f'{kind}（{count}）' for kind,count in p['sourceCounts'].items())
    lines.append(f"|{index}| `{p['type']}`<br>{p['standard']} | `{p['owners']}` |{mode}|{amount}| `{target}` |{matched}|")
(out/'standard-relationship-policy.md').write_text('\n'.join(lines)+'\n')
