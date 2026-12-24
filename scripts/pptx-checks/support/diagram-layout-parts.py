# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Bind diagram layout parameters to their declared values and check real imports."""
from collections import Counter, defaultdict
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
import sys
from lxml import etree as X

sys.path.insert(0, str(Path(__file__).resolve().parent))
from declaration_cases import DECLARATIONS, SOURCES
from catalog_parts import run
from typed_hosts import digest, read, walk_typed, write
sources={'P192':('S',1),'P106':('T',2)}
# Each specific type is a member of the same ST_ParameterVal union.
# A value is always assigned to the corresponding parameter role.
roles={
    103:('lin','horzAlign'),104:('lin','vertAlign'),105:('hierChild','chDir'),
    106:('hierChild','chAlign'),107:('hierChild','secChAlign'),108:('lin','linDir'),
    109:('lin','secLinDir'),110:('cycle','stElem'),111:('cycle','rotPath'),112:('cycle','ctrShpMap'),
    113:('conn','bendPt'),114:('conn','connRout'),115:('conn','begSty endSty'),116:('conn','dim'),
    117:('conn','begPts endPts'),118:('hierChild','nodeHorzAlign'),119:('hierChild','nodeVertAlign'),
    120:('conn','fallback'),121:('tx','txDir'),122:('pyra','pyraAcctPos'),123:('pyra','pyraAcctTxMar'),
    124:('tx','txBlDir'),125:('tx','txAnchorHorz txAnchorHorzCh'),126:('tx','txAnchorVert txAnchorVertCh'),
    127:('tx','parTxLTRAlign parTxRTLAlign shpTxLTRAlignCh shpTxRTLAlignCh'),128:('tx','autoTxRot'),
    129:('snake','grDir'),130:('snake','flowDir'),131:('snake','contDir'),132:('snake','bkpt'),
    133:('snake','off'),134:('hierRoot','hierAlign'),
}
id_fields=('modelId','cxnId','srcId','destId','parTransId','sibTransId','presAssocID')
iterator=dict(axis='ch',ptType='node',hideLastTrans='false',st='-2',cnt='3',step='2')
constraint={'type':'w','for':'des','forName':'body','ptType':'node'}
reference=dict(refType='h',refFor='ch',refForName='label',refPtType='asst')


def xml(node):
    return X.tostring(node,encoding='UTF-8',xml_declaration=True,standalone=True)


def replace_model_ids(model,drawing):
    cached={node.get('modelId') for node in drawing.iter()}
    positions=defaultdict(list)
    for node in model.iter():
        for key,val in node.attrib.items():
            if key in id_fields and val not in cached and val not in positions[key]:
                positions[key].append(val)
    assert set(positions)==set(id_fields)
    replacements={}
    seen={}
    for field in id_fields:
        keys=positions[field]
        for val in ('-2147483648','2147483647','{00000000-0000-0000-0000-000000000000}','{FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF}'):
            if val not in replacements.values():
                replacements[next(k for k in keys if k not in replacements)]=val
        if not any(k in replacements for k in keys):
            replacements[keys[0]]=str(700+len(replacements))
    for node in model.iter():
        for key,val in node.attrib.items():
            if key in id_fields and val in replacements:
                node.set(key,replacements[val])
                seen[key]=True
    assert set(seen)==set(id_fields)
    return replacements


def prepare_layout(root,ns,values):
    tree=root.find(ns+'layoutNode')
    params=[]
    for key,(algorithm,names) in roles.items():
        label='DS-%03d'%key
        for name in names.split():
            for value in values[label]+['outside-'+label]:
                tag='probe-'+str(len(params))
                node=X.SubElement(tree,ns+'layoutNode',name=tag)
                alg=X.SubElement(node,ns+'alg',type=algorithm)
                X.SubElement(alg,ns+'param',type=name,val=value)
                params.append(dict(key=label,tag=tag,algorithm=algorithm,name=name,value=value,unknown=value.startswith('outside-')))
    group=X.SubElement(tree,ns+'layoutNode',name='groups')
    for name in ('forEach','presOf','if'):
        parent=group
        for default in (True,False):
            attrs={} if default else iterator.copy()
            if name=='if':
                parent=X.SubElement(group,ns+'choose')
                attrs.update(func='cnt',op='gt',val='0')
            X.SubElement(parent,ns+name,attrs)
    for axis in values['DS-089']:
        X.SubElement(group,ns+'forEach',axis=axis)
    constraints=X.SubElement(group,ns+'constrLst')
    X.SubElement(constraints,ns+'constr',type='h')
    X.SubElement(constraints,ns+'constr',constraint|reference)
    rules=X.SubElement(group,ns+'ruleLst')
    X.SubElement(rules,ns+'rule',type='h')
    X.SubElement(rules,ns+'rule',constraint)
    for count in (0,1,3):
        shape=X.SubElement(group,ns+'shape',type='roundRect')
        listing=X.SubElement(shape,ns+'adjLst')
        for idx in range(count):
            X.SubElement(listing,ns+'adj',idx=str(idx+1),val=['0','1.25','-0.5'][idx])
    return params


def malformed(data,layout,ns):
    for field in id_fields:
        for value in ('-2147483649','2147483648','{ffffffff-FFFF-FFFF-FFFF-FFFFFFFFFFFF}','{FFFF-0}'):
            model=deepcopy(data)
            owner=next(k for k in model.iter() if field in k.attrib)
            owner.set(field,value)
            yield 'data',field+'='+value,model
    roles={
        'forEach':dict(axis='self bad',ptType='bad',hideLastTrans='false bad',st='-2147483649',cnt='-1',step='2147483648'),
        'presOf':dict(axis='bad'),'if':dict(axis='bad'),
        'constr':{'type':None,'for':'bad','ptType':'bad','refType':'bad','refFor':'bad','refPtType':'bad'},
        'rule':{'type':None,'for':'bad','ptType':'bad'},
        'adj':{'idx':'0','val':'bad'},'param':{'type':'bad','val':None},
    }
    for host,attrs in roles.items():
        for attr,val in attrs.items():
            root=deepcopy(layout)
            field='probe-0' if host=='param' else 'groups'
            group=root.find('.//'+ns+'layoutNode[@name="'+field+'"]')
            owner=group.findall('.//'+ns+host)[-1]
            if val is None:
                del owner.attrib[attr]
            else:
                owner.set(attr,val)
            yield 'layout',host+'@'+attr,root
    for field in ('idx','val'):
        root=deepcopy(layout)
        adj=root.findall('.//'+ns+'adj')[-1]
        del adj.attrib[field]
        yield 'layout','missing-adj-'+field,root
    root=deepcopy(layout)
    listing=root.findall('.//'+ns+'adjLst')[-1]
    X.SubElement(listing,ns+'param',type='dim',val='2D')
    yield 'layout','adj-list-invalid-child',root
    for name in ('adj','adjLst','param'):
        root=deepcopy(layout)
        group=root.find('.//'+ns+'layoutNode[@name="groups"]')
        X.SubElement(group,ns+name)
        yield 'layout','wrong-owner-'+name,root


def validate(root,checks,expected=True):
    for validator in checks:
        actual=validator.validate(root)
        assert actual==expected, str(validator.error_log)[:340]


def plan(assets,annexes,fixtures,out):
    out.mkdir(parents=True,exist_ok=True)
    index=read(assets/DECLARATIONS)
    docs={d['id']:d for d in read(assets/SOURCES)['records']}
    for sample,(family,page) in sources.items():
        record=docs[sample]
        path=fixtures/record['name']
        assert digest(path.read_bytes())==record['hash']
        with ZipFile(path) as pkg:
            parts={key:'ppt/diagrams/'+key+str(page)+'.xml' for key in ('layout','data','drawing')}
            layout,data,drawing=[X.fromstring(pkg.read(p)) for p in parts.values()]
            uri=X.QName(layout).namespace
            ns='{'+uri+'}'
            validators=[annexes.validator(label+family,uri) for label in ('E','I')]
            values={}
            for label in ('E','I'):
                model=annexes.model(label+family,uri)
                union={member.local_name for member in model.types['ST_ParameterVal'].member_types}
                for i in [89,*roles]:
                    key='DS-%03d'%i
                    name=index[key]['name']
                    assert name in union if i!=89 else model.types['ST_AxisTypes'].item_type.local_name==name
                    kind=model.types[name]
                    assert not kind.is_valid('outside-'+key)
                    assert values.setdefault(key,list(kind.enumeration))==list(kind.enumeration)
            assert len(values)==33
            replacements=replace_model_ids(data,drawing)
            params=prepare_layout(layout,ns,values)
            for target in (layout,data):
                validate(target,validators)
            probes=[]
            for part,case,root in malformed(data,layout,ns):
                validate(root,validators,False)
                file=sample+'-bad-'+str(len(probes))+'.xml'
                (out/file).write_bytes(xml(root))
                probes.append(dict(part=parts[part],case=case,file=file))
            donor=out/(sample+'.pptx')
            updates={parts['layout']:xml(layout),parts['data']:xml(data)}
            with ZipFile(donor,'w',compression=ZIP_DEFLATED) as target:
                for part in pkg.namelist():
                    target.writestr(part,updates.get(part,pkg.read(part)))
            write(out/(sample+'-plan.json'),dict(id=sample,family=family,page=page,name=record['name'],source=record['hash'],
                donor=digest(donor.read_bytes()),parts=parts,values=values,params=params,probes=probes,replacements=replacements,
                iterator=iterator,constraint=constraint,reference=reference))
            print(sample,len(params),len(probes))


def verify_parts(pkg,plan,file,donor,original,changed,annexes,counters):
    from posixpath import dirname,basename,normpath,join
    parts=file['target']
    page=file['page']
    owner=X.fromstring(pkg.read(page))
    relationships=X.fromstring(pkg.read(join(dirname(page),'_rels',basename(page)+'.rels')))
    rels={rel.get('Id'):(rel.get('Type').rsplit('/',1)[-1],normpath(join(dirname(page),rel.get('Target'))).lstrip('/'))
          for rel in relationships if rel.get('TargetMode')!='External'}
    namespace=X.QName(X.fromstring(pkg.read(parts['layout']))).namespace
    ns='{'+namespace+'}'
    [links]=owner.findall('.//'+ns+'relIds')
    for attribute,role,kind in [('dm','diagramData','data'),('lo','diagramLayout','layout')]:
        [relationship_id]=[val for key,val in links.attrib.items() if X.QName(key).localname==attribute]
        assert rels[relationship_id]==(role,parts[kind])
    data=X.fromstring(pkg.read(parts['data']))
    drawing_id=data.find('.//{*}dataModelExt').get('relId')
    assert rels[drawing_id]==('diagramDrawing',parts['drawing'])
    for kind,path in parts.items():
        source=plan['parts'][kind]
        assert pkg.read(path)==donor.read(source)
        if changed:
            assert path!=source and pkg.read(source)==original.read(source)
            if kind!='drawing':
                assert pkg.read(path)!=original.read(source)
        if kind=='drawing':
            continue
        root=X.fromstring(pkg.read(path))
        for edition in ('E','I'):
            validator=annexes.validator(edition+plan['family'],namespace)
            validate(root,[validator])
            counters['output-xsd']+=1
    source_data=X.fromstring(original.read(plan['parts']['data']))
    assert len(list(source_data.iter()))==len(list(data.iter()))
    observed=Counter()
    for old,new in zip(source_data.iter(),data.iter()):
        for key,value in old.attrib.items():
            expected=plan['replacements'].get(value,value) if key in id_fields else value
            assert new.get(key)==expected
            if expected!=value:
                observed[key]+=1
    assert set(observed)==set(id_fields)
    counters['changed-id-slots']+=sum(observed.values())
    layout=X.fromstring(pkg.read(parts['layout']))
    typed=annexes.model('E'+plan['family'],namespace)
    hosts=Counter()
    def bind(node,active,kind,name,attr):
        if kind=='complexType' and name:
            hosts[X.QName(name).localname]+=1
        if node.tag==ns+'param' and attr=='val':
            assert name==ns+'ST_ParameterVal'
        if node.tag==ns+'forEach' and attr=='axis':
            assert name==ns+'ST_AxisTypes'
    assert not walk_typed(typed,layout,bind)
    assert not walk_typed(typed,data,bind)
    assert all(hosts[t] for t in ('CT_Parameter','CT_ForEach','CT_PresentationOf','CT_When','CT_Constraint','CT_NumericRule','CT_AdjLst','CT_Adj','CT_Pt','CT_Cxn'))
    by_name={k.get('name'):k for k in layout.find(ns+'layoutNode').findall(ns+'layoutNode')}
    domain=defaultdict(list)
    for info in plan['params']:
        algorithm=by_name[info['tag']].find(ns+'alg')
        [parameter]=algorithm.findall(ns+'param')
        assert algorithm.get('type')==info['algorithm']
        assert parameter.attrib=={'type':info['name'],'val':info['value']}
        assert info['unknown']==(info['value'] not in plan['values'][info['key']])
        domain[info['key'],info['name']].append(info['value'])
        counters['unknown' if info['unknown'] else 'known']+=1
    for (label,name),values in domain.items():
        assert values==plan['values'][label]+['outside-'+label]
    group=by_name['groups']
    assert [loop.get('axis') for loop in group.findall(ns+'forEach')][2:]==plan['values']['DS-089']
    assert [len(adj) for adj in group.findall(ns+'shape/'+ns+'adjLst')]==[0,1,3]
    for tag in ('forEach','if','presOf'):
        nodes=group.findall('.//'+ns+tag)
        assert all(nodes[0].get(field) is None and nodes[1].get(field)==value for field,value in iterator.items())
    for tag,attrs in [('rule',constraint),('constr',constraint|reference)]:
        first,second=group.findall('.//'+ns+tag)
        assert first.attrib=={'type':'h'} and second.attrib==attrs


def verify(assets,annexes,fixtures,out):
    index=read(assets/DECLARATIONS)
    counters=Counter()
    results=[]
    for sample in sources:
        plan=read(out/(sample+'-plan.json'))
        result=read(out/(sample+'-result.json'))
        assert len(result['probes'])==len(plan['probes'])==55
        assert [x['name'] for x in result['probes']]==[x['case'] for x in plan['probes']]
        assert len(result['adjacent'])==len(result['imports'])==2
        assert digest((fixtures/plan['name']).read_bytes())==plan['source']
        assert digest((out/(sample+'.pptx')).read_bytes())==plan['donor']
        with ZipFile(fixtures/plan['name']) as original,ZipFile(out/(sample+'.pptx')) as donor:
            for label in ('adjacent','imports'):
                for file in result[label]:
                    assert digest((out/file['file']).read_bytes())==file['sha256']
                    with ZipFile(out/file['file']) as output:
                        verify_parts(output,plan,file,donor,original,label=='imports',annexes,counters)
                    counters['files']+=1
        counters['rejected']+=len(result['probes'])
        results.append({**{k:plan[k] for k in ('family','page','name','source','donor','parts','replacements','values')},**result})
    labels=['DS-%03d'%i for i in (23,24,25,34,57,89,*roles)]+['SV-005']
    assert len(labels)==39 and counters['files']==8 and counters['output-xsd']==32 and counters['rejected']==110
    report=dict(accepted={key:index[key]['name'] for key in labels},roles={'DS-%03d'%k:roles[k] for k in roles},
                counts=dict(counters),sources=results)
    write(out/'standard-diagram-layout.json',report)
    print(counters)


if __name__ == '__main__':
    run(plan, verify)
