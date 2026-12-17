#!/usr/bin/env python3
"""Exercise chart declarations through actual slide-level chart relationships."""
from collections import defaultdict,Counter
from copy import deepcopy
from importlib.util import module_from_spec,spec_from_file_location
from pathlib import Path
from posixpath import basename,dirname,normpath,join
from zipfile import ZipFile,ZIP_DEFLATED
import sys
from lxml import etree as X

spec=spec_from_file_location('shared',Path(__file__).with_name('check-pptx-shared-declarations.py'))
shared=module_from_spec(spec)
spec.loader.exec_module(shared)
read,write,digest=shared.read,shared.write,shared.digest
sources={'P224':'S','P226':'T'}
CHART='ppt/charts/v004-owner-chart-1.xml'
OWNER='ppt/slides/v004-owner-chart-1.xml'
plots={'line3D':'line-3d','area':'area','area3D':'area-3d','pie':'pie','pie3D':'pie-3d','stock':'stock',
       'surface':'surface','surface3D':'surface-3d','ofPie':'of-pie','bar':'bar','doughnut':'doughnut'}
keys=(3,5,13,16,17,18,20,26,45,59,60,64,73,74,75,76,83,90,99,100,101,106,109,113,115,116,129,132,133,134,
      135,136,137,143,144,145,146,147,162,163,168,169,171,175,176,181,184,187,188,191,192,199,200,216)
# Confirm a repeated named group in its real outer carrier. The complete
# parent model, including the group, is probed, not a stand-alone surrogate.
parents={73:'CT_DLbl',74:'CT_DLbl',76:'CT_DLbls',101:'CT_AreaSer',113:'CT_Line3DChart',
         129:'CT_BarChart',132:'CT_AreaChart',135:'CT_PieChart',145:'CT_SurfaceChart',
         181:'CT_SerAx',191:'CT_LegendEntry'}
simple={59:'CT_HoleSize',60:'CT_HoleSize',162:'CT_AxisUnit',168:'CT_PictureStackUnit',175:'CT_LogBase',216:'CT_HoleSize'}


def chart(namespace,kind,variant,hole):
    c='{'+namespace+'}'
    a='{'+namespace.replace('/chart','/main')+'}'
    revision='B' if variant else 'A'
    def add(parent,name,value=None,**attrs):
        if value is not None:attrs['val']=str(value)
        return X.SubElement(parent,c+name,attrs)
    def text(parent,kind):
        rich=add(parent,kind)
        X.SubElement(rich,a+'bodyPr')
        para=X.SubElement(rich,a+'p')
        X.SubElement(X.SubElement(para,a+'r'),a+'t').text='Field '+revision
    def layout(parent):
        node=add(add(parent,'layout'),'manualLayout')
        add(node,'x','0.2' if variant else '0.1')
    def pt(parent,i,value):
        add(add(parent,'pt',idx=str(i)),'v').text=str(value)
    def labels(parent):
        block=add(parent,'dLbls')
        child=add(block,'dLbl')
        add(child,'idx',variant)
        layout(child)
        text(add(child,'tx'),'rich')
        add(child,'showVal',variant)
        add(block,'showCatName',1-variant)
        add(block,'showLeaderLines',variant)
    def series(parent,i):
        ser=add(parent,'ser')
        add(ser,'idx',i)
        add(ser,'order',i)
        name='Audit '+revision+str(i)
        source=add(add(ser,'tx'),'strRef')
        add(source,'f').text='Sheet1!$'+chr(66+i)+'$1'
        cache=add(source,'strCache')
        add(cache,'ptCount',1)
        pt(cache,0,name)
        if kind in ('area','bar'):
            opts=add(ser,'pictureOptions')
            add(opts,'pictureFormat','stackScale')
            add(opts,'pictureStackUnit','2.5' if variant else '1E-5')
            data=add(ser,'dPt')
            add(data,'idx',variant)
            add(data,'invertIfNegative',variant)
            labels(ser)
            trend=add(ser,'trendline')
            add(trend,'trendlineType','linear')
            add(trend,'dispEq',1)
            label=add(trend,'trendlineLbl')
            layout(label)
            text(add(label,'tx'),'rich')
        cat=add(add(ser,'cat'),'multiLvlStrRef')
        add(cat,'f').text='Sheet1!$A$2:$B$4'
        cache=add(cat,'multiLvlStrCache')
        add(cache,'ptCount',3)
        inner=add(cache,'lvl')
        pt(inner,2,revision+'3')
        pt(inner,0,revision+'1')
        outer=add(cache,'lvl')
        pt(outer,0,revision+'-group')
        values=add(add(ser,'val'),'numLit')
        add(values,'ptCount',3)
        for j in range(3):pt(values,j,(i+1)*10+j+variant)
    root=X.Element(c+'chartSpace',nsmap={'c':namespace,'a':a[1:-1]})
    pivot=add(root,'pivotSource')
    add(pivot,'name').text='Summary'+revision
    add(pivot,'fmtId',variant)
    protection=add(root,'protection')
    add(protection,'selection',variant)
    core=add(root,'chart')
    pivot_fmt=add(add(core,'pivotFmts'),'pivotFmt')
    add(pivot_fmt,'idx',variant)
    body=add(core,'plotArea')
    layout(body)
    plot=add(body,kind+'Chart')
    if kind=='ofPie':add(plot,'ofPieType','pie')
    if kind=='bar':add(plot,'barDir','col')
    if kind in ('line3D','area','area3D','bar'):add(plot,'grouping','clustered' if kind=='bar' else 'standard')
    if kind.startswith('surface'):add(plot,'wireframe',variant)
    for i in range(4 if kind=='stock' else 1 if kind in ('pie','pie3D','ofPie','doughnut') else 2):
        series(plot,i)
    if kind=='stock':
        bars=add(plot,'upDownBars')
        for role in ('upBars','downBars'):
            solid=X.SubElement(add(add(bars,role),'spPr'),a+'solidFill')
            X.SubElement(solid,a+'srgbClr',val='11AACC' if variant else '112233')
    if kind=='doughnut':add(plot,'holeSize',hole)
    if kind=='ofPie':
        add(plot,'splitType','cust')
        split=add(plot,'custSplit')
        add(split,'secondPiePt',variant+1)
    if kind.startswith('surface'):
        bands=add(plot,'bandFmts')
        band=add(bands,'bandFmt')
        add(band,'idx',variant)
    if kind not in ('pie','pie3D','ofPie','doughnut'):
        names=['catAx','valAx']
        if kind.endswith('3D'):names.append('serAx')
        for i in range(len(names)):add(plot,'axId',100+i)
        for i,name in enumerate(names):
            axis=add(body,name)
            add(axis,'axId',100+i)
            scaling=add(axis,'scaling')
            if name=='valAx':add(scaling,'logBase',1000 if variant else 2)
            add(axis,'axPos',['b','l','b'][i])
            add(axis,'crossAx',100 if i==1 else 101)
            if name=='valAx':
                add(axis,'majorUnit','1E-5' if variant else '2.5')
                display=add(axis,'dispUnits')
                add(display,'builtInUnit','thousands' if variant else 'millions')
                label=add(display,'dispUnitsLbl')
                text(add(label,'tx'),'rich')
            if name=='serAx':
                add(axis,'tickLblSkip',1+variant)
                add(axis,'tickMarkSkip',2+variant)
        table=add(body,'dTable')
        add(table,'showKeys',variant)
    legend=add(core,'legend')
    item=add(legend,'legendEntry')
    add(item,'idx',0)
    text(item,'txPr')
    extension=add(add(root,'extLst'),'ext',uri='urn:chart-check')
    X.SubElement(extension,'{urn:chart-check}settings',value=revision)
    return root


def candidates(family):
    for kind in plots:
        if kind=='doughnut':
            yield kind,('1%','90%')
            if family=='T':
                yield kind,('1','90')
        else:
            yield kind,(None,None)


def bindings(model,root,uri):
    active=defaultdict(list)
    def collect(element,owner,kind,name,attr):
        if kind=='complexType' and name and X.QName(name).namespace==uri:
            active[X.QName(name).localname].append(element)
    errors=shared.walk_typed(model,root,collect)
    assert not errors,str(errors[0])[:160]
    return active


def probes(root,element,component,validators):
    tests={}
    def add(operation,name,value):
        changed=deepcopy(element)
        shared.assign(changed,operation,name,value)
        parent=element.getparent()
        parent.replace(element,changed)
        try:
            results=[v.validate(root) for v in validators]
            assert results[0]==results[1]
            tests[X.tostring(root,encoding='unicode')]=results[0]
        finally:
            parent.replace(changed,element)
    add('field','invalidChartProperty','yes')
    add('rename',None,None)
    for key,field in component.attributes.items():
        assert key and field.type
        add('field',key,None)
        values=shared.lexical_values(field.type)
        if component.local_name=='CT_HoleSize':
            values=['0%','1%','0001%','89%','90%','91%','1.0%','0','1','90','91','-1','no-percent']
        elif component.local_name in ('CT_AxisUnit','CT_PictureStackUnit','CT_LogBase'):
            values=['-1','0','1E-5','1.999','2','10','1000','1000.1','INF','NaN','bad']
        for value in values:
            add('field',key,value)
    if component.local_name=='CT_Extension':
        extra='<vendor xmlns="urn:probe"><child/></vendor>'
        for content in ('',extra,extra+extra):
            add('content','', '<content>'+content+'</content>')
    elif not component.is_empty():
        for content,expected in shared.content_cases(component.content):
            add('content','',content)
    tests[X.tostring(root,encoding='unicode')]=True
    assert set(tests.values())=={False,True}
    return [{'xml':xml,'valid':valid} for xml,valid in tests.items()]


def covers_group(component,local):
    def walk(part):
        if not isinstance(part,shared.xmlschema.validators.XsdGroup):
            return False
        return part.local_name==local or any(walk(child) for child in part)
    return walk(component.content)


def eligible(index,key,model,active,uri):
    i=int(key.split('-')[1])
    name=index[key]['name']
    carrier=parents.get(i,simple.get(i,name))
    if not active.get(carrier):
        return None
    component=model.types[carrier]
    if i in parents:
        assert covers_group(component,name),(carrier,name)
    if i in simple:
        original=component.attributes['val'].type
        members=[original,*getattr(original,'member_types',())]
        assert name in [v.local_name for v in members],(name,original)
        if not model.types[name].is_valid(active[carrier][0].get('val')):
            return None
    for element in active[carrier]:
        if i==3 and X.QName(element).localname!='idx':
            continue
        if i==26 and element.find('{'+uri+'}manualLayout') is None:
            continue
        return carrier,element


def plan(assets,schemas,fixtures,out):
    out.mkdir(parents=True,exist_ok=True)
    annexes=shared.Annexes(schemas)
    index=read(assets/'规范条款与值域.json')
    docs={item['id']:item for item in read(assets/'源包与编译.json')['records']}
    for sample,family in sources.items():
        uri=index['GC-003']['model'][family]['target']
        model=annexes.model('E'+family,uri)
        validators=[annexes.validator(label+family,uri) for label in ('E','I')]
        required={'GC-%03d'%i for i in keys if family in index['GC-%03d'%i]['model']}
        covered=set()
        record=docs[sample]
        path=fixtures/record['name']
        assert digest(path.read_bytes())==record['hash']
        with ZipFile(path) as pkg:
            for n,(kind,holes) in enumerate(candidates(family)):
                ident=sample+'-'+str(n+1).zfill(2)
                roots=[chart(uri,kind,v,hole) for v,hole in enumerate(holes)]
                for root in roots:
                    for validator in validators:validator.assertValid(root)
                active=bindings(model,roots[1],uri)
                checks=[]
                cases={}
                for key in sorted(required-covered):
                    resolved=eligible(index,key,model,active,uri)
                    if not resolved:continue
                    carrier,element=resolved
                    route=shared.position(element)
                    control=shared.resolve(roots[0],route)
                    assert control.tag==element.tag and X.tostring(control)!=X.tostring(element),(key,carrier,kind)
                    if carrier not in cases:
                        cases[carrier]=probes(roots[1],element,model.types[carrier],validators)
                    checks.append(dict(id=key,carrier=carrier,name=index[key]['name'],route=route,
                        path='/'.join(X.QName(x).localname for x in [*reversed(list(element.iterancestors())),element])))
                    covered.add(key)
                if not checks:
                    print('No target',ident,kind)
                    continue
                donors=[]
                for variant,root in enumerate(roots):
                    file=ident+'-'+str(variant)+'.pptx'
                    with ZipFile(out/file,'w',compression=ZIP_DEFLATED) as target:
                        for part in pkg.namelist():
                            payload=X.tostring(root,encoding='UTF-8',xml_declaration=True) if part==CHART else pkg.read(part)
                            target.writestr(part,payload)
                    donors.append(dict(file=file,sha256=digest((out/file).read_bytes()),hole=holes[variant]))
                report=dict(id=ident,family=family,owner=OWNER,part=CHART,source=sample,name=record['name'],
                   original=record['hash'],kind=plots[kind],donors=donors,checks=checks)
                write(out/(ident+'-plan.json'),report)
                write(out/(ident+'-probes.json'),cases)
                print(ident,kind,len(checks),sum(map(len,cases.values())))
        assert covered==required,sorted(required-covered)


def verify_link(pkg,target,uri):
    part=target['part']
    owner=target['owner']
    slide=X.fromstring(pkg.read(owner))
    p='{'+X.QName(slide).namespace+'}'
    c='{'+uri+'}'
    a=c.replace('/chart}','/main}')
    [frame]=[k for k in slide.findall('.//'+p+'graphicFrame') if k.find(p+'nvGraphicFramePr/'+p+'cNvPr').get('id')==target['shape']]
    payload=frame.find(a+'graphic/'+a+'graphicData')
    assert payload.get('uri') in (uri,'http://schemas.openxmlformats.org/drawingml/2006/chart')
    [rid]=[value for key,value in payload.find(c+'chart').attrib.items() if X.QName(key).localname=='id']
    relationships=X.fromstring(pkg.read(join(dirname(owner),'_rels',basename(owner)+'.rels')))
    [edge]=[rel for rel in relationships if rel.get('Id')==rid]
    assert edge.get('Type').endswith('/chart') and edge.get('TargetMode')!='External'
    assert normpath(join(dirname(owner),edge.get('Target'))).lstrip('/')==part
    content=X.fromstring(pkg.read('[Content_Types].xml'))
    [override]=[k for k in content if k.get('PartName')=='/'+part]
    assert override.get('ContentType')=='application/vnd.openxmlformats-officedocument.drawingml.chart+xml'


def verify(assets,schemas,fixtures,out):
    annexes=shared.Annexes(schemas)
    index=read(assets/'规范条款与值域.json')
    counts=Counter()
    accepted=defaultdict(dict)
    files=[]
    for p in sorted(out.glob('P*-plan.json')):
        plan=read(p)
        case=plan['id']
        result=read(out/(case+'-result.json'))
        probes=read(out/(case+'-probes.json'))
        family=plan['family']
        uri=index['GC-003']['model'][family]['target']
        model=annexes.model('E'+family,uri)
        validators=[annexes.validator(label+family,uri) for label in ('E','I')]
        assert digest((fixtures/plan['name']).read_bytes())==plan['original']
        pairs=[]
        for item in plan['donors']:
            file=out/item['file']
            assert digest(file.read_bytes())==item['sha256']
            with ZipFile(file) as pkg:
                pairs.append(pkg.read(CHART))
        assert pairs[0]!=pairs[1]
        roots=list(map(X.fromstring,pairs))
        assert len(result['imports'])==len(result['adjacent'])==2
        assert result['id']==case
        for key,items in probes.items():
            checks=result['cases'][key]
            assert len(checks)==len(items) and {x['valid'] for x in checks}=={True,False}
            for row,observed in zip(items,checks):
                assert digest(row['xml'].encode())==observed['hash']
                assert observed['valid']==row['valid'] and (row['valid'] or observed['xpath'])
                counts['valid' if row['valid'] else 'invalid']+=1
        for item in plan['checks']:
            key=item['id']
            assert family not in accepted[key]
            control,edited=[shared.resolve(root,item['route']) for root in roots]
            assert control.tag==edited.tag
            old,new=[digest(X.tostring(k)) for k in (control,edited)]
            assert old!=new
            accepted[key][family]=dict(case=case,path=item['path'],carrier=item['carrier'],old=old,new=new)
        for mode in ('adjacent','imports'):
            for saved in result[mode]:
                file=out/saved['file']
                assert digest(file.read_bytes())==saved['sha256']
                assert [x['variant'] for x in saved['targets']]==([1] if mode=='adjacent' else [0,1])
                counts['files']+=1
                with ZipFile(file) as pkg:
                    for target in saved['targets']:
                        verify_link(pkg,target,uri)
                        counts['links']+=1
                        variant=target['variant']
                        data=pkg.read(target['part'])
                        assert data==pairs[variant]
                        root=X.fromstring(data)
                        for validator in validators:
                            validator.assertValid(root)
                            counts['output-xsd']+=1
                        active=bindings(model,root,uri)
                        for item in plan['checks']:
                            key=item['id']
                            resolved=eligible(index,key,model,active,uri)
                            assert resolved
                            carrier,node=resolved
                            assert carrier==item['carrier'] and shared.position(node)==item['route']
                            assert digest(X.tostring(node))==accepted[key][family]['new' if variant else 'old']
                            counts['bindings']+=1
        files.append(dict(id=case,source=plan['name'],sha256=plan['original'],kind=plan['kind'],donors=plan['donors'],
                    imports=result['imports'],adjacent=result['adjacent'],cases=result['cases']))
    assert sorted(accepted)==['GC-%03d'%i for i in keys]
    assert all(set(v)==set(index[k]['model']) for k,v in accepted.items())
    assert len(files)==23 and counts['files']==92 and counts['links']==138 and counts['output-xsd']==276
    write(out/'standard-chart-declarations.json',dict(accepted=accepted,counts=counts,files=files))
    print(counts)


if __name__=='__main__':
    globals()[sys.argv[1]](*map(Path,sys.argv[2:]))
