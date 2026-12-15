#!/usr/bin/env python3
"""Use paired native slide objects with explicit controls for DrawingML declarations."""
from collections import Counter,defaultdict
from copy import deepcopy
from importlib.util import spec_from_file_location,module_from_spec
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from posixpath import dirname,basename,normpath,join
import sys
from lxml import etree as X

spec=spec_from_file_location('shared',Path(__file__).with_name('check-pptx-shared-declarations.py'))
shared=module_from_spec(spec)
spec.loader.exec_module(shared)
read,write,digest=shared.read,shared.write,shared.digest
sources={'P225':'S','P227':'T'}
PART='ppt/slides/v004-owner-native-paint.xml'
REL='ppt/slides/_rels/v004-owner-native-paint.xml.rels'
# Bind named groups to active outer types. Preserve the original explicit
# QName of the matching child when there are homonyms in other vocabularies.
groups={52:'CT_SRgbColor',62:'CT_OfficeArtExtensionList',72:'CT_ColorReplaceEffect',
        76:'CT_Blip',80:'CT_ConnectorLocking',137:'CT_TextBodyProperties',
        168:'CT_GradientFillProperties',175:'CT_BlipFillProperties',182:'CT_FillEffect',188:'CT_EffectContainer',
        194:'CT_ShapeProperties',225:'CT_ShapeProperties',231:'CT_LineProperties',235:'CT_LineProperties',
        240:'CT_LineProperties',300:'CT_TextBodyProperties',306:'CT_TextParagraphProperties',
        312:'CT_TextParagraphProperties',314:'CT_TextParagraphProperties',319:'CT_TextParagraphProperties',
        331:'CT_TextCharacterProperties',332:'CT_TextCharacterProperties',353:'CT_TextParagraph'}
fields={28:('CT_TextBodyProperties','lIns'),79:('CT_Connection','id'),322:('CT_TextCharacterProperties','kern'),
        'SV-003':('CT_TextFont','panose')}
empty={47,48,49,50,51,139,140,151,163,181,218,232,233,298,299,305,309,313,318,328,329}
types={24,81,89,141,148,149,177,184,191,202,212,216,217,317,326,330,346,352}
targets=sorted(set(groups)|empty|types|{28,79,322})+['SV-003']


def native_slide(root,variant):
    p='{'+root.nsmap['p']+'}'
    a='{'+root.nsmap['a']+'}'
    r='{'+root.nsmap['r']+'}'
    tree=root.find(p+'cSld/'+p+'spTree')
    tree[:]=list(tree)[:2]
    def add(parent,tag,**attrs):
        return X.SubElement(parent,a+tag,{key:str(value) for key,value in attrs.items()})
    def obj(parent,kind,i):
        typ={'sp':'Sp','cxnSp':'CxnSp','grpSp':'GrpSp'}[kind]
        node=X.SubElement(parent,p+kind)
        props=X.SubElement(node,p+'nv'+typ+'Pr')
        X.SubElement(props,p+'cNvPr',id=str(i),name='Drawing '+str(i))
        visual=X.SubElement(props,p+'cNv'+typ+'Pr')
        X.SubElement(props,p+'nvPr')
        geom=X.SubElement(node,p+('grpSpPr' if kind=='grpSp' else 'spPr'))
        xf=add(geom,'xfrm')
        add(xf,'off',x=100000+1250000*(i%8),y=100000+(i//100-7)*1800000)
        add(xf,'ext',cx=960000,cy=1200000)
        return node,geom,visual
    def color(node,v):
        return add(node,'srgbClr',val='009977' if v else '334455')
    def preset(props):
        add(add(props,'prstGeom',prst='rect'),'avLst')
    def objset(base,v):
        node,props,_=obj(tree,'sp',base)
        custom=add(props,'custGeom')
        add(add(custom,'gdLst'),'gd',name='guide',fmla='val '+str(30+v))
        path=add(add(custom,'pathLst'),'path',w=100,h=100)
        add(add(path,'moveTo'),'pt',x=0,y=0)
        for verb,points in [('quadBezTo',[(10,70),(50,90)]),('cubicBezTo',[(70,100),(90,40),(99,1)])]:
            part=add(path,verb)
            for x,y in points:add(part,'pt',x=x+v,y=y)
        if v:add(path,'close')
        grad=add(props,'gradFill')
        stops=add(grad,'gsLst')
        clr=color(add(stops,'gs',pos='0%'),v)
        for name in ('comp','inv','gray','gamma','invGamma') if v else ():
            add(clr,name)
        color(add(stops,'gs',pos='100%'),1-v)
        if v:add(grad,'lin',ang=5400000)
        else:add(grad,'path',path='circle')
        ln=add(props,'ln',w=12700)
        if v:
            add(ln,'noFill')
            add(ln,'prstDash',val='dash')
            add(ln,'bevel')
        else:
            color(add(ln,'solidFill'),0)
            add(add(ln,'custDash'),'ds',d='100%',sp='50%')
            add(ln,'miter')
        if v:
            dag=add(props,'effectDag',type='tree')
            color(add(add(dag,'fill'),'solidFill'),v)
            add(dag,'grayscl')
        else:
            add(props,'effectLst')
        ext=add(add(props,'extLst'),'ext',uri='urn:drawing-'+str(v))
        X.SubElement(ext,'{urn:local-drawing}preview',state='enabled' if v else 'disabled')
        body=X.SubElement(node,p+'txBody')
        setting=add(body,'bodyPr',lIns='2147483647' if v else '-2147483648')
        add(setting,'spAutoFit' if v else 'normAutofit')
        if v:add(setting,'flatTx',z=1905)
        else:add(setting,'sp3d')
        para=add(body,'p')
        fmt=add(para,'pPr')
        if v:
            for name in ['buClrTx','buSzTx','buFontTx']:add(fmt,name)
            add(add(fmt,'buBlip'),'blip',**{r+'embed':'rIdPicture'})
        else:
            color(add(fmt,'buClr'),v)
            add(fmt,'buSzPct',val='80%')
            add(fmt,'buFont',typeface='Arial')
            add(fmt,'buChar',char='●')
        run=add(para,'r')
        props=add(run,'rPr',kern=400000 if v else 0,u='sng')
        if v:
            add(props,'uLnTx')
            add(props,'uFillTx')
        else:
            add(props,'uLn',w=12700)
            color(add(add(props,'uFill'),'solidFill'),v)
        add(props,'latin',typeface='Georgia' if v else 'Arial',panose='FFFFFFFFFFFFFFFFFFFF' if v else '00000000000000000000')
        add(run,'t').text='Revision '+str(v)
        add(add(para,'br'),'rPr',b=v)
        fld=add(para,'fld',id='{30891CBA-D585-4D9F-A8AE-9C6D'+str(base+10000000)+'}',type='slidenum')
        add(fld,'t').text='7' if v else '3'
        para=add(body,'p')
        if v:add(add(para,'pPr'),'buNone')
        else:add(add(para,'pPr'),'buChar',char='*')
        run=add(para,'r')
        props=add(run,'rPr',u='dbl')
        color(add(add(props,'uFill'),'solidFill'),v)
        add(run,'t').text='Other'
        image,props,_=obj(tree,'sp',base+1)
        preset(props)
        fill=add(props,'blipFill')
        attrs={r+'embed':'rIdPicture'}
        if v:attrs[r+'link']='rIdAlternate'
        blip=add(fill,'blip',**attrs)
        if v:
            add(blip,'alphaCeiling')
            add(blip,'alphaFloor')
            color(add(blip,'alphaInv'),v)
            add(add(add(blip,'alphaMod'),'cont'),'grayscl')
            color(add(blip,'clrRepl'),v)
            duo=add(blip,'duotone')
            color(duo,v)
            color(duo,1-v)
            add(blip,'grayscl')
            add(add(fill,'stretch'),'fillRect')
        else:
            add(blip,'alphaModFix',amt='55%')
            add(fill,'tile')
        ln=add(props,'ln')
        add(ln,'round' if v else 'miter')
        body=X.SubElement(image,p+'txBody')
        add(add(body,'bodyPr'),'noAutofit' if v else 'spAutoFit')
        add(body,'p')
        _,props,connections=obj(tree,'cxnSp',base+2)
        add(connections,'cxnSpLocks',**{key:v for key in ('noGrp','noSelect','noRot','noChangeAspect','noMove',
            'noResize','noEditPoints','noAdjustHandles','noChangeArrowheads','noChangeShapeType')})
        add(connections,'stCxn',id=base+v,idx=v)
        add(connections,'endCxn',id=base+1-v,idx=3-v)
        add(add(props,'prstGeom',prst='line'),'avLst')
        group,style,_=obj(tree,'grpSp',base+3)
        xf=style.find(a+'xfrm')
        add(xf,'chOff',x=0,y=0)
        add(xf,'chExt',cx=10000000,cy=4000000)
        color(add(style,'solidFill'),v)
        _,props,_=obj(group,'sp',base+4)
        preset(props)
        if v:add(props,'grpFill')
        else:add(props,'noFill')
    objset(700,variant)
    objset(800,1)
    return root


def locate(model,root,ns):
    active=defaultdict(list)
    def bind(node,owner,kind,name,attr):
        if kind=='complexType' and name and X.QName(name).namespace==ns:
            active[X.QName(name).localname].append(node)
    errors=shared.walk_typed(model,root,bind)
    assert not errors,str(errors[0])[:180]
    return active


def params(element,component,validators,root,global_entry=False,removed_in_2026=False):
    probes={}
    def append(op,key,value):
        node=deepcopy(element)
        shared.assign(node,op,key,value)
        parent=element.getparent()
        parent.replace(element,node)
        try:
            valid=[validator.validate(root) for validator in validators]
            probes[X.tostring(root,encoding='unicode')]=valid
        finally:
            parent.replace(node,element)
    append('field','invalidDrawingAttribute','1')
    append('nested',None,None)
    append('rename',None,None)
    for name,field in component.attributes.items():
        assert name and field.type
        append('field',name,None)
        values=shared.lexical_values(field.type)
        if name=='panose':values=['00'*10,'FF'*10,'af'*10,'00'*9,'00'*11,'GG'*10]
        if name=='lIns':values=['-2147483649','-2147483648','2147483647','2147483648','2.5mm','0']
        if name=='kern':values=['-1','0','400000','400001']
        if field.default is not None:values=[*values,field.default]
        if name=='id' and component.local_name=='CT_Connection':
            values=['-1','0','700','4294967295','4294967296']
        for value in values:append('field',name,value)
    if global_entry:
        probe=deepcopy(root)
        probe.find('.//{*}spTree').append(deepcopy(element))
        valid=[validator.validate(probe) for validator in validators]
        assert valid==[False,False]
        probes[X.tostring(probe,encoding='unicode')]=valid
    if component.local_name=='CT_GraphicalObjectData':
        extra='<v:detail xmlns:v="urn:unknown"><v:point/></v:detail>'
        for content in ('',extra,extra+extra):append('content',None,'<content>'+content+'</content>')
    elif component.local_name=='CT_OfficeArtExtension':
        extra='<v:detail xmlns:v="urn:unknown"><v:point/></v:detail>'
        for content in ('',extra,extra+extra):append('content',None,'<content>'+content+'</content>')
    elif not component.is_empty():
        for content,_ in shared.content_cases(component.content):
            append('content',None,content)
    probes[X.tostring(root,encoding='unicode')]=[True,True]
    for i in (0,1):
        expected={True} if removed_in_2026 and i else {True,False}
        assert {row[i] for row in probes.values()}>=expected
    return [{'xml':xml,'valid':valid} for xml,valid in probes.items()]


def carrier_type(num,index):
    if num in groups:return groups[num]
    if num in fields:return fields[num][0]
    return index['DG-%03d'%num]['name']


def tag(node):
    return X.QName(node).localname


def anchor(node):
    owner=next(x for x in node.iterancestors() if tag(x) in ('sp','cxnSp','grpSp'))
    return int(owner.find('.//{*}cNvPr').get('id'))


def eligible(num,node):
    if anchor(node)>=800:return False
    if num==52:return tag(node.getparent())=='gs' and len(node)==5
    if num in (76,177):return tag(node.getparent())=='blipFill'
    if num in (326,'SV-003'):return tag(node)=='latin'
    if num in (28,137,300):return node.get('lIns') is not None
    if num in (322,331,332):return node.get('kern') is not None
    if num in (231,235,240):return anchor(node)==700
    if num in (225,194):return anchor(node)==700
    if num==188:return tag(node)=='effectDag'
    if num==330:return node.getparent().get('u')=='dbl'
    return True


def identity(node):
    return digest(X.tostring(node,method='c14n',exclusive=True))


def match(control,node):
    candidates=[item for item in control if anchor(item)==anchor(node) and tag(item)==tag(node)]
    # The same empty marker in an unrelated slot does not establish a control.
    def path(item):return [tag(a) for a in item.iterancestors()]
    return next((x for x in candidates if path(x)==path(node)),None)


def plan(assets,schemas,fixtures,out):
    out.mkdir(parents=True,exist_ok=True)
    annexes=shared.Annexes(schemas)
    index=read(assets/'规范条款与值域.json')
    docs={d['id']:d for d in read(assets/'源包与编译.json')['records']}
    for sample,family in sources.items():
        record=docs[sample]
        original=fixtures/record['name']
        assert digest(original.read_bytes())==record['hash']
        uri=index['DG-024']['model'][family]['target']
        schema=annexes.model('E'+family,uri)
        with ZipFile(original) as pkg:
            roots=[native_slide(X.fromstring(pkg.read(PART)),v) for v in (0,1)]
            main=X.QName(roots[1]).namespace
            validators=[annexes.validator(label+family,main) for label in ('E','I')]
            for validator in validators:
                for root in roots:validator.assertValid(root)
            model=annexes.model('E'+family,main)
            control,active=[locate(model,x,uri) for x in roots]
            checks=[]
            cases={}
            for number in targets:
                key='DG-%03d'%number if isinstance(number,int) else number
                entry=index[key]
                carrier=carrier_type(number,index)
                element=next((x for x in active[carrier] if eligible(number,x)),None)
                assert element is not None,(key,carrier)
                component=schema.types[carrier]
                if number in groups:
                    if number in (76,80):
                        group=schema.attribute_groups[entry['name']]
                        assert all(name in component.attributes and field.default==component.attributes[name].default
                                   for name,field in group.items())
                    else:
                        def contains(part):
                            return isinstance(part,shared.xmlschema.validators.XsdGroup) and (
                                part.local_name==entry['name'] or any(contains(x) for x in part))
                        assert contains(component.content),(key,carrier)
                if number in fields:
                    field=fields[number][1]
                    kind=component.attributes[field].type
                    assert entry['name'] in [x.local_name for x in [kind,*getattr(kind,'member_types',())]]
                before=match(control[carrier],element)
                assert before is None or identity(before)!=identity(element),(key,carrier,tag(element))
                peer=next(other for other in active[carrier] if anchor(other)==anchor(element)+100 and tag(other)==tag(element))
                peer_before=match(control[carrier],peer)
                assert peer_before is not None and identity(peer_before)==identity(peer)
                if carrier not in cases:
                    cases[carrier]=params(element,component,validators,roots[1])
                checks.append(dict(id=key,carrier=carrier,anchor=anchor(element),path='/'.join([tag(x) for x in reversed(list(element.iterancestors()))]+[tag(element)]),
                    route=shared.position(element),peer=shared.position(peer),old=identity(before) if before is not None else None,new=identity(element)))
            relationships=X.fromstring(pkg.read(REL))
            image=next(rel for rel in relationships if rel.get('Id')=='rIdPicture')
            X.SubElement(relationships,image.tag,Id='rIdAlternate',Type=image.get('Type'),Target='https://example.invalid/preview.png',TargetMode='External')
            files=[]
            for v,root in enumerate(roots):
                file=sample+'-'+str(v)+'.pptx'
                updates={k:X.tostring(x,encoding='UTF-8',xml_declaration=True) for k,x in [(PART,root),(REL,relationships)]}
                with ZipFile(out/file,'w',compression=ZIP_DEFLATED) as target:
                    for part in pkg.namelist():
                        target.writestr(part,updates.get(part,pkg.read(part)))
                files.append({'file':file,'sha256':digest((out/file).read_bytes())})
        write(out/(sample+'-plan.json'),dict(id=sample,family=family,name=record['name'],original=record['hash'],part=PART,checks=checks,donors=files))
        write(out/(sample+'-probes.json'),cases)
        print(sample,len(checks),sum(map(len,cases.values())))


def ordinal(pkg,part):
    main=X.fromstring(pkg.read('ppt/presentation.xml'))
    paths={rel.get('Id'):normpath(join('ppt',rel.get('Target'))).lstrip('/') for rel in X.fromstring(pkg.read('ppt/_rels/presentation.xml.rels'))}
    for index,slide in enumerate(main.findall('{*}sldIdLst/{*}sldId')):
        rid=next(v for k,v in slide.attrib.items() if k.startswith('{') and X.QName(k).localname=='id')
        if paths[rid]==part:
            return int(main.get('firstSlideNum','1'))+index
    raise AssertionError('Imported owner is not in the presentation')


def check_links(pkg,path,root,media):
    rels=X.fromstring(pkg.read(join(dirname(path),'_rels',basename(path)+'.rels')))
    by_id={r.get('Id'):r for r in rels}
    count=0
    for item in root.findall('.//{*}blip'):
        for field,reference in item.attrib.items():
            if X.QName(field).localname not in ('embed','link'):continue
            rel=by_id[reference]
            assert rel.get('Type').endswith('/image')
            if X.QName(field).localname=='embed':
                assert rel.get('TargetMode')!='External'
                assert pkg.read(normpath(join(dirname(path),rel.get('Target'))).lstrip('/'))==media
            else:
                assert rel.get('TargetMode')=='External' and rel.get('Target')=='https://example.invalid/preview.png'
            count+=1
    return count


def verify(assets,schemas,fixtures,out):
    annexes=shared.Annexes(schemas)
    index=read(assets/'规范条款与值域.json')
    counters=Counter()
    accepted=defaultdict(dict)
    records=[]
    for sample,family in sources.items():
        plan=read(out/(sample+'-plan.json'))
        result=read(out/(sample+'-result.json'))
        probes=read(out/(sample+'-probes.json'))
        schema=read(out/(sample+'-results-schema.json'))
        uri=index['DG-024']['model'][family]['target']
        assert digest((fixtures/plan['name']).read_bytes())==plan['original']
        original=ZipFile(fixtures/plan['name'])
        media=original.read('ppt/media/v004-owner-texture.png')
        original.close()
        roots=[]
        for donor in plan['donors']:
            assert digest((out/donor['file']).read_bytes())==donor['sha256']
            with ZipFile(out/donor['file']) as pkg:
                roots.append(X.fromstring(pkg.read(PART)))
        pml=X.QName(roots[0]).namespace
        model=annexes.model('E'+family,pml)
        validators=[annexes.validator(profile+family,pml) for profile in ('E','I')]
        assert set(schema)==set(probes)
        for carrier,items in probes.items():
            cases=schema[carrier]
            assert len(cases)==len(items)
            for case,probe in zip(cases,items):
                assert digest(probe['xml'].encode())==case['hash']
                assert [not x for x in case['diagnostics']]==probe['valid']
                for edition,valid in zip(('E','I'),probe['valid']):
                    counters[edition+('-valid' if valid else '-invalid')]+=1
                counters['different-expectations']+=int(probe['valid'][0]!=probe['valid'][1])
        for entry in plan['checks']:
            accepted[entry['id']][family]=dict(source=sample,**{k:v for k,v in entry.items() if k!='id'})
            assert entry['carrier'] in schema
        for mode in ('adjacent','imports'):
            assert len(result[mode])==2
            for record in result[mode]:
                path=out/record['file']
                assert digest(path.read_bytes())==record['sha256']
                assert [target['variant'] for target in record['targets']]==([1] if mode=='adjacent' else [0,1])
                counters['files']+=1
                with ZipFile(path) as pkg:
                    for target in record['targets']:
                        variant=target['variant']
                        part=target['part']
                        node=X.fromstring(pkg.read(part))
                        expected=deepcopy(roots[variant])
                        if mode=='imports' and variant==1:
                            assert part!=PART
                            number=ordinal(pkg,part)
                            for field in expected.findall('.//{*}fld[@type="slidenum"]/{*}t'):
                                counters['refreshed-field']+=int(field.text!=str(number))
                                field.text=str(number)
                        else:assert part==PART
                        assert identity(node)==identity(expected)
                        for validator in validators:
                            validator.assertValid(node)
                            counters['output-xsd']+=1
                        counters['resource-links']+=check_links(pkg,part,node,media)
                        if not variant:continue
                        active=locate(model,node,uri)
                        for entry in plan['checks']:
                            item=shared.resolve(node,entry['route'])
                            peer=shared.resolve(node,entry['peer'])
                            assert item in active[entry['carrier']] and peer in active[entry['carrier']]
                            assert anchor(item)==entry['anchor'] and anchor(peer)==entry['anchor']+100
                            assert identity(item)==identity(shared.resolve(expected,entry['route']))
                            assert identity(peer)==identity(shared.resolve(expected,entry['peer']))
                            counters['paired-bindings']+=1
        records.append(dict(id=sample,name=plan['name'],source=plan['original'],donors=plan['donors'],
            adjacent=result['adjacent'],imports=result['imports'],probes=schema))
    assert len(accepted)==66 and all(set(v)=={'S','T'} for v in accepted.values())
    assert counters['files']==8 and counters['paired-bindings']==528 and counters['output-xsd']==24
    write(out/'standard-drawing-declarations.json',dict(accepted=accepted,counts=counters,records=records))
    print(counters)


if __name__=='__main__':
    globals()[sys.argv[1]](*map(Path,sys.argv[2:]))
