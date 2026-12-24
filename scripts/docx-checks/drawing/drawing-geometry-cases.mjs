/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import {tag,attr,update} from './drawing-text-cases.mjs';
import {shapeRoot,shapeCases,rgb,paint} from './drawing-color-cases.mjs';

const custom=shapeRoot+'.custGeom[0]',path=custom+'.pathLst[0].path[0]';
const geom=(lists='',paths='')=>tag('custGeom','',lists+tag('pathLst','',paths));
const guide=(name,formula)=>tag('gd',attr('name',name)+attr('fmla',formula));
const av=tag('avLst','',guide('adj1','val 2400')+guide('adj2','val 3200')+guide('偏移','val 1200'));
const gd=tag('gdLst','',guide('ang','val 5400000')+guide('corner','*/ w adj1 10000'));
const guides=av+gd;
const pos=(x,y,name='pos')=>tag(name,attr('x',x)+attr('y',y));
const pt=(x,y)=>pos(x,y,'pt');
const begin=tag('moveTo','',pt('0','0')),line=tag('lnTo','',pt('w','h')),close=tag('close');
const route=(attrs='',elements=begin+line)=>tag('path',attrs,elements);
const pathOnly=(body,attrs='')=>geom(guides,route(attrs,body));
const preset=(prst,body=tag('avLst'))=>tag('prstGeom',attr('prst',prst),body);
const stroke=(body='',attributes='')=>tag('ln',attributes,body);
const ln=shapeRoot+'.ln[0]';
const extension=body=>tag('extLst','',body);
const aUnit=v=>v.endsWith('cm')?'cm':/^-?\d+$/u.test(v)?'emu':'guide';
const angle=v=>/^-?\d+$/u.test(v)?'degree/60000':'guide';

export function drawingGeometryCases(options){
  const {cases,add,bad,edit,change,cycle}=shapeCases(options);
  cycle([197,222,225],'shape-preset',shapeRoot+'.prstGeom[0]@prst',v=>preset(v),'ShapeType','prstGeom',
    {required:true,guards:['rectangle','missing']});
  change([222],'shape-no-av',shapeRoot+'.prstGeom[0]@prst','rect','arc',v=>preset(v,''));
  bad([222],'shape-two-av',preset('rect',tag('avLst')+tag('avLst')),'avLst');
  bad([225],'shape-overlap',preset('rect')+geom(),'custGeom');
  bad([224],'geometry-no-path',tag('custGeom','',''),'custGeom');
  bad([224],'geometry-wrong-order',geom(gd+av),'avLst');
  add([202,210,211,221,224],'geometry-zero',geom(tag('avLst')+tag('gdLst')+tag('ahLst')+tag('cxnLst')));
  const formulas=v=>geom(av+tag('gdLst','',guide('first','val 37')+guide('corner',v)));
  cycle([200,201,202],'guide-formula',custom+'.gdLst[0].gd[1]@fmla',formulas,
    ['val 0','*/ w adj2 10000','+- adj1 adj2 0'],'gd',{invalid:[],required:true,guards:['\u0000','x'.repeat(4097)]});
  bad([199,201,202],'guide-missing-name',geom(tag('gdLst','',guide(undefined,'val 1'))),'gd');
  bad([202],'guide-foreign',geom(tag('avLst','',tag('pt'))),'pt');
  const handles=(first,second='')=>geom(guides+tag('ahLst','',first+second));
  for(const [id,node,refs,bounds] of [
    [207,'ahXY',['gdRefX','gdRefY'],['minX','maxX','minY','maxY']],
    [208,'ahPolar',['gdRefR','gdRefAng'],['minR','maxR','minAng','maxAng']],
  ]){
    const key=custom+'.ahLst[0].'+node+'[0]';
    for(const ref of refs){
      cycle([199,id,210],node+'-'+ref,key+'@'+ref,v=>handles(tag(node,attr(ref,v),pos('adj1','adj2'))),
        ['adj1','adj2','偏移'],node,{invalid:[],guards:['unknown','corner','w','']});
    }
    for(const k of bounds){
      const degree=k.endsWith('Ang');
      cycle([id,210,degree?204:203],node+'-'+k,key+'@'+k,v=>handles(tag(node,attr(k,v),pos('w','h'))),
        degree?['0','3cd4','ang']:['5000','2cm','corner'],node,{invalid:[],unit:degree?angle:aUnit});
    }
    bad([id,210],node+'-missing',handles(tag(node)),node);
    bad([id,210],node+'-extra',handles(tag(node,'',pos('1','2')+pos('3','4'))),'pos');
    for(const v of ['x','y']){
      const value=c=>handles(tag(node,'',v==='x'?pos(c,'2'):pos('1',c)));
      cycle([205,203,id],node+'-pos-'+v,key+'.pos[0]@'+v,value,['0','偏移','corner'],'pos',
        {required:true,invalid:[],unit:aUnit,guards:['missing','27273042316901','-27273042329601']});
    }
  }
  const xy=tag('ahXY',' gdRefX="adj1"',pos('adj1','0')),polar=tag('ahPolar',' gdRefR="adj2"',pos('0','adj2'));
  const both=tag('ahLst','',xy+polar+xy);
  const site=(angle,body=pos('w','h'))=>tag('cxn',attr('ang',angle),body);
  const sites=v=>tag('cxnLst','',site('0')+site(v));
  cycle([204,209,211],'site-angle',custom+'.cxnLst[0].cxn[1]@ang',v=>geom(guides+sites(v)),
    ['-2147483648','2147483647','3cd4','ang'],'cxn',{required:true,invalid:[],unit:angle,guards:['2147483648','-2147483649','notDefined']});
  bad([209,211],'site-no-pos',geom(tag('cxnLst','',site('3cd4',''))),'cxn');
  bad([211],'site-foreign',geom(tag('cxnLst','',xy)),'ahXY');
  // An out-of-range numeric string also matches the schema's unconstrained
  // token branch. Do not misclassify it as a usable numeric guide reference.
  for(const [id,value,field,body]of [
    [203,'27273042316901',path+'.moveTo[0].pt[0]@x',pathOnly(tag('moveTo','',pt('27273042316901','0')))],
    [204,'2147483648',custom+'.cxnLst[0].cxn[1]@ang',geom(guides+sites('2147483648'))],
  ])add([id],'geom-invalid-token-'+id,body,{readings:[{key:field,expected:value,issue:'invalid'}],
    forbidden:[update(field,value,'0')]});
  const rect=(key,value)=>tag('rect',['l','t','r','b'].map(k=>attr(k,key===k?value:k)).join(''));
  for(const k of ['l','t','r','b'])cycle([203,206], 'geom-rect-'+k,custom+'.rect[0]@'+k,
    v=>geom(guides+rect(k,v)),['-27273042329600','27273042316900','2cm','corner'],'rect',
    {required:true,invalid:[],unit:aUnit,guards:['-27273042329601','27273042316901','notDefined']});
  for(const [id,element,n]of [[213,'moveTo',1],[214,'lnTo',1],[216,'quadBezTo',2],[217,'cubicBezTo',3]]){
    const draw=(count,v='w')=>pathOnly((element==='moveTo'?'':begin)+tag(element,'',
      Array.from({length:count},(_,i)=>pt(i===n-1?v:'100','400')).join(''))+close);
    change([205,id,220],'curve-'+element,path+'.'+element+'[0].pt['+(n-1)+']@x','w','corner',v=>draw(n,v));
    bad([id,220],element+'-short',draw(n-1),element);
    bad([id,220],element+'-long',draw(n+1),'pt');
  }
  const arc=(name,value)=>tag('arcTo',['wR','hR','stAng','swAng'].map(k=>attr(k,k===name?value:k.endsWith('Ang')?'ang':'w')).join(''));
  for(const k of ['wR','hR','stAng','swAng']){
    const degree=k.endsWith('Ang');
    cycle([215,220,degree?204:203],'curve-arc-'+k,path+'.arcTo[0]@'+k,v=>pathOnly(begin+arc(k,v)),
      degree?['0','ang']:['200','corner'],'arcTo',{required:true,invalid:[],unit:degree?angle:aUnit});
  }
  for(const [from,to]of [['open','closed'],['closed','open']]){
    edit([218,220],'curve-'+from,pathOnly(begin+line+(from==='closed'?close:'')),pathOnly(begin+line+(to==='closed'?close:'')),
      [update(path+'@closure',from,to)],{guards:['lnTo','openSubpath']});
  }
  bad([218,220],'curve-close-attr',pathOnly(begin+line+tag('close',' n="1"')),'close');
  bad([218,220],'curve-close-child',pathOnly(begin+line+tag('close','',pt('0','0'))),'close');
  for(const name of ['w','h','fill','stroke','extrusionOk']){
    const size=['w','h'].includes(name),fill=name==='fill';
    cycle(fill?[219,220]:[220],'path-'+name,path+'@'+name,v=>pathOnly(begin+line,attr(name,v)),
      fill?'PathFillMode':size?['0','27273042316900']:['true','false'],'path',
      {initial:fill?'norm':size?'0':'true',unit:size?'emu':undefined,invalid:size?['-1','27273042316901']:['missing']});
  }
  const complex=v=>geom(guides+both+sites('ang')+rect(),route('',begin+line+arc()+close)+route(attr('w',v)));
  change([210,220,221,224,225],'curve-second-path',custom+'.pathLst[0].path[1]@w','200','300',complex);
  bad([221],'curve-unexpected',geom('',line),'lnTo');
  bad([221,224],'curve-two-lists',tag('custGeom','',tag('pathLst')+tag('pathLst')),'pathLst');
  for(const node of ['headEnd','tailEnd']){
    for(const [id,name,set] of [[227,'type','LineEndType'],[228,'w','LineEndWidth'],[229,'len','LineEndLength']]){
      cycle([id,230,245],node+'-'+name,ln+'.'+node+'[0]@'+name,v=>stroke(tag(node,attr(name,v))),
        set,node,{initial:name==='type'?'none':undefined,guards:['other']});
    }
  }
  edit([231],'line-no-fill',stroke(tag('noFill')),stroke(paint(tag('schemeClr',' val="tx1"'))),
    [update(ln+'.noFill[0]@mode','noFill','solidFill',{removed:true})]);
  change([231],'line-color',ln+'.solidFill[0].srgbClr[0]@val','000000','000001',v=>stroke(paint(rgb(v))));
  change([231],'line-pattern',ln+'.pattFill[0]@prst','pct10','pct20',v=>stroke(tag('pattFill',attr('prst',v))));
  change([231],'line-gradient',ln+'.gradFill[0]@flip','x','xy',v=>stroke(tag('gradFill',attr('flip',v))));
  bad([231],'line-image',stroke(tag('blipFill')),'blipFill');
  bad([231],'line-dual',stroke(tag('noFill')+paint(rgb('F00000'))),'solidFill');
  for(const [id,node,next] of [[232,'bevel','round'],[233,'round','bevel']]){
    const joint=n=>ln+'.'+n+'[0]@mode';
    edit([id,235],'join-'+node,stroke(tag(node)),stroke(tag(next)),[update(joint(node),node,next,{afterKey:joint(next)})]);
    bad([id,235],'join-'+node+'-attr',stroke(tag(node,' lim="2%"')),node);
    bad([id,235],'join-'+node+'-child',stroke(tag(node,'',tag('round'))),node);
  }
  cycle([234,235],'join-miter',ln+'.miter[0]@lim',v=>stroke(tag('miter',attr('lim',v))),
    ['0%','500%'],'miter',{unit:'percent',invalid:['-1%']});
  add([234],'join-miter-empty',stroke(tag('miter')));
  bad([235],'join-clash',stroke(tag('bevel')+tag('round')),'round');
  cycle([236,237,240],'line-dash',ln+'.prstDash[0]@val',v=>stroke(tag('prstDash',attr('val',v))),
    'PresetLineDashVal','prstDash');
  add([237],'line-empty-preset',stroke(tag('prstDash')));
  add([239],'line-empty-custom',stroke(tag('custDash')));
  for(const k of ['d','sp']){
    const pattern=v=>stroke(tag('custDash','',tag('ds',' d="2%" sp="8%"')+tag('ds',(k==='d'?' sp="3%"':' d="6%"')+attr(k,v))));
    cycle([238,239,240],'line-dash-'+k,ln+'.custDash[0].ds[1]@'+k,pattern,['0%','250%'],'ds',
      {unit:'percent',required:true,invalid:['-1%']});
  }
  bad([239,240],'line-dash-extra',stroke(tag('custDash','',tag('prstDash'))),'prstDash');
  bad([240],'line-dash-clash',stroke(tag('prstDash')+tag('custDash')),'custDash');
  for(const [id,name,set]of [[241,'cap','LineCap'],[243,'algn','PenAlignment'],[244,'cmpd','CompoundLine']]){
    cycle([id,245],'line-'+name,ln+'@'+name,v=>stroke('',attr(name,v)),set,'ln');
  }
  cycle([242,245],'line-width',ln+'@w',v=>stroke('',attr('w',v)),['0','20116800'],'ln',
    {unit:'emu',invalid:['-1','20116801','5cm'],guards:['-1','20116801','5cm']});
  bad([245],'line-inverted',stroke(tag('tailEnd')+tag('headEnd')),'headEnd');
  const customExt=tag('ext',' uri="urn:local:check"','<d:keep xmlns:d="urn:local:check" seq="1"/><p:keep xmlns:p="urn:local:other" seq="2"/>');
  const ext=extension(customExt+tag('ext',' uri="urn:local:empty"'));
  const complete=v=>tag('xfrm')+preset('rect')+paint(rgb('812022'))+
    stroke(tag('noFill')+tag('prstDash')+tag('round')+tag('headEnd')+tag('tailEnd')+extension(''),attr('w',v))+
    tag('effectLst')+tag('scene3d','',tag('camera',' prst="perspectiveFront"')+tag('lightRig',' rig="flood" dir="b"'))+
    tag('sp3d')+ext;
  const uri=shapeRoot+'.extLst[0].ext[0]@uri';
  change([24,62,63,245,247],'shape-complete',ln+'@w','20000','25000',complete,
    {readings:[{key:uri,expected:'urn:local:check',readOnly:true},
      {key:shapeRoot+'.extLst[0].ext[1]@uri',expected:'urn:local:empty',readOnly:true}],
      forbidden:[update(uri,'urn:local:check','urn:other')]});
  bad([24,62,63],'shape-ext-missing-uri',extension(tag('ext')),'ext');
  bad([62,63],'shape-ext-wrong-child',extension(tag('noFill')),'noFill');
  bad([63,247],'shape-ext-duplicate',ext+ext,'extLst');
  bad([247],'shape-wrong-order',stroke()+preset('line'),'prstGeom');
  return cases;
}
