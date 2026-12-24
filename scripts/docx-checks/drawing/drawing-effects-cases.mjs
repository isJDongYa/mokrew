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
import {shapeRoot as root,shapeCases,rgb,paint} from './drawing-color-cases.mjs';

const filter=root+'.effectDag[0]',list=root+'.effectLst[0]',grad=root+'.gradFill[0]',image=root+'.blipFill[0]',blip=image+'.blip[0]';
const effects=(nodes='',attrs='')=>tag('effectDag',attrs,nodes);
const effectList=nodes=>tag('effectLst','',nodes);
const gradient=(nodes,attrs)=>tag('gradFill',attrs,nodes);
const stop=(percent,color)=>tag('gs',attr('pos',percent),color);
const stops=(middle='')=>tag('gsLst','',stop('0%',rgb('FF0000'))+middle+stop('100%',rgb('0000FF')));
const bitmap=(nodes,attrs='')=>tag('blipFill',attrs,nodes);
const photo=(chip='',filters='',refs=' r:embed="bullet"')=>tag('blip',refs+chip,filters);
const sample=rgb('805620'),other=tag('schemeClr',' val="accent4"');
const colorPair=tag('clrFrom','',sample)+tag('clrTo','',other);
const reference=v=>tag('effect',attr('ref',v));
const from=tag('cont',' name="Low"',tag('blur',' rad="720"'));
const to=tag('cont',' name="High"',tag('blur',' rad="1440"'));
const branches=[
  ['alphaBiLevel',' thresh="50%"'],['alphaCeiling'],['alphaFloor'],['alphaInv','',sample],
  ['alphaMod','',tag('cont','',tag('blur'))],['alphaModFix'],['alphaRepl',' a="5%"'],['biLevel',' thresh="20%"'],
  ['blur'],['clrChange','',colorPair],['clrRepl','',other],['duotone','',sample+other],
  ['fillOverlay',' blend="screen"',paint(sample)],['grayscl'],['hsl'],['lum'],['tint'],
];
const blipStack=branches.map(args=>tag(...args)).join('');
const extras=[['alphaOutset'],['blend',' blend="darken"',tag('cont')],['fill','',tag('noFill')],['glow','',sample],
  ['innerShdw','',sample],['outerShdw','',sample],['prstShdw',' prst="shdw1"',other],
  ['reflection'],['relOff'],['softEdge',' rad="180"'],['xfrm']];
const tree=from+reference('Low')+blipStack+extras.map(args=>tag(...args)).join('');
const positive=['0','27273042316900'],position=['-72000','72000'],degree=['0','21599999'];
const skew=['-5399999','5399999'],pct=['-25%','225%'],fixed=['-100%','100%'],alpha=['0%','75.25%','100%'];
const bool=['true','false'],u='degree/60000';
const rad=['rad',positive,'0','emu',['-1','27273042316901']],dist=['dist',positive,'0','emu',['-1']];
const blur=['blurRad',positive,'0','emu',['-1']],dir=['dir',degree,'0',u,['-1','21600000']];
const hue=['hue',degree,'0',u,['-1','21600000']],scales=['sx','sy'].map(k=>[k,pct,'100%','percent']);
const skews=['kx','ky'].map(k=>[k,skew,'0',u,['-5400000','5400000']]);
const align=[...scales,...skews,['algn','RectAlignment','b'],['rotWithShape',bool,'true']];
const adjustments=names=>names.map(k=>[k,fixed,'0%','percent',['-101%','101%']]);
const points=(names,initial)=>names.map(k=>[k,alpha,initial,'percent',['-1%','101%']]);
export function drawingEffectCases(options){
  const {cases,add,bad,cycle,edit,change}=shapeCases(options);
  const asset={asset:true};
  for(const [id,node,content,controls]of [
    [138,'alphaBiLevel','',points(['thresh'])],[142,'alphaModFix','',[['amt',['0%','200%'],'100%','percent',['-1%']]]],
    [143,'alphaOutset','',[['rad',position,'0','emu',['1em']]]],[144,'alphaRepl','',points(['a'])],
    [145,'biLevel','',points(['thresh'])],[146,'blur','',[rad,['grow',bool,'true']]],
    [147,'clrChange',colorPair,[['useA',bool,'true']]],[150,'glow',sample,[rad]],
    [152,'hsl','',[hue,...adjustments(['sat','lum'])]],[153,'innerShdw',sample,[blur,dist,dir]],
    [154,'lum','',adjustments(['bright','contrast'])],[155,'outerShdw',sample,[blur,dist,dir,...align]],
    [157,'prstShdw',other,[['prst','PresetShadowVal'],dist,dir]],
    [158,'reflection','',[blur,...points(['stA','endPos'],'100%'),...points(['endA','stPos'],'0%'),
      dist,dir,['fadeDir',degree,'5400000',u,['-1']],...align]],
    [159,'relOff','',[['tx',pct,'0%','percent'],['ty',pct,'0%','percent']]],
    [160,'softEdge','',[['rad',positive,undefined,'emu',['-1']]]],[161,'tint','',[hue,...adjustments(['amt'])]],
    [162,'xfrm','',[...scales,...skews,['tx',position,'0','emu'],['ty',position,'0','emu']]],
  ]){
    for(const [k,values,initial,unit,invalid] of controls){
      const ids=[id,188];
      if(k==='prst')ids.push(156);
      if(k==='algn')ids.push(71);
      const make=v=>effects(tag(node,(id===157&&k!=='prst'?' prst="shdw1"':'')+attr(k,v),content));
      cycle(ids,'fx-'+node+'-'+k,filter+'.'+node+'[0]@'+k,make,values,node,
        {initial,unit,invalid,required:initial===undefined,guards:k===controls[0][0]?invalid??['missing']:undefined});
    }
  }
  for (const [id,node,next] of [[139,'alphaCeiling','alphaFloor'],[140,'alphaFloor','alphaCeiling'],[151,'grayscl','biLevel']]){
    const key=k=>filter+'.'+k+'[0]@mode';
    const gray=id===151;
    edit([id,188],'fx-'+node,effects(tag(node)),effects(tag(next,gray?' thresh="50%"':'')),
      [update(key(node),node,next,gray?{removed:true}:{afterKey:key(next)})]);
    bad([id,188],'fx-'+node+'-attr',effects(tag(node,' val="1"')),node);
    bad([id,188],'fx-'+node+'-child',effects(tag(node,'',sample)),node);
  }
  for(const [id,node]of [[141,'alphaInv'],[148,'clrRepl'],[149,'duotone']]){
    const children=v=>(id===149?other:'')+rgb(v);
    change([id,188],'fx-'+node,filter+'.'+node+'[0].srgbClr[0]@val','002244','EEFFAA',v=>effects(tag(node,'',children(v))));
    bad([id,188],'fx-'+node+'-many',effects(tag(node,'',children('111111')+sample)),'srgbClr');
    if(id===141)add([141],'fx-invert-empty',effects(tag(node)));
    else bad([id],'fx-'+node+'-few',effects(tag(node,'',id===149?sample:'')),node);
  }
  for(const [id,node]of [[150,'glow'],[153,'innerShdw'],[155,'outerShdw'],[157,'prstShdw']])
    bad([id],'fx-'+node+'-no-color',effects(tag(node,id===157?' prst="shdw1"':'')),node);
  bad([147],'fx-no-to',effects(tag('clrChange','',tag('clrFrom','',sample))),'clrChange');
  bad([147],'fx-inverted',effects(tag('clrChange','',tag('clrTo','',sample)+tag('clrFrom','',other))),'clrTo');
  const color=filter+'.fill[0].solidFill[0].srgbClr[0]@val';
  change([184,188],'fx-fill',color,'111111','999999',v=>effects(tag('fill','',paint(rgb(v)))));
  bad([184],'fx-no-fill',effects(tag('fill')),'fill');
  bad([184],'fx-double-fill',effects(tag('fill','',paint(sample)+tag('noFill'))),'noFill');
  for(const [id,node,content]of [[186,'fillOverlay',paint(other)],[192,'blend',tag('cont','',tag('blur'))]]){
    cycle([id,185,188],'fx-'+node,filter+'.'+node+'[0]@blend',v=>effects(tag(node,attr('blend',v),content)),
      'BlendMode',node,{required:true,guards:['missing']});
    bad([id],'fx-'+node+'-no-content',effects(tag(node,' blend="mult"')),node);
    bad([id],'fx-'+node+'-two',effects(tag(node,' blend="over"',content+content)),node==='blend'?'cont':'solidFill');
  }
  cycle([191,188],'fx-modulate',filter+'.alphaMod[0].cont[0]@type',
    v=>effects(tag('alphaMod','',tag('cont',attr('type',v)))),'EffectContainerType','cont',{initial:'sib'});
  bad([191],'fx-modulate-empty',effects(tag('alphaMod')),'alphaMod');
  bad([191],'fx-modulate-repeat',effects(tag('alphaMod','',tag('cont')+tag('cont'))),'cont');
  cycle([189,190,194],'fx-container',filter+'@type',v=>effects('',attr('type',v)),'EffectContainerType','effectDag',{initial:'sib'});
  const rewire=v=>effects(from+to+reference(v),' name="Layers"'),refKey=filter+'.effect[0]@ref';
  change([187,188,190],'fx-switch-target',refKey,'Low','High',rewire,{guards:['Unknown','Layers']});
  bad([187],'fx-no-ref',rewire(undefined),'effect');
  for(const [name,body]of [['duplicate',from+to+to+reference('Low')],['forward',from+reference('Low')+to],
    ['recursive',from+tag('cont',' name="High"',reference('Low'))+reference('Low')]]){
    add([187],'fx-ref-'+name,effects(body),{forbidden:[update(refKey,'Low','High')]});
  }
  change([188,190,194],'fx-full-stack',filter+'.blur[0]@rad','0','2160',
    v=>effects(tree.replace('<a:blur/><a:clrChange>',()=>tag('blur',attr('rad',v))+'<a:clrChange>'),' name="Main"'));
  bad([188,190],'fx-unknown-type',effects(tag('nonexistent')),'nonexistent');
  const compiled=v=>effectList(tag('blur')+tag('fillOverlay',' blend="over"',paint(other))+tag('glow','',sample)
    +tag('innerShdw','',sample)+tag('outerShdw','',other)+tag('prstShdw',' prst="shdw2"',sample)
    +tag('reflection')+tag('softEdge',attr('rad',v)));
  change([193,194],'fx-list',list+'.softEdge[0]@rad','30000','50000',compiled);
  bad([193],'fx-list-order',effectList(tag('reflection')+tag('blur')),'blur');
  bad([193],'fx-list-repeat',effectList(tag('blur')+tag('blur')),'blur');
  bad([194],'fx-list-and-dag',compiled('1')+effects(),'effectDag');
  for (const [id,node,next]of [[163,'noFill','solidFill'],[181,'grpFill','noFill']]){
    edit([id,182],'fill-'+node,tag(node),next==='solidFill'?paint(tag('schemeClr',' val="tx1"')):tag(next),
      [update(root+'.'+node+'[0]@mode',node,next,{removed:true})]);
    bad([id,182],'fill-'+node+'-attr',tag(node,' val="1"'),node);
    bad([id,182],'fill-'+node+'-child',tag(node,'',sample),node);
  }
  change([182],'fill-solid',root+'.solidFill[0].srgbClr[0]@val','FAFAFA','2E2E2E',v=>paint(rgb(v)));
  bad([182],'fill-dual',paint(sample)+tag('grpFill'),'grpFill');
  cycle([165,168,172],'gradient-angle',grad+'.lin[0]@ang',v=>gradient(tag('lin',attr('ang',v))),
    degree,'lin',{unit:u,invalid:['-1','21600000']});
  cycle([165,168],'gradient-scaled',grad+'.lin[0]@scaled',v=>gradient(tag('lin',attr('scaled',v))),bool,'lin');
  cycle([166,167,168,172],'gradient-mode',grad+'.path[0]@path',v=>gradient(tag('path',attr('path',v))),
    'PathShadeType','path',{guards:['missing']});
  for(const key of ['l','t','r','b']){
    cycle([70,167],'gradient-rect-'+key,grad+'.path[0].fillToRect[0]@'+key,
      v=>gradient(tag('path',' path="circle"',tag('fillToRect',attr(key,v)))),pct,'fillToRect',{initial:'0%',unit:'percent'});
  }
  bad([167],'gradient-rect-repeat',gradient(tag('path','',tag('fillToRect')+tag('fillToRect'))),'fillToRect');
  bad([168],'gradient-dual',gradient(tag('lin')+tag('path')),'path');
  cycle([169,172,182],'gradient-flip',grad+'@flip',v=>gradient(stops()+tag('path')+tag('tileRect'),attr('flip',v)),
    'TileFlipMode','gradFill',{initial:'none'});
  cycle([172],'gradient-rotate',grad+'@rotWithShape',v=>gradient('',attr('rotWithShape',v)),bool,'gradFill');
  cycle([170,171,172],'gradient-middle',grad+'.gsLst[0].gs[1]@pos',v=>gradient(stops(stop(v,other))),alpha,'gs',
    {required:true,invalid:['-1%','101%'],unit:'percent'});
  bad([170],'gradient-no-color',gradient(stops(stop('60%',''))),'gs');
  bad([170],'gradient-two-colors',gradient(stops(stop('60%',sample+other))),'schemeClr');
  bad([171],'gradient-one-stop',gradient(tag('gsLst','',stop('100%',other))),'gsLst');
  bad([172],'gradient-order',gradient(tag('tileRect')+stops()),'gsLst');
  const fg=tag('fgClr','',sample),bg=tag('bgClr','',other);
  cycle([179,180,182],'pattern-preset',root+'.pattFill[0]@prst',v=>tag('pattFill',attr('prst',v),fg+bg),
    'PresetPatternVal','pattFill',{guards:['missing']});
  bad([180],'pattern-order',tag('pattFill','',bg+fg),'fgClr');
  add([180],'pattern-empty',tag('pattFill'));
  for(const [key,v,unit]of [['tx',position,'emu'],['ty',position,'emu'],['sx',pct,'percent'],['sy',pct,'percent'],
    ['algn','RectAlignment'],['flip','TileFlipMode']]){
    cycle([173,175],'image-tile-'+key,image+'.tile[0]@'+key,
      value=>bitmap(photo()+tag('tile',attr(key,value))),v,'tile',{initial:key==='flip'?'none':undefined,unit,...asset});
  }
  cycle([174,175,178],'image-stretch',image+'.stretch[0].fillRect[0]@l',
    v=>bitmap(photo()+tag('srcRect')+tag('stretch','',tag('fillRect',attr('l',v)))),pct,'fillRect',
    {unit:'percent',initial:'0%',...asset});
  bad([174],'image-repeat-rect',bitmap(tag('stretch','',tag('fillRect')+tag('fillRect'))),'fillRect');
  bad([175],'image-dual',bitmap(photo()+tag('tile')+tag('stretch')),'stretch',asset);
  cycle([176,177,178,182,196],'image-compression',blip+'@cstate',v=>bitmap(photo(attr('cstate',v))),
    'BlipCompression','blip',{initial:'none',guards:['missing'],...asset});
  cycle([178],'image-dots',image+'@dpi',v=>bitmap(photo(),attr('dpi',v)),['0','4294967295'],'blipFill',
    {invalid:['-1','4294967296'],...asset});
  cycle([178],'image-spin',image+'@rotWithShape',v=>bitmap(photo(),attr('rotWithShape',v)),bool,'blipFill',asset);
  const ext=tag('extLst','',tag('ext',' uri="urn:local:stamp"'));
  const all=v=>bitmap(photo('',blipStack.replace('<a:blur/><a:clrChange>',()=>tag('blur',attr('rad',v))+'<a:clrChange>')+ext));
  change([177,196],'image-stack',blip+'.blur[0]@rad','720','2200',all,asset);
  bad([177,196],'image-disallowed',bitmap(photo('',tag('glow','',sample))),'glow',asset);
  bad([177],'image-stack-order',bitmap(photo('',ext+tag('blur'))),'blur',asset);
  bad([196],'image-misplaced',photo(),'blip',asset);
  bad([196],'image-other-namespace',bitmap('<c:blip r:embed="bullet"/>'),'blip',asset);
  const blob=k=>blip+'@r:'+k;
  for(const field of ['embed','link','absent']){
    const refs=field==='absent'?'':' r:'+field+'="bullet"';
    change([76,177],'image-id-'+field,blip+'@cstate','print','screen',
      v=>bitmap(photo(attr('cstate',v),'',refs)),{...asset,
        readings:['embed','link'].map(k=>({key:blob(k),expected:k===field?'bullet':'',readOnly:true,defaulted:k!==field})),
        forbidden:['embed','link'].map(k=>update(blob(k),k===field?'bullet':'','absent'))});
  }
  for(const name of ['embed','link'])bad([76,177],'image-unqualified-'+name,bitmap(photo('','',' '+name+'="bullet"')),'blip',asset);
  return cases;
}
