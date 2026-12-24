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
import assert from 'node:assert/strict';
import {suite,tag,attr} from './drawing-text-cases.mjs';
import {rgb,paint} from './drawing-color-cases.mjs';

const root='theme',core=root+'.themeElements[0]',colors=core+'.clrScheme[0]',fonts=core+'.fontScheme[0]';
const matrix=core+'.fmtScheme[0]',defaults=root+'.objectDefaults[0]',extras=root+'.extraClrSchemeLst[0]';
const user=root+'.custClrLst[0]';
const keys=['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
const slots=['bg1','tx1','bg2','tx2',...keys.slice(4)];
const ext=tag('extLst','',tag('ext',' uri="urn:local:data"','<x:info xmlns:x="urn:local:data" mark="a"/>'));
const palette=(attrs=' name="Autumn"',omit='',value='E08A52',tail='')=>tag('clrScheme',attrs,keys.filter(k=>k!==omit)
  .map((k,i)=>tag(k,'',rgb(k==='accent1'?value:'2334'+String(i).padStart(2,'0')))).join('')+tail);
const face=(script,typeface)=>tag('font',attr('script',script)+attr('typeface',typeface));
const family=(group,tail='',omit='')=>tag(group+'Font','',['latin','ea','cs'].filter(k=>k!==omit)
  .map(k=>tag(k,attr('typeface',k==='latin'?'Aptos':''))).join('')+tail);
const typefaces=(a=family('major'),b=family('minor'),attrs=' name="Western"',tail='')=>tag('fontScheme',attrs,a+b+tail);
const style=(effect=tag('effectLst'))=>tag('effectStyle','',effect);
const shape=(value='accent4')=>paint(tag('schemeClr',attr('val',value)));
const parts=['fillStyleLst','lnStyleLst','effectStyleLst','bgFillStyleLst'];
const fill=tag('fillStyleLst','',shape().repeat(3)),lines=tag('lnStyleLst','',tag('ln').repeat(3));
const effects=tag('effectStyleLst','',style().repeat(3)),bg=tag('bgFillStyleLst','',shape().repeat(3));
const format=(list=[fill,lines,effects,bg],attrs=' name="Ink"')=>tag('fmtScheme',attrs,list.join(''));
const main=(p=palette(),f=typefaces(),m=format(),tail='')=>tag('themeElements','',p+f+m+tail);
const definitions=(node='')=>tag('objectDefaults','',node);
const def=(type,append='',omit='')=>tag(type,'',['spPr','bodyPr','lstStyle'].filter(k=>k!==omit).map(k=>tag(k)).join('')+append);
const references=['lnRef','fillRef','effectRef','fontRef'];
const refs=(key,idx,skip='',body='')=>tag('style','',references.filter(k=>k!==skip)
  .map(k=>tag(k,attr('idx',key===k?idx:k==='fontRef'?'major':'1'),key===k?body:'')).join(''));
const remap=(key,value,tail='')=>tag('clrMap',slots.map((k,i)=>attr(k,key===k?value:keys[i])).join(''),tail);
const extra=(scheme=palette(),mapping='')=>tag('extraClrScheme','',scheme+mapping);
const schemes=content=>tag('extraClrSchemeLst','',content);
const custom=(name,color)=>tag('custClr',attr('name',name),color);
const samples=content=>tag('custClrLst','',content);
const hue='AABBCC';
export function drawingThemeCases(options){
  const ns=options.family==='strict'?'http://purl.oclc.org/ooxml/drawingml/main':'http://schemas.openxmlformats.org/drawingml/2006/main';
  const whole=(items=main(),attr=' name="Current"')=>tag('theme',' xmlns:a="'+ns+'"'+attr,items);
  const {cases,add,change,bad,cycle}=suite(options,x=>x);
  if(options.family==='transitional'){
    const source=options.originalTheme;
    assert.ok(source.startsWith("<?xml version='1.0' encoding='UTF-8' standalone='yes'?>"));
    assert.equal(source.split('4F81BD').length,2);
    assert.ok(source.includes('<a:accent1>')&&source.includes('<a:srgbClr val="4F81BD"/>'));
    change([11,23,259,262],'theme-source',colors+'.accent1[0].srgbClr[0]@val','4F81BD','1C6699',
      v=>v==='4F81BD'?source:source.replace('4F81BD',v));
  }
  cycle([259,262],'theme-label',root+'@name',v=>whole(main(),attr('name',v)),['Day','暮色'],'theme',
    {initial:'',invalid:[],guards:['\u0001']});
  bad([259,262],'theme-empty',whole(''),'theme');
  bad([259,262],'theme-wrong-host',whole(main()+tag('theme')),'theme');
  bad([259,262],'theme-wrong-namespace',whole(main()+ '<t:custClrLst xmlns:t="urn:unrelated"/>'),'custClrLst');
  change([11,23,259],'theme-scheme',colors+'@name','Autumn','Dusk',
    v=>whole(main(palette(attr('name',v),'','A55E41',ext))));
  bad([11,23],'theme-no-name',whole(main(palette(''))),'clrScheme');
  for(const [index,key]of keys.entries())bad([11],'theme-missing-'+key,whole(main(palette(undefined,key))),keys[index+1]??'clrScheme');
  const bodyFace=(group,body)=>whole(main(palette(),group==='major'?typefaces(body):typefaces(family('major'),body)));
  for(const group of ['major','minor']){
    const field=fonts+'.'+group+'Font[0]';
    const extraWide=face('Grek','Greek');
    change([13,15,17],'theme-face-'+group,field+'.font[1]@typeface','SimSun','Noto Serif',
      v=>bodyFace(group,family(group,extraWide+face('Hans',v)+ext)));
    for(const [k,content]of [['script',face(undefined,'Wide')],['typeface',face('Jpan',undefined)]])
      bad([13,15],'theme-face-'+group+'-missing-'+k,bodyFace(group,family(group,content)),'font');
    for(const [key,problem]of [['latin','ea'],['ea','cs'],['cs',group+'Font']])
      bad([15],'theme-'+group+'-missing-'+key,bodyFace(group,family(group,'',key)),problem);
  }
  change([17,23],'theme-typefaces',fonts+'@name','Western','CJK',v=>whole(main(palette(),
    typefaces(family('major'),family('minor'),attr('name',v),ext))));
  bad([17],'theme-no-font-name',whole(main(palette(),typefaces(undefined,undefined,''))),'fontScheme');
  bad([17],'theme-no-major',whole(main(palette(),typefaces(''))),'minorFont');
  bad([17],'theme-no-minor',whole(main(palette(),typefaces(undefined,''))),'fontScheme');
  const inMatrix=(index,content)=>whole(main(palette(),typefaces(),format([fill,lines,effects,bg].map((p,i)=>index===i?content:p))));
  const richFx=v=>style(tag('effectDag','',tag('blur',attr('rad',v)))+
    tag('scene3d','',tag('camera',' prst="perspectiveFront"')+tag('lightRig',' rig="soft" dir="tl"'))+tag('sp3d'));
  change([16,20], 'theme-rich-effect',matrix+'.effectStyleLst[0].effectStyle[1].effectDag[0].blur[0]@rad','2000','24000',
    v=>inMatrix(2,tag('effectStyleLst','',style()+richFx(v)+style()+style())));
  bad([16,20],'theme-no-effect',inMatrix(2,tag('effectStyleLst','',style()+style('')+style())),'effectStyle');
  bad([16],'theme-both-effects',inMatrix(2,tag('effectStyleLst','',style()+style(tag('effectLst')+tag('effectDag'))+style())),'effectDag');
  change([19,22],'theme-matrix-line',matrix+'.lnStyleLst[0].ln[1]@w','8000','12000',
    v=>inMatrix(1,tag('lnStyleLst','',tag('ln')+tag('ln',attr('w',v))+tag('ln')+tag('ln'))));
  for(const [id,index]of [[18,0],[21,3]]){
    const node=parts[index];
    change([id,22],'theme-matrix-'+node,matrix+'.'+node+'[0].solidFill[1].schemeClr[0]@val','accent5','accent6',
      v=>inMatrix(index,tag(node,'',shape()+tag('gradFill')+shape(v)+tag('noFill'))));
  }
  for(const [i,node]of parts.entries()){
    bad([i+18],'theme-matrix-two-'+node,inMatrix(i,tag(node,'',[shape(),tag('ln'),style(),shape()][i].repeat(2))),node);
    bad([22],'theme-matrix-absent-'+node,inMatrix(i,''),parts[i+1]??'fmtScheme');
  }
  cycle([22,23],'theme-matrix',matrix+'@name',v=>whole(main(palette(),typefaces(),format(undefined,attr('name',v)),ext)),
    ['Light','Dark'],'fmtScheme',{initial:'',invalid:[]});
  bad([23],'theme-no-colors',whole(main('')),'fontScheme');
  bad([23],'theme-no-fonts',whole(main(palette(),'')),'fmtScheme');
  bad([23],'theme-no-matrix',whole(main(palette(),typefaces(),'')),'themeElements');

  const shapeStyle=node=>whole(main()+definitions(def('spDef',node)));
  for(const [i,key]of references.entries()){
    const font=key==='fontRef',reject=font?['other']:['-1','4294967296'];
    cycle(font?[9,250,251]:[8,249,251],'theme-ref-'+key,defaults+'.spDef[0].style[0].'+key+'[0]@idx',
      v=>shapeStyle(refs(key,v,'',rgb(hue))),font?'FontCollectionIndex':['0','1','4294967295'],key,
      {required:true,invalid:reject,guards:reject});
    bad([251],'theme-absent-'+key,shapeStyle(refs('','',key)),references[i+1]??'style');
    bad([font?250:249],'theme-two-colors-'+key,shapeStyle(refs(key,font?'major':'1','',rgb(hue)+rgb('001100'))),'srgbClr');
  }
  add([253],'theme-no-definitions',whole(main()+definitions()));
  for(const node of ['spDef','lnDef','txDef']){
    const wrapped=content=>whole(main()+definitions(content));
    change([252,253],'theme-definition-'+node,defaults+'.'+node+'[0].style[0].fontRef[0]@idx','minor','major',
      v=>wrapped(def(node,refs('fontRef',v)+ext)));
    for(const [key,next]of [['spPr','bodyPr'],['bodyPr','lstStyle'],['lstStyle',node]]){
      bad([252],'theme-'+node+'-omit-'+key,wrapped(def(node,'',key)),next);
    }
    bad([253],'theme-'+node+'-repeat',wrapped(def(node)+def(node)),node);
  }
  bad([253],'theme-defaults-order',whole(main()+definitions(def('lnDef')+def('spDef'))),'spDef');
  const variants=map=>whole(main()+schemes(extra()+extra(palette(undefined,'','252522'),map)));
  const mapKey=extras+'.extraClrScheme[1].clrMap[0]';
  cycle([10,255,257,258],'theme-map',mapKey+'@tx1',v=>variants(remap('tx1',v,ext)),'ColorSchemeIndex','clrMap',
    {required:true,guards:['other']});
  for(const k of slots)if(k!=='tx1'){
    change([255],'theme-map-'+k,mapKey+'@'+k,'dk1','lt2',v=>variants(remap(k,v)));
    bad([255],'theme-map-omit-'+k,variants(remap(k,undefined)),'clrMap');
  }
  bad([257,258],'theme-no-palette',whole(main()+schemes(extra('',remap()))),'clrMap');
  bad([258],'theme-wrong-palette',whole(main()+schemes(palette())),'clrScheme');
  add([258],'theme-no-extra',whole(main()+schemes('')));
  const swatches=v=>whole(main()+samples(custom('Amber',rgb(hue))+custom(v,rgb('4433CC'))));
  cycle([12,14],'theme-swatch',user+'.custClr[1]@name',swatches,['Marine','Lake'],'custClr',
    {initial:'',invalid:[]});
  bad([12,14],'theme-no-swatch',whole(main()+samples(custom('Sky',''))),'custClr');
  bad([12],'theme-swatch-dual',whole(main()+samples(custom('Sky',rgb(hue)+rgb('FFFFFF')))),'srgbClr');
  bad([14],'theme-swatch-foreign',whole(main()+samples(rgb(hue))),'srgbClr');
  add([14],'theme-swatches-empty',whole(main()+samples('')));
  const full=v=>whole(main()+definitions(def('spDef')+def('lnDef')+def('txDef')+ext)+
    schemes(extra(palette(),remap()))+samples(custom('Sky',rgb(v)))+ext);
  change([14,253,257,258,259,262],'theme-full',user+'.custClr[0].srgbClr[0]@val','439BCC','A19BC8',full);
  bad([259],'theme-order',whole(main()+samples('')+definitions()),'objectDefaults');
  return cases.map(test=>({...test,theme:true}));
}

export function drawingOverrideCases(options){
  const ns=options.family==='strict'?'http://purl.oclc.org/ooxml/drawingml/main':'http://schemas.openxmlformats.org/drawingml/2006/main';
  const {cases,add,bad,change}=suite(options,content=>tag('themeOverride',' xmlns:a="'+ns+'"',content));
  const color='themeOverride.clrScheme[0].accent1[0].srgbClr[0]@val';
  add([260,263],'override-empty','');
  change([260,263],'override-color',color,'677889','FF7700',v=>palette(undefined,'',v),
    {guards:['#CCDD11','BAD','NOPE00']});
  change([260,263],'override-font','themeOverride.fontScheme[0].majorFont[0].latin[0]@typeface','Aptos','Noto',
    v=>typefaces().replace('Aptos',v));
  change([260,263],'override-matrix','themeOverride.fmtScheme[0]@name','Ink','Sun',
    v=>format(undefined,attr('name',v)));
  change([260,263],'override-complete',color,'24BB22','BB8822',v=>palette(undefined,'',v)+typefaces()+format());
  for(const [name,node]of [['clrScheme',palette()],['fontScheme',typefaces()],['fmtScheme',format()]]){
    bad([260,263],'override-dual-'+name,node+node,name);
  }
  bad([260],'override-order',typefaces()+palette(),'clrScheme');
  bad([263],'override-foreign','<f:fontScheme xmlns:f="urn:unrelated"/>','fontScheme');
  bad([263],'override-wrong-host',tag('themeOverride'),'themeOverride');
  return cases.map(test=>({...test,override:true}));
}
