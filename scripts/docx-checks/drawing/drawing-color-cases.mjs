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
import {suite,tag,attr,update} from './drawing-text-cases.mjs';

export const shapeRoot='chartSpace.chart[0].title[0].spPr[0]';
export const shapeCases=options=>suite(options,body=>options.xml.replace('</c:title>',()=>'<c:spPr>'+body+'</c:spPr></c:title>'));
export const rgb=(v,node='')=>tag('srgbClr',attr('val',v),node);
export const paint=node=>tag('solidFill','',node);
export const transformKey=(parent,node)=>parent+'.'+node+'[0]';
const drawing=shapeRoot,solid=drawing+'.solidFill[0]';
const shell=(child='')=>paint(rgb('A5b9D7',child));
const colorPath=solid+'.srgbClr[0]';
const degrees='degree/60000',percent='percent';
export function drawingColorCases(options){
  const {cases,add,bad,change,cycle,edit}=shapeCases(options);
  const strict=options.family==='strict';
  const off=(x,y)=>tag('off',attr('x',x)+attr('y',y)),extent=(x,y)=>tag('ext',attr('cx',x)+attr('cy',y));
  const transform=(properties='',body='')=>tag('xfrm',properties,body);
  const geometry=drawing+'.xfrm[0]';
  const size=['0','27273042316900'],out=['-1','27273042316901','2cm'];
  for(const side of ['x','y']){
    cycle([45,65],'offset-'+side,geometry+'.off[0]@'+side,
      v=>transform('',side==='x'?off(v,'0'):off('0',v)),['-27273042329600','1.5mm','27273042316900'],'off',
      {required:true,invalid:['-27273042329601','27273042316901','1em'],unit:v=>v.endsWith('mm')?'mm':'emu'});
    cycle([29,46,65],'extent-'+side,geometry+'.ext[0]@c'+side,
      v=>transform('',off('0','0')+(side==='x'?extent(v,'1'):extent('1',v))),size,'ext',
      {required:true,invalid:out,guards:out,unit:'emu'});
  }
  for(const k of ['rot','flipH','flipV']){
    const rot=k==='rot';
    cycle([65],'transform-'+k,geometry+'@'+k,v=>transform(attr(k,v)),
      rot?['-60000','60000']:['true','false'],'xfrm',{initial:rot?'0':'false',unit:rot?degrees:undefined});
  }
  bad([65],'transform-order',transform('',extent('1','1')+off('2','3')),'off');
  const shadow=v=>tag('effectLst','',tag('outerShdw',attr('kx',v),rgb('765432')));
  cycle([33],'skew-x',drawing+'.effectLst[0].outerShdw[0]@kx',shadow,['-5399999','0','5399999'],'outerShdw',
    {invalid:['-5400000','5400000'],guards:['-5400000','5400000'],unit:degrees});

  const filter=(node,v)=>tag(node,attr('val',v));
  const all=[];
  for(const [id,node,next] of [[47,'comp','inv'],[48,'inv','comp'],[49,'gray','inv'],[50,'gamma','invGamma'],[51,'invGamma','gamma']]){
    const key=k=>colorPath+'.'+k+'[0]@mode';
    edit([id,52],'transform-'+node,shell(tag(node)),shell(tag(next)),[update(key(node),node,next,{afterKey:key(next)})],{guards:['missing']});
    bad([id,52],'transform-'+node+'-attr',shell(filter(node,'1')),node);
    bad([id,52],'transform-'+node+'-child',shell(tag(node,'',tag('tint',' val="42%"'))),node);
    all.push(tag(node));
  }
  const pctFields=['sat','lum','red','green','blue'].flatMap(s=>[s,s+'Off',s+'Mod']);
  for(const [ids,nodes,values,out,unit] of [
    [[32],['hueOff'],['-2147483648','2147483647'],['-2147483649','2147483648'],degrees],
    [[34,35],['hue'],['0','21599999'],['-1','21600000'],degrees],
    [[37],pctFields,['-0.125%','250%'],['bad%'],percent],
    [[38,39],['alphaMod','hueMod'],['0%','300.125%'],['-0.1%'],percent],
    [[40,41],['alphaOff'],['-100%','0.25%','100%'],['-101%','101%','0.001%'],percent],
    [[42,43],['tint','shade','alpha'],['0%','33.33%','100%'],['-1%','101%','0.001%'],percent],
  ])for(const node of nodes){
    const invalid=strict&&unit===percent?[...out,'12345']:out;
    cycle([...ids,52],'transform-'+node,colorPath+'.'+node+'[0]@val',v=>shell(filter(node,v)),values,node,
      {required:true,invalid,unit,guards:node===nodes[0]?invalid:undefined});
    all.push(filter(node,values[0]));
  }
  if(!strict)for(const [id,node,min,max,under,over]of [
    [356,'alphaMod','0','2147483647','-1','2147483648'],
    [357,'alphaOff','-100000','100000','-100001','100001'],
    [358,'alpha','0','100000','-1','100001'],
  ]){
    cycle([id,id===356?38:id===357?40:42,52],'thousandth-'+node,colorPath+'.'+node+'[0]@val',v=>shell(filter(node,v)),
      [min,'15001',max],node,{invalid:[under,over,'1.5'],guards:[under,over],unit:'thousandth-percent'});
  }
  const chain=v=>shell(all.join('')+filter('sat',v));
  change([52,54],'repeat-saturation',colorPath+'.sat[1]@val','45%','60%',chain,
    {readings:[{key:colorPath+'.sat[0]@val',expected:'-0.125%',unit:percent}]});
  bad([52,54],'transform-unrecognised',shell(tag('rotate')),'rotate');

  for(const [id,node,names] of [[53,'scrgbClr',['r','g','b']],[55,'hslClr',['hue','sat','lum']]]){
    for(const key of names){
      const hue=key==='hue';
      const make=v=>paint(tag(node,names.map(k=>attr(k,k===key?v:k==='hue'?'100':'20%')).join(''),tag('gamma')));
      cycle([id,72,164],'color-'+node+'-'+key,solid+'.'+node+'[0]@'+key,make,hue?['0','21599999']:['-25%','0.3%','250%'],node,
        {required:true,invalid:hue?['-1','21600000']:['1.5em'],unit:hue?degrees:percent});
    }
  }
  for(const [ids,node,values] of [
    [[54],'srgbClr',['000000','00Ff12','ffffff']],
    [[56,57],'sysClr','SystemColorVal'],[[58,59],'schemeClr','SchemeColorVal'],[[60,61],'prstClr','PresetColorVal'],
  ]){
    const invalid=node==='srgbClr'?['1ff','FF000000','ZZYYjj']:['missing'];
    cycle([...ids,72,164],'color-'+node,solid+'.'+node+'[0]@val',v=>paint(tag(node,attr('val',v),tag('gray'))),
      values,node,{required:true,invalid,guards:invalid});
  }
  cycle([57],'fallback-rgb',solid+'.sysClr[0]@lastClr',v=>paint(tag('sysClr',' val="window"'+attr('lastClr',v))),
    ['Ff0001','ABCDEF'],'sysClr',{invalid:['12345','00000g']});
  add([164],'solid-empty',paint(''));
  bad([72,164],'solid-extra',paint(rgb('FF0000')+tag('schemeClr',' val="tx1"')),'schemeClr');
  const extrusion=node=>tag('sp3d','',tag('extrusionClr','',node));
  change([73],'extrusion-rgb',drawing+'.sp3d[0].extrusionClr[0].srgbClr[0]@val','123456','123457',v=>extrusion(rgb(v)));
  bad([73],'extrusion-missing',extrusion(''),'extrusionClr');
  bad([73],'extrusion-extra',extrusion(rgb('000000')+rgb('FFAA00')),'srgbClr');
  const attrs=suite(options,s=>options.xml.replace('</c:title>',()=>'<c:spPr'+s+'/></c:title>'));
  attrs.cycle([75],'black-white',drawing+'@bwMode',v=>attr('bwMode',v),'BlackWhiteMode','spPr',{guards:['unknown']});
  return [...cases,...attrs.cases];
}
