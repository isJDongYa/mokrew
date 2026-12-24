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
import {tag,attr} from './drawing-text-cases.mjs';
import {shapeCases,shapeRoot,rgb} from './drawing-color-cases.mjs';
const scene=shapeRoot+'.scene3d[0]',cam=scene+'.camera[0]',lamp=scene+'.lightRig[0]',obj=shapeRoot+'.sp3d[0]';
const camera=(keys=' prst="perspectiveFront"',body='')=>tag('camera',keys,body);
const light=(keys=' rig="legacyFlat1" dir="tl"',body='')=>tag('lightRig',keys,body);
const setup=(first=camera(),second=light(),backdrop='')=>tag('scene3d','',first+second+backdrop);
const extrusion=(keys='',body='')=>tag('sp3d',keys,body);
const extension=tag('extLst','','<a:ext uri="urn:local:shape"><d:keep xmlns:d="urn:local:d" val="98"/></a:ext>');
const degrees='degree/60000';
export function drawingSceneCases(options) {
  const {cases,change,cycle,bad}=shapeCases(options);
  cycle([124,126,130],'lens-type',cam+'@prst',v=>setup(camera(attr('prst',v))),'PresetCameraType','camera',
    {required:true,guards:['other']});
  cycle([125,126],'lens-field',cam+'@fov',v=>setup(camera(' prst="perspectiveFront"'+attr('fov',v))),
    ['0','5400000','10800000'],'camera',{invalid:['-1','10800001'],guards:['-1','10800001'],unit:degrees});
  cycle([126],'lens-zoom',cam+'@zoom',v=>setup(camera(' prst="perspectiveFront"'+attr('zoom',v))),
    ['0%','400.25%'],'camera',{initial:'100%',unit:'percent',invalid:['-1%']});
  for(const [id,key,type]of [[127,'dir','LightRigDirection'],[128,'rig','LightRigType']]){
    cycle([id,129,130],'rig-'+key,lamp+'@'+key,v=>setup(camera(),light((key==='dir'?' rig="soft"':' dir="t"')+attr(key,v))),
      type,'lightRig',{required:true,guards:['other']});
  }
  for(const [name,track,id]of [['camera',cam,126],['lightRig',lamp,129]]){
    const both=node=>name==='camera'?setup(camera(undefined,node)):setup(camera(),light(undefined,node));
    for(const key of ['lat','lon','rev']){
      const spin=v=>tag('rot',['lat','lon','rev'].map(k=>attr(k,k===key?v:'90000')).join(''));
      cycle([69,id],'sphere-'+name+'-'+key,track+'.rot[0]@'+key,v=>both(spin(v)),['0','21599999'],'rot',
        {invalid:['-1','21600000'],required:true,unit:degrees});
      if(key==='lat')bad([id],name+'-spin-repeated',both(spin('1')+spin('2')),'rot');
    }
  }
  const point=(node,key,value)=>tag(node,['x','y','z'].map(axis=>{
    const field=(node==='anchor'?'':'d')+axis;
    return attr(field,key===field?value:node==='up'&&axis==='y'||node==='norm'&&axis==='z'?'100000':'0');
  }).join(''));
  const nodes=['anchor','norm','up'];
  const back=(node,tagValue,hasExtension=false)=>tag('backdrop','',nodes.map(n=>node===n?tagValue:point(n)).join('')+(hasExtension?extension:''));
  for(const node of nodes){
    const id=node==='anchor'?67:68;
    for(const axis of ['x','y','z']){
      const key=(node==='anchor'?'':'d')+axis;
      cycle([id,131,130],'backdrop-'+node+'-'+key,scene+'.backdrop[0].'+node+'[0]@'+key,
        v=>setup(camera(),light(),back(node,point(node,key,v),node==='anchor')),['-2mm','72000'],node,
        {required:true,invalid:['1em'],unit:v=>v.endsWith('mm')?'mm':'emu'});
    }
    bad([131],'backdrop-missing-'+node,setup(camera(),light(),back(node,'')),node==='anchor'?'norm':node==='norm'?'up':'backdrop');
  }
  bad([130],'scene-no-camera',setup('',light()),'lightRig');
  bad([130],'scene-no-lamp',setup(camera(),''),'scene3d');
  bad([130],'scene-inverted',setup(light(),camera()),'lightRig');
  const withBackdrop=setup(camera(),light(),back()) .replace('</a:scene3d>',()=>extension+'</a:scene3d>');
  change([130],'scene-with-extension',cam+'@prst','perspectiveFront','isometricTopUp',
    v=>withBackdrop.replace('perspectiveFront',v));
  for(const end of ['bevelT','bevelB']){
    for(const key of ['prst','w','h']){
      const preset=key==='prst';
      cycle(preset?[132,133,135]:[133,135],end+'-'+key,obj+'.'+end+'[0]@'+key,
        v=>extrusion('',tag(end,attr(key,v))),preset?'BevelPresetType':['0','27273042316900'],end,
        {initial:preset?'circle':'76200',unit:preset?undefined:'emu',invalid:preset?['missing']:['-1','27273042316901']});
    }
  }
  cycle([134,135],'surface-material',obj+'@prstMaterial',v=>extrusion(attr('prstMaterial',v)),'PresetMaterialType',
    'sp3d',{initial:'warmMatte',guards:['other']});
  for(const key of ['z','extrusionH','contourW']){
    cycle([135],'surface-'+key,obj+'@'+key,v=>extrusion(attr(key,v)),
      [key==='z'?'-27273042329600':'0','27273042316900'],'sp3d',
      {initial:'0',unit:'emu',invalid:[key==='z'?'-27273042329601':'-1','27273042316901']});
  }
  const complete=v=>tag('bevelT')+tag('bevelB')+tag('extrusionClr','',rgb('FFCC00'))+tag('contourClr','',rgb(v))+extension;
  change([135],'surface-with-extension',obj+'.contourClr[0].srgbClr[0]@val','FFA500','000001',
    v=>setup()+extrusion('',complete(v)));
  bad([135],'surface-order',extrusion('',tag('bevelB')+tag('bevelT')),'bevelT');
  bad([135],'surface-repeat',extrusion('',tag('bevelB')+tag('bevelB')),'bevelB');
  return cases;
}
