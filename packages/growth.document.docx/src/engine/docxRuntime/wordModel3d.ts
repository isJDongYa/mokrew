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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {internalDocxTarget} from './opc/internalTarget.js';
import type {NativeElement as Node} from './ast/wordNodes.js';
import {modelNamespaces} from './ast/wordMarkup.js';

export const modelNamespace:string=modelNamespaces[0];
const relationship='http://schemas.microsoft.com/office/2017/06/relationships/model3d';
const [,animation,embedded]=modelNamespaces;
type Relation={type:string;target:string;targetMode?:string};
type Package={hasPart(path:string):boolean;readBuffer(path:string):Uint8Array|null|undefined;partTypes?:ReadonlyMap<string,string>};
const elements=(n?:Node)=>n?.children.filter((c):c is Node=>c.kind==='element')??[];
const is=(n:Node,uri:string,key:string)=>n.name.namespaceUri===uri && n.name.localName===key;
const attrs=(n:Node,...keys:string[])=>n.attributes.every(a=>a.name.namespaceUri===ns.xmlns ||
  !a.name.namespaceUri && keys.includes(a.name.localName)) && !n.children.some(c=>c.kind==='text' && c.value.trim());
const attr=(n:Node|undefined,key:string):string|undefined=>getOoxmlAttribute(n,'',key);
function one(n:Node|undefined,key:string,uri=modelNamespace){
  const nodes=elements(n).filter(node=>is(node,uri,key));
  return nodes.length===1?nodes[0]:undefined;
}
function unsigned(s?:string){
  return s && /^\+?\d+$/u.test(s) && +s<=4294967295?Number(s):undefined;
}
function enabled(value:string|undefined){
  if (value===undefined || value==='true' || value==='1') return true;
  if (value==='false' || value==='0') return false;
  return undefined;
}

function timing(node:Node,uri:string,drawing:string){
  const duration=/^\d+(?:\.\d+)?(?:h|min|s|ms|µs|ns)?$/u;
  const name=attr(node,'name')??'',length=attr(node,'length'),offset=attr(node,'offset')??'0';
  const count=attr(node,'count')==='indefinite'?'indefinite':unsigned(attr(node,'count')??'1');
  const auto=enabled(attr(node,'auto'));
  const [list,...others]=elements(node);
  if (!attrs(node,'name','length','offset','count','auto') || !length || !duration.test(length) || !duration.test(offset) ||
      count===undefined || auto===undefined || others.length || list && (!is(list,uri,'extLst') ||
        elements(list).some(n=>!is(n,drawing,'ext') || !attr(n,'uri')))) return;
  return {name,length,offset,count,auto,extensions:elements(list).length};
}

function extension(model:Node,drawing:string,uri:string,key:string){
  const parent=one(model,'extLst');
  if (!parent) return;
  const matches=elements(parent).filter(ext=>is(ext,drawing,'ext') && elements(ext).some(item=>is(item,uri,key)));
  const node=matches[0],id=attr(node,'uri');
  const [value,...rest]=elements(node);
  if (!node || !value || !id || rest.length || matches.length!==1 || !attrs(node,'uri') ||
      elements(parent).filter(e=>attr(e,'uri')===id).length!==1) return;
  return {parent,node,value,id};
}

// The global animation property is independently removable. The similarly
// named child of embedAnim is in a different namespace and is mandatory.
export function modelTiming(model:Node,drawing:string){
  if (!scene(model,drawing)) return;
  const found=extension(model,drawing,animation,'animPr');
  const data=found && timing(found.value,animation,drawing);
  if (!found || !data) return;
  return {parent:found.parent,node:found.node,extension:{kind:'animPr' as const,uri:found.id,...data}};
}

type Json=Record<string,unknown>;
const record=(value:unknown):value is Json=>!!value && typeof value==='object' && !isList(value);
const array=(value:unknown):unknown[]=>isList(value)?value:[];
const at=(list:unknown[],i:unknown)=>{
  const result=typeof i==='number' && Number.isInteger(i) && i>=0 ? list[i] : undefined;
  return record(result)?result:undefined;
};

// Index only the local GLB animation directory. An animation id refers to
// its original slot, even if a different slot contains invalid references.
function modelClips(bytes:Uint8Array) {
  if (bytes.byteLength<20) return;
  const view=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
  const get=(offset:number)=>view.getUint32(offset,true);
  const size=get(12);
  if (get(0)!==0x46546c67 || get(4)!==2 || get(8)!==bytes.length || get(16)!==0x4e4f534a ||
      size%4 || size>bytes.length-20) return;
  let bin=0;
  for (let i=20+size; i<bytes.length;){
    if (bytes.length-i<8) return;
    const length=get(i);
    if (length%4 || length>bytes.length-i-8) return;
    if (get(i+4)===0x004e4942) {
      if(i!==20+size) return;
      bin=length;
    }
    i+=8+length;
  }
  let model: Json;
  try {
    const decoded:unknown=JSON.parse(new TextDecoder('utf-8',{fatal:true}).decode(bytes.subarray(20,20+size)));
    if (!record(decoded)) return;
    model=decoded;
  } catch {return}
  if(!record(model.asset)||model.asset.version!=='2.0' || model.animations!==undefined && !isList(model.animations))return;
  const buffer=at(array(model.buffers),0);
  const local=buffer && buffer.uri===undefined && typeof buffer.byteLength==='number' && Number.isSafeInteger(buffer.byteLength)
    && buffer.byteLength>0 && bin>=buffer.byteLength && bin-buffer.byteLength<4 ? buffer.byteLength:0;
  const refs=array(model.accessors),views=array(model.bufferViews);
  function accessor(i:unknown,type:string){
    const ref=at(refs,i);
    const storage=at(views,ref?.bufferView);
    if(!ref || !storage || storage.buffer!==0 || ref.type!==type || ref.componentType!==5126) return;
    const start=storage.byteOffset??0,offset=ref.byteOffset??0;
    const length=storage.byteLength,count=ref.count;
    const stride=type==='VEC3'?12:type==='VEC4'?16:4;
    if (typeof start!=='number' || typeof offset!=='number' || typeof length!=='number' || typeof count!=='number' ||
        ![start,offset,length,count].every(v=>Number.isSafeInteger(v)&&v>=0) || (start+offset)%4 || !count ||
        start+length>local || offset+count*stride>length || storage.byteStride!==undefined) return;
    return count;
  }
  const nodes=array(model.nodes);
  return array(model.animations).map(clip=>{
    if (!record(clip)) return;
    const channels=array(clip.channels);
    if (!channels.length || !channels.every(c=>{
      if (!record(c) || !record(c.target) || !at(nodes,c.target.node))return false;
      const sample=at(array(clip.samplers),c.sampler);
      if(!sample || sample.interpolation!==undefined && (typeof sample.interpolation!=='string' ||
          !['LINEAR','STEP','CUBICSPLINE'].includes(sample.interpolation))) return false;
      const path=c.target.path;
      if(path!=='rotation' && path!=='translation' && path!=='scale')return false;
      const times=accessor(sample.input,'SCALAR');
      return !!times && accessor(sample.output,path==='rotation'?'VEC4':'VEC3')===times*(sample.interpolation==='CUBICSPLINE'?3:1);
    })) return;
    return {channels:channels.length,...(typeof clip.name==='string'?{name:clip.name}:{})};
  });
}

function triple(node:Node|undefined,keys:string[]){
  if (!node) return;
  const xyz=keys.map(key=>attr(node,key));
  if (xyz.every(v=>v && /^[+-]?\d+$/u.test(v) && Number.isSafeInteger(+v))) return xyz.map(Number);
  return undefined;
}
function scene(model:Node,drawing:string){
  const camera=one(model,'camera'),transform=one(model,'trans');
  const from=triple(one(camera,'pos'),['x','y','z']);
  const up=triple(one(camera,'up'),['dx','dy','dz']);
  const lookAt=triple(one(camera,'lookAt'),['x','y','z']);
  const field=unsigned(attr(one(camera,'perspective'),'fov'));
  const parallel=one(camera,'orthographic');
  const viewport=one(model,'objViewport');
  if (!one(model,'spPr') || !transform || !from || !up || !lookAt ||
      !!parallel===(field!==undefined) || field!==undefined && field>10800000 ||
      !!viewport===!!one(model,'winViewport')) return;
  const lights=elements(model).filter(n=>n.name.namespaceUri===modelNamespace &&
    ['ambientLight','dirLight','ptLight','spotLight','unkLight'].includes(n.name.localName)).map(node=>{
    const level=one(node,'illuminance')??one(node,'intensity');
    const color=one(one(node,'clr'),'srgbClr',drawing);
    const position=triple(one(node,'pos'),['x','y','z']),target=triple(one(node,'lookAt'),['x','y','z']);
    return {kind:node.name.localName,enabled:enabled(attr(node,'enabled')),
      ...optionalField('rgb',color && attr(color,'val')),...(level?{amount:[attr(level,'n'),attr(level,'d')]}:{}),
      ...(position?{position}:{}),...(target?{target}:{}),...optionalField('angularRadius',attr(node,'angularRad'))};
  });
  return {camera:{from,up,lookAt,...(parallel?{projection:'orthographic'}:{projection:'perspective',fieldOfView:field})},
    viewport:viewport?{mode:'object',size:attr(viewport,'viewportSz')}:{mode:'window'},lights};
}

export function readModel(placement:Node|undefined,pkg:Package,relationships:ReadonlyMap<string,Relation>){
  if(!placement) return;
  const strict=placement.name.namespaceUri===ns.strictWordprocessingDrawing;
  if (!strict && placement.name.namespaceUri!==ns.wordprocessingDrawing)return;
  const drawing=strict?ns.strictDrawingml:ns.drawingml;
  const rel=strict?ns.strictRelationshipAttributes:ns.relationshipAttributes;
  const graphic=one(placement,'graphic',drawing),data=one(graphic,'graphicData',drawing);
  const model=one(data,'model3d');
  if (!model || attr(data,'uri')!==modelNamespace || elements(data).length!==1) return;
  const description=scene(model,drawing);
  if (!description) return;
  const embeddedId=getOoxmlAttribute(model,rel,'embed'),linkId=getOoxmlAttribute(model,rel,'link');
  const source=embeddedId && relationships.get(embeddedId);
  const path=source && source.type===relationship ? internalDocxTarget(source):undefined;
  const mimeType=path && pkg.partTypes?.get(path);
  const bytes=path && mimeType==='model/gltf-binary' && pkg.hasPart(path) && pkg.readBuffer(path);
  const clips=bytes?modelClips(bytes):undefined;
  const status=clips?'embedded':bytes?'invalid-model':!embeddedId&&linkId?'linked':'missing-model';
  const match=(animId:number)=>{
    const clip=clips?.[animId];
    return {animId,...(clip?{clip}:{}),status:clip?'matched':!clips?status:animId>=clips.length?'unknown-index':'invalid-channel'};
  };
  const still=extension(model,drawing,embedded,'posterFrame')?.value;
  const poster=unsigned(attr(still,'animId')),frame=unsigned(attr(still,'frame')??'0');
  const posterFrame=still && poster!==undefined && frame!==undefined && frame<=100000 && attrs(still,'animId','frame') && !elements(still).length
    ? {...match(poster),frame}:undefined;
  const motion=extension(model,drawing,embedded,'embedAnim')?.value;
  const playback=one(motion,'animPr',embedded);
  const index=unsigned(attr(motion,'animId'));
  const properties=playback && timing(playback,embedded,drawing);
  const embeddedAnimation=motion && properties && index!==undefined && attrs(motion,'animId') && elements(motion)[0]===playback &&
    elements(motion).length===(one(motion,'extLst',embedded)?2:1)?{...match(index),properties}:undefined;
  const raster=one(model,'raster'),blip=one(raster,'blip');
  const info={...description,source:{status,animationCount:clips?.length,...(embeddedId?{relationshipId:embeddedId}:{}),
    ...(linkId?{linkedRelationshipId:linkId}:{}),...(path?{partPath:path,...optionalField('mimeType',mimeType)}:{})},
    ...(raster?{raster:{renderer:attr(raster,'rName'),version:attr(raster,'rVer'),relationshipId:getOoxmlAttribute(blip,rel,'embed')}}:{}),
    ...(posterFrame?{posterFrame}:{}),...(embeddedAnimation?{embeddedAnimation}:{})};
  return {blip,info};
}
