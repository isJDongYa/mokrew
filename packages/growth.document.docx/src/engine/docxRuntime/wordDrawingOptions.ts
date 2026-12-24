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
import { shape, text } from '@mokrew/contracts/response-checks';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { NativeElement as Element } from './ast/wordNodes.js';
import { docxSharedValue } from './ast/sharedValues.js';
import { drawingTypes, drawingKeywords, type DrawingField } from './wordDrawingTypes.js';

const min=-2147483648, max=2147483647;
type Limits = readonly [number,number,string?];
const limits = new Map<string,Limits>([
  ['Angle',[min,max,'degree/60000']], ['FixedAngle',[-5399999,5399999,'degree/60000']],
  ['PositiveFixedAngle',[0,21599999,'degree/60000']], ['FOVAngle',[0,10800000,'degree/60000']],
  ['LineWidth',[0,20116800,'emu']],['byte',[-128,127]],['int',[min,max]],['unsignedInt',[0,4294967295]],
  ['Coordinate',[-27273042329600,27273042316900,'emu']],['Coordinate32',[min,max,'emu']],
  ['PositiveCoordinate',[0,27273042316900,'emu']],['PositiveCoordinate32',[0,max,'emu']],
  ['TextColumnCount',[1,16]],['TextBulletStartAtNum',[1,32767]],['TextIndentLevelType',[0,8]],
  ['TextPoint',[-400000,400000,'pt/100']],['TextNonNegativePoint',[0,400000,'pt/100']],
  ['TextFontSize',[100,400000,'pt/100']],['TextSpacingPoint',[0,158400,'pt/100']],
  ['TextIndent',[-51206400,51206400,'emu']],['TextMargin',[0,51206400,'emu']],
]);
const percentBounds = new Map<string,Limits>([
  ['Percentage',[min,max]],['PositivePercentage',[0,max]],['FixedPercentage',[-100000,100000]],
  ['PositiveFixedPercentage',[0,100000]],['TextFontScalePercentOrPercentString',[1000,100000]],
  ['TextSpacingPercentOrPercentString',[0,13200000]],
]);
const integer=(s:string,limits:Limits | undefined)=>!!limits&&/^[+-]?\d+$/u.test(s)&&Number(s)>=limits[0]&&Number(s)<=limits[1];
const measure=/^-?\d+(?:\.\d+)?(cm|mm|pt|pc|pi|in)$/u;
function typedValue(type:string,raw:string,strict:boolean) {
  const value=raw.trim();
  const set=drawingKeywords.get(type);
  if (set) {
    if (type==='PitchFamily') return integer(value,[-128,127]) && [...set].some(n=>Number(n)===Number(value));
    return set.has(value);
  }
  const range=limits.get(type);
  if (range) {
    if (['Coordinate','Coordinate32','TextPoint'].includes(type) && measure.test(raw)) return true;
    return integer(value,range);
  }
  const bound=percentBounds.get(type);
  if (bound) {
    if (!strict && integer(value,bound)) return true;
    return docxSharedValue(['PositivePercentage','FixedPercentage','PositiveFixedPercentage'].includes(type)?type:'Percentage',raw,strict);
  }
  switch (type) {
    case 'unsignedShort':return integer(value,[0,65535]);
    case 'StyleMatrixColumnIndex':case 'DrawingElementId':return integer(value,[0,4294967295]);
    case 'long':return /^[+-]?\d{1,19}$/u.test(value)&&BigInt(value)>=-9223372036854775808n&&BigInt(value)<=9223372036854775807n;
    case 'token':case 'GeomGuideFormula':case 'GeomGuideName':return true;
    case 'AdjCoordinate':case 'AdjAngle':
      if (/^[+-]?\d+$/u.test(value)) return integer(value,limits.get(type==='AdjAngle'?'Angle':'Coordinate'));
      return type==='AdjCoordinate' && measure.test(value) || value.length>0;
    case 'TextBulletSizePercent': return /^0*(?:2[5-9]|[3-9]\d|[1-3]\d\d|400)%$/u.test(raw);
    case 'ST_OnOff':case 'ST_Panose':case 'ST_HexColorRGB':case 'ST_Guid':return docxSharedValue(type.slice(3),raw,strict);
    case 'boolean': return ['1','0','true','false'].includes(value);
    case 'string':case 'ST_Lang':case 'TextTypeface':return true;
    default:return false;
  }
}
function unit(type:string,value:string) {
  if (percentBounds.has(type)||type==='TextBulletSizePercent') return value.endsWith('%')?'percent':'thousandth-percent';
  if (type==='AdjCoordinate'||type==='AdjAngle') {
    if (measure.test(value))return measure.exec(value)?.[1];
    if (/^[+-]?\d+$/u.test(value))return type==='AdjAngle'?'degree/60000':'emu';
    return 'guide';
  }
  const scalar=limits.get(type)?.[2];
  return scalar ? measure.exec(value)?.[1]??scalar : undefined;
}

// A marker represents a choice, not an arbitrary node name. Only empty,
// unadorned branches have a lossless, deterministic replacement here.
type Replacement = (node:Element)=>Element;
function token(model:Element,name:string,attrs:Record<string,string>={},children:Element[]=[]):Element {
  return {kind:'element',name:ooxmlName(model.name.prefix,name,model.name.namespaceUri),
    attributes:Object.entries(attrs).map(([key,value])=>({name:ooxmlName('',key,''),value})),children};
}
const markers=new Map<string,Record<string,Replacement>>([
  ['bevel',{round:n=>token(n,'round'),miter:n=>token(n,'miter')}],
  ['round',{bevel:n=>token(n,'bevel'),miter:n=>token(n,'miter')}],
  ['comp',{inv:n=>token(n,'inv')}],['inv',{comp:n=>token(n,'comp')}],
  ['gray',{inv:n=>token(n,'inv')}],['gamma',{invGamma:n=>token(n,'invGamma')}],
  ['invGamma',{gamma:n=>token(n,'gamma')}],
  ['alphaCeiling',{alphaFloor:n=>token(n,'alphaFloor')}],['alphaFloor',{alphaCeiling:n=>token(n,'alphaCeiling')}],
  ['grayscl',{biLevel:n=>token(n,'biLevel',{thresh:'50%'})}],
  ['noFill',{solidFill:n=>token(n,'solidFill',{},[token(n,'schemeClr',{val:'tx1'})])}],
  ['grpFill',{noFill:n=>token(n,'noFill')}],
  ['noAutofit',{spAutoFit:n=>token(n,'spAutoFit'),normAutofit:n=>token(n,'normAutofit')}],
  ['spAutoFit',{noAutofit:n=>token(n,'noAutofit'),normAutofit:n=>token(n,'normAutofit')}],
  ['buClrTx',{buClr:n=>token(n,'buClr',{},[token(n,'schemeClr',{val:'tx1'})])}],
  ['buSzTx',{buSzPct:n=>token(n,'buSzPct',{val:'100%'})}],
  ['buFontTx',{buFont:n=>token(n,'buFont',{typeface:'+mn-lt'})}],
  ['buNone',{buChar:n=>token(n,'buChar',{char:'•'})}],
  ['uLnTx',{uLn:n=>token(n,'uLn')}],
  ['uFillTx',{uFill:n=>token(n,'uFill',{},[token(n,'noFill')])}],
]);

type Target = {root:Element; type:string; key:string};
type Binding = {node:Element; key:string; attribute:string; field:DrawingField; raw?:string;
  geometry?:Element; container?:Element};
export type DrawingOption = {
  key:string; type:string; value?:string; unit?:string; defaulted?:boolean; issue?:string;
  readOnly?:boolean; alternatives?:string[];
};
// Only a single, unambiguous subpath can safely expose an open/closed
// toggle. Multiple moves or nodes carrying extension data must survive.
function closure(node:Element) {
  const names:string[]=[];
  let close:Element|undefined;
  for (const child of node.children) {
    if (child.kind==='text'&&!child.value.trim())continue;
    if (child.kind!=='element'||child.name.namespaceUri!==node.name.namespaceUri||close)return;
    const name=child.name.localName;
    if (name==='close') {
      if (child.attributes.length||child.children.length)return;
      close=child;
    }else names.push(name);
  }
  if(names.length<2||names[0]!=='moveTo'||!names.slice(1).every(n=>['lnTo','arcTo','quadBezTo','cubicBezTo'].includes(n)))return;
  return {close};
}

const builtinGuides=new Set(('l t r b w h hc vc ss ls cd2 cd4 cd8 3cd4 3cd8 5cd8 7cd8 '+
  'hd2 hd3 hd4 hd5 hd6 hd8 hd10 hd12 hd32 wd2 wd3 wd4 wd5 wd6 wd8 wd10 wd12 wd32 ssd2 ssd4 ssd6 ssd8 ssd16 ssd32').split(' '));
function hasGuide(geometry:Element|undefined,name:string,adjustment:boolean) {
  if(!geometry||!name.trim())return false;
  let matches=0;
  for (const list of geometry.children) {
    if(list.kind!=='element'||list.name.namespaceUri!==geometry.name.namespaceUri)continue;
    if(list.name.localName!=='avLst'&&(adjustment||list.name.localName!=='gdLst'))continue;
    for(const guide of list.children)
      if(guide.kind==='element'&&guide.name.namespaceUri===geometry.name.namespaceUri&&guide.name.localName==='gd'
        &&getOoxmlAttribute(guide,'','name')===name)matches++;
  }
  return matches===1||(!matches&&!adjustment&&builtinGuides.has(name));
}

// Repoint only to a uniquely named, already defined sibling with no
// outgoing references of its own. Never create a new edge into a cycle.
function effectTarget(container:Element,ref:Element,value:string) {
  if(!value.trim()||value!==value.trim()||value===getOoxmlAttribute(container,'','name'))return false;
  let seen=false,found=false;
  for(const item of container.children) {
    if(item===ref)seen=true;
    if(item.kind!=='element'||item.name.namespaceUri!==container.name.namespaceUri||item.name.localName!=='cont')continue;
    if(getOoxmlAttribute(item,'','name')!==value)continue;
    if(seen||found)return false;
    found=true;
    const pending=[item];
    while(pending.length) {
      const parent=pending.pop();
      if (!parent) break;
      for(const child of parent.children){
        if(child.kind!=='element')continue;
        if(child.name.namespaceUri!==container.name.namespaceUri||['effect','cont'].includes(child.name.localName))return false;
        pending.push(child);
      }
    }
  }
  return found;
}

// These models own WordprocessingDrawing children. The property payloads
// below those children switch back to DrawingML.
const wordContainers=new Set(['WPCanvas','WPGroup','WordShape','WPFrame','WPNonVisual','WPPart','WPTextBox','WPContinuation']);
function collect(targets:Target[],namespace:string,inspect=false) {
  const fields:Binding[]=[];
  function visit(node:Element,type:string,key:string,depth:number,geometry?:Element,parent?:Element) {
    if (depth>64) return;
    const model=drawingTypes.get(type);
    if(inspect){
      const leaf=type==='Header'||type==='RunText'||type==='TableStyleId';
      const text=leaf?node.children.map(c=>c.kind==='text'?c.value:'').join(''):node.name.localName;
      fields.push({node,key,attribute:'',field:[type==='TableStyleId'?'ST_Guid':'string',undefined,true],raw:text});
      if(type==='EmbeddedWAVAudioFile'||type==='Hyperlink'||type==='WPPart'){
        const uri=namespace===ns.strictDrawingml?ns.strictRelationshipAttributes:ns.relationshipAttributes;
        const required=type!=='Hyperlink';
        const name=type==='EmbeddedWAVAudioFile'?'embed':'id';
        const raw=getOoxmlAttribute(node,uri,name);
        if(required||raw!==undefined)
          fields.push({node,key:key+'@r:'+name,attribute:'r:'+name,field:['token',null,true],...optionalField('raw', raw)});
      }
    }
    if (type==='CustomGeometry2D')geometry=node;
    // Relationship IDs are addresses in the owning part. Expose the two
    // distinct blob slots, but never retarget them through a formatting edit.
    if (type==='Blip') {
      const uri=namespace===ns.strictDrawingml?ns.strictRelationshipAttributes:ns.relationshipAttributes;
      for (const name of ['embed','link']) {
        const attribute='r:'+name,raw=getOoxmlAttribute(node,uri,name);
        fields.push({node,key:key+'@'+attribute,attribute,field:['token','',true],...optionalField('raw', raw)});
      }
    }
    if (type==='Path2D') {
      const state=closure(node);
      if(state)fields.push({node,key:key+'@closure',attribute:'',field:['pathClosure'],raw:state.close?'closed':'open'});
    }
    if (!inspect && markers.has(node.name.localName) && !node.attributes.length && !node.children.length) {
      fields.push({node,key:key+'@mode',attribute:'',field:['choice'],raw:node.name.localName});
    }
    if (model?.attributes) for (const [attribute,field] of Object.entries(model.attributes)){
      const raw=getOoxmlAttribute(node,'',attribute);
      if (raw===undefined && field[1]===undefined)continue;
      const container=type==='EffectReference'&&attribute==='ref'&&parent&&raw&&effectTarget(parent,node,raw)?parent:undefined;
      fields.push({node,attribute,key:key+'@'+attribute,field:container?['token',null]:field,...optionalField('raw', raw),...optionalField('geometry', geometry),...optionalField('container', container)});
    }
    if (!model?.children) return;
    const seen=new Map<string,number>();
    for(const child of node.children) {
      if (child.kind!=='element')continue;
      const name=child.name.localName;
      if (inspect && wordContainers.has(type) && name!=='graphic') {
        const family=namespace===ns.strictDrawingml;
        const expected=name==='pic'?(family?ns.strictPicture:ns.picture):(family?ns.strictWordprocessingDrawing:ns.wordprocessingDrawing);
        if (child.name.namespaceUri!==expected)continue;
      } else if (child.name.namespaceUri!==(type.startsWith('WordPicture')?node.name.namespaceUri:namespace))continue;
      if (!Object.hasOwn(model.children,name)) continue;
      if(type==='GraphicalObjectData'&&name==='tbl'&&getOoxmlAttribute(node,'','uri')!==namespace.replace(/main$/u,'table'))continue;
      const ordinal=seen.get(name)??0;
      seen.set(name,ordinal+1);
      const childType = model.children[name];
      if (!childType) continue;
      visit(child,childType,key+'.'+name+'['+ordinal+']',depth+1,geometry,node);
    }
  }
  for (const {root,type,key}of targets)visit(root,type,key,0);
  return fields;
}

function project(binding:Binding,strict:boolean):DrawingOption {
  const {key,field,raw}=binding;
  const [type,initial,readOnly]=field;
  const value=raw??initial??undefined;
  if (type==='pathClosure') return {key,type,...optionalField('value', value),alternatives:['open','closed']};
  if (type==='choice') return {key,type,...optionalField('value', value),alternatives:Object.keys(value === undefined ? {} : markers.get(value) ?? {})};
  const issue=value===undefined?'missing':typedValue(type,value,strict)?undefined:'invalid';
  const measure=value!==undefined&&!issue?unit(type,value):undefined;
  return {key,type,...optionalField('value', value),...(readOnly?{readOnly:true}:{}),...(measure?{unit:measure}:{}),
    ...(raw===undefined&&initial!=null?{defaulted:true}:{}),...(issue?{issue}:{})};
}

type Change={key:string; expected:string; value:string};
function apply(targets:Target[],namespace:string,changes:Change[]) {
  if(!isList(changes)||!changes.length||changes.length>256)throw new TypeError('Specify 1–256 drawing properties');
  const fields=collect(targets,namespace);
  const map=new Map<string,Binding|undefined>();
  for(const b of fields)map.set(b.key,map.has(b.key)?undefined:b);
  const strict=namespace===ns.strictDrawingml;
  const operations=changes.map(change=>{
    const item=map.get(change?.key);
    if (!item || item.field[2])throw new Error('Unknown, ambiguous or repeated drawing property');
    map.delete(item.key);
    const {key,node,attribute,field:[type]}=item;
    const current=project(item,strict);
    if (current.issue || current.value!==change.expected)throw new Error('Stale or invalid drawing property '+key);
    const value=change.value;
    if(typeof value!=='string'||value.length>4096||/[\u0000-\u001f\ufffe\uffff]/u.test(value))
      throw new Error('Invalid drawing property value');
    if(type==='pathClosure'){
      const state=closure(node);
      if(!state||!['open','closed'].includes(value))throw new Error('Invalid path closure');
      return ()=>{
        if(value==='open'&&state.close)node.children.splice(node.children.indexOf(state.close),1);
        if(value==='closed'&&!state.close)node.children.push(token(node,'close'));
      };
    }
    if(item.container&&!effectTarget(item.container,node,value))throw new Error('Unknown or ambiguous effect target');
    if(type==='GeomGuideName'&&!hasGuide(item.geometry,value,true)
      ||(type==='AdjCoordinate'||type==='AdjAngle')&&unit(type,value)==='guide'&&!hasGuide(item.geometry,value,false))
      throw new Error('Unknown or ambiguous geometry guide');
    if(type==='choice') {
      const variants=markers.get(node.name.localName);
      const replace = variants && Object.hasOwn(variants,value) && variants[value];
      if (!replace) throw new Error('Unsupported drawing choice');
      const next=replace(node);
      return ()=>{node.name=next.name;node.attributes=next.attributes;node.children=next.children};
    }
    // Transitional ST_TextBulletSize allows decimal thousandths, but the
    // concrete a:buSzPct/@val declaration accepts whole percentages only.
    let next=value;
    if (!strict && type==='TextBulletSizePercent' && integer(value,[25000,400000]) && Number(value)%1000===0)
      next=String(Number(value)/1000)+'%';
    if (!typedValue(type,next,strict)) throw new Error('Out-of-domain drawing property '+key);
    return ()=>{if(next!==current.value)setOoxmlAttribute(node,ooxmlName('',attribute,''),next)};
  });
  for(const run of operations)run();
}

function chartFields(root:Element) {
  const chart=root.name.namespaceUri;
  const drawing=chart===ns.strictChart?ns.strictDrawingml:ns.drawingml;
  const targets:Target[]=[];
  function scoped(parent:Element,key:string,tags:string[]) {
    const seen=new Map<string,number>();
    for(const child of parent.children) {
      if (child.kind!=='element' || child.name.namespaceUri!==chart) continue;
      const name=child.name.localName;
      if(!tags.includes(name))continue;
      const index=seen.get(name)??0;
      seen.set(name,index+1);
      const address=key+'.'+name+'['+index+']';
      if (name==='rich'||name==='txPr') targets.push({root:child,type:'TextBody',key:address});
      if (name==='spPr') targets.push({root:child,type:'ShapeProperties',key:address});
      if (name==='chart')scoped(child,address,['title','legend','plotArea']);
      if (name==='title')scoped(child,address,['tx','txPr','spPr']);
      if (name==='tx')scoped(child,address,['rich']);
      if (name==='legend')scoped(child,address,['txPr','spPr']);
      if (name==='plotArea')scoped(child,address,['catAx','valAx','dateAx','serAx','spPr']);
      if (['catAx','valAx','dateAx','serAx'].includes(name))scoped(child,address,['title','txPr','spPr']);
    }
  }
  scoped(root,'chartSpace',['chart','txPr','spPr']);
  return {targets,drawing};
}
export function chartDrawingOptions(root:Element) {
  const {targets,drawing}=chartFields(root);
  return collect(targets,drawing).map(item=>project(item,drawing===ns.strictDrawingml));
}
export function editChartDrawingOptions(root:Element,changes:Change[]) {
  const {targets,drawing}=chartFields(root);
  apply(targets,drawing,changes);
}

function themeHost(node:Element) {
  const name=node.name.localName;
  if(name!=='theme'&&name!=='themeOverride')throw new Error('Expected a DrawingML theme definition');
  return [{root:node,type:name==='theme'?'OfficeStyleSheet':'BaseStylesOverride',key:name}];
}
export function themeDrawingOptions(root:Element) {
  const uri=root.name.namespaceUri;
  return collect(themeHost(root),uri).map(item=>project(item,uri===ns.strictDrawingml));
}
const drawingChange = shape<Change>({ key: text, expected: text, value: text });
export function editThemeDrawingOptions(root:Element,changes:unknown) {
  if(!isList(changes))throw new TypeError('Expected an array of theme properties');
  if(!changes.every(drawingChange))throw new TypeError('Invalid theme drawing property');
  apply(themeHost(root),root.name.namespaceUri,changes);
}

// Locked canvases expose their actual DrawingML values to the reader
// without enabling single-child commands or resolving external links.
export function groupDrawingOptions(root:Element) {
  const strict=root.name.namespaceUri===ns.strictLockedCanvas||root.name.namespaceUri===ns.strictWordprocessingDrawing;
  const key=root.name.localName;
  const type=key==='wpc'?'WPCanvas':key==='wgp'?'WPGroup':key==='wsp'?'WordShape':'GvmlGroupShape';
  return inspectDrawingOptions({root,type,key},strict);
}

export function inspectDrawingOptions(target:Target,strict:boolean) {
  const namespace=strict?ns.strictDrawingml:ns.drawingml;
  return collect([target],namespace,true).map(field=>({...project(field,strict),readOnly:true as const}));
}
