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
import { optionalField, isList, itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { hasDrawingShapePreset } from '@mokrew/document/drawing/shape-geometry-core';
import type { NativeElement as Element } from './ast/wordNodes.js';
import { inspectDrawingOptions, type DrawingOption } from './wordDrawingOptions.js';
import { diagramContainers, diagramFields, diagramTokens, type DiagramField } from './wordDiagramFields.js';

export const diagramSources = [
  {part:'data', root:'dataModel', slot:'dm', relation:'diagramData'},
  {part:'layout', root:'layoutDef', slot:'lo', relation:'diagramLayout'},
  {part:'quickStyle', root:'styleDef', slot:'qs', relation:'diagramQuickStyle'},
  {part:'colors', root:'colorsDef', slot:'cs', relation:'diagramColors'},
] as const;
type Source = typeof diagramSources[number];
type Binding = {node:Element; key:string; attribute:string; rule:DiagramField; raw?:string};
type Change = {key:string; expected:string; value:string};
const strictDgm = 'http://purl.oclc.org/ooxml/drawingml/diagram';
const elements = (node?:Element) => node?.children.filter((child):child is Element=>child.kind==='element') ?? [];
const attr = (node:Element,name:string) => getOoxmlAttribute(node,'',name);
const one = (node:Element|undefined,uri:string,name:string) => {
  const nodes=elements(node).filter(el=>el.name.namespaceUri===uri && el.name.localName===name);
  return nodes.length===1 ? nodes[0] : undefined;
};

export function diagramReference(placement:Element|undefined,ref:Element,relationType:(id:string)=>string|undefined) {
  const uri=ref.name.namespaceUri;
  const strict=uri===strictDgm;
  const rel=strict ? ns.strictRelationshipAttributes : ns.relationshipAttributes;
  const a=strict ? ns.strictDrawingml : ns.drawingml;
  if (!strict && uri!==ns.diagram) return {issue:'diagram-namespace'};
  const graphic=one(one(placement,a,'graphic'),a,'graphicData');
  if (!graphic || attr(graphic,'uri')!==uri || one(graphic,uri,'relIds')!==ref || elements(ref).length)
    return {issue:'diagram-host'};
  for (const {slot,relation} of diagramSources) {
    const id=getOoxmlAttribute(ref,rel,slot);
    if (!id || relationType(id)!==rel+'/'+relation) return {issue:'diagram-relationship',slot,id};
  }
  return {rel};
}

// ParameterVal has an unrestricted string member. An unrecognized member
// remains readable, but cannot silently become an invalid typed option.
const parameters = new Map<string,string>();
for (const [slots,type] of [
  ['horzAlign','DiagramHorizontalAlignment'],['vertAlign','VerticalAlignment'],['chDir','ChildDirection'],
  ['chAlign','ChildAlignment'],['secChAlign','SecondaryChildAlignment'],['linDir','LinearDirection'],
  ['secLinDir','SecondaryLinearDirection'],['stElem','StartingElement'],['bendPt','BendPoint'],
  ['connRout','ConnectorRouting'],['begSty endSty','ArrowheadStyle'],['dim','ConnectorDimension'],
  ['rotPath','RotationPath'],['ctrShpMap','CenterShapeMapping'],['nodeHorzAlign','NodeHorizontalAlignment'],
  ['nodeVertAlign','NodeVerticalAlignment'],['fallback','FallbackDimension'],['txDir','TextDirection'],
  ['pyraAcctPos','PyramidAccentPosition'],['pyraAcctTxMar','PyramidAccentTextMargin'],['txBlDir','TextBlockDirection'],
  ['txAnchorHorz txAnchorHorzCh','TextAnchorHorizontal'],['txAnchorVert txAnchorVertCh','TextAnchorVertical'],
  ['parTxLTRAlign parTxRTLAlign shpTxLTRAlignCh shpTxRTLAlignCh','DiagramTextAlignment'],
  ['autoTxRot','AutoTextRotation'],['grDir','GrowDirection'],['flowDir','FlowDirection'],
  ['contDir','ContinueDirection'],['bkpt','Breakpoint'],['off','Offset'],['hierAlign','HierarchyAlignment'],
  ['begPts endPts','ConnectorPoint'],
] as const) for (const slot of slots.split(' ')) parameters.set(slot,type);

const integer=(v:string,low=-2147483648,high=2147483647)=>/^[+-]?\d+$/u.test(v)&&Number(v)>=low&&Number(v)<=high;
const bool=(v:string)=>['true','false','0','1'].includes(v);
const listTypes = new Map([['AxisTypes','AxisType'],['ElementTypes','ElementType'],['Booleans','boolean'],
  ['Ints','int'],['UnsignedInts','unsignedInt']]);

function valid(type:string,raw:string,strict:boolean):boolean {
  if (typeof raw!=='string' || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(raw)) return false;
  const v=raw.trim();
  const values=diagramTokens.get(type);
  if (values) return values.has(v);
  const item=listTypes.get(type);
  if (item) return !v || v.split(/\s+/u).every(token=>valid(item,token,strict));
  switch(type) {
    case 'string':case 'anyURI':return true;
    case 'boolean':return bool(v);
    case 'int':return integer(v);
    case 'unsignedInt':return integer(v,0,4294967295);
    case 'NodeCount':return integer(v,-1);
    case 'Index1':return integer(v,1,4294967295);
    case 'coordinate':return integer(v,-27273042329600,27273042316900);
    case 'double':return /^(?:NaN|-?INF|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)$/u.test(v);
    case 'PrSetCustVal':return /^-?\d+(?:\.\d+)?%$/u.test(raw) || (!strict && integer(v));
    case 'LayoutShapeType':return v==='none'||v==='conn'||hasDrawingShapePreset(v);
    case 'ModelId':return integer(v)||/^\{[0-9A-F]{8}-(?:[0-9A-F]{4}-){3}[0-9A-F]{12}\}$/u.test(v);
    case 'FunctionArgument':return valid('VariableType',v,strict);
    case 'FunctionValue':return integer(v)||bool(v)||['Direction','HierBranchStyle','AnimOneStr','AnimLvlStr','ResizeHandlesStr']
      .some(kind=>valid(kind,v,strict));
    default:return false;
  }
}

function bindings(root:Element,source:Source) {
  const all:Binding[]=[];
  const uri=root.name.namespaceUri;
  const a=uri===strictDgm ? ns.strictDrawingml : ns.drawingml;
  function visit(node:Element,tag:string,key:string,depth:number) {
    if (depth>64) return;
    const fields=diagramFields.get(tag);
    if (fields) for (const [attribute,rule] of Object.entries(fields)) {
      const raw=attr(node,attribute);
      if (raw===undefined && rule.initial===undefined && !rule.required) continue;
      // A layout example may associate a presentation point to another
      // sample node. The live drawing's model ids and cache stay read-only.
      const sampleRef=tag==='prSet' && attribute==='presAssocID' && source.part==='layout';
      all.push({node,attribute,rule:sampleRef?{...rule,readOnly:false}:rule,...optionalField('raw', raw),key:key+'@'+attribute});
    }
    const allowed=diagramContainers.get(tag);
    if (!allowed) return;
    const counts=new Map<string,number>();
    for (const child of elements(node)) {
      const name=child.name.namespaceUri===uri ? child.name.localName :
        child.name.namespaceUri===a ? 'a:'+child.name.localName : '';
      if (!allowed.has(name)) continue;
      if (tag==='styleLbl' && (source.part==='quickStyle')!==(name==='txPr')) continue;
      const index=counts.get(name)??0;
      counts.set(name,index+1);
      visit(child,name,key+'.'+name+'['+index+']',depth+1);
    }
  }
  visit(root,source.root,source.part,0);
  // A header in the optional extension list is not the live definition.
  // Only inspect direct global headers in the matching definition. Never
  // descend through foreign payloads, or touch the enclosing extension id.
  if (source.part!=='data') {
    const name=source.root+'Hdr';
    const extensions=elements(one(root,uri,'extLst')).filter(n=>n.name.namespaceUri===a && n.name.localName==='ext');
    extensions.forEach((extension,i)=>{
      const payload=elements(extension);
      if (payload.length!==1 || !attr(extension,'uri')) return;
      const item=itemAt(payload, 0);
      const local=item.name.localName;
      if (item.name.namespaceUri!==uri || (local!==name && local!==name+'Lst')) return;
      visit(item,local,source.part+'.headers['+i+'].'+local,1);
    });
  }
  return all;
}

function parameterValue(parameter:string,value:string,strict:boolean) {
  const token=parameters.get(parameter.trim());
  if (token==='ConnectorPoint') return value.trim().split(/\s+/u).every(v=>valid(token,v,strict));
  return valid(token??'string',value,strict);
}

function accepts(binding:Binding,value:string,strict:boolean,parameter?:string) {
  if (binding.rule.type!=='ParameterVal') return valid(binding.rule.type,value,strict);
  return parameterValue(parameter??attr(binding.node,'type')??'',value,strict);
}

function unit(binding:Binding,value:string) {
  if (binding.rule.type==='PrSetCustVal') return value.endsWith('%')?'percent':'thousandth-percent';
  if (binding.rule.type==='coordinate') return 'emu';
  return undefined;
}

const diagram2010='http://schemas.microsoft.com/office/drawing/2010/diagram';
const numbering='http://schemas.microsoft.com/office/drawing/2016/11/diagram';
const formatting='http://schemas.microsoft.com/office/drawing/2016/12/diagram';
const bullets=new Map([
  ['buNone','TextNoBullet'], ['buAutoNum','TextAutonumberBullet'],
  ['buChar','TextCharBullet'], ['buBlip','TextBlipBullet'],
]);

// These properties belong to the data model. A presentation point or a
// similarly named element in the cached drawing cannot supply them.
function modelOptions(root:Element,strict:boolean):DrawingOption[] {
  const dgm=root.name.namespaceUri;
  const a=strict?ns.strictDrawingml:ns.drawingml;
  const result:DrawingOption[]=[];
  const add=(node:Element,key:string,type:string)=>{
    for (const option of inspectDrawingOptions({root:node,key,type},strict)) result.push(option);
  };
  const read=(node:Element,key:string,name:string,type:string,initial?:string)=>{
    const raw=attr(node,name),value=raw??initial;
    const accepted=type==='StorageType' ? value==='sibTrans'||value==='parTrans' : value!==undefined&&valid(type,value,strict);
    const issue=value===undefined?'missing':!accepted?'invalid':undefined;
    result.push({key:key+'@'+name,type,...optionalField('value', value),readOnly:true,...(issue?{issue}:{}),
      ...(raw===undefined && initial!==undefined?{defaulted:true}:{})});
  };
  const extensions=elements(one(root,dgm,'extLst')).filter(n=>n.name.namespaceUri===a && n.name.localName==='ext');
  extensions.forEach((ext,i)=>{
    const children=elements(ext);
    const uri=attr(ext,'uri');
    if (children.length!==1 || !uri) return;
    const node=itemAt(children, 0), {namespaceUri,localName}=node.name;
    const key='data.ext['+i+'].'+localName;
    if (namespaceUri===diagram2010) {
      if (localName==='cNvPr' && uri==='{E40237B7-FDA0-4F09-8148-C483321AD2D9}') add(node,key,'NonVisualDrawingProps');
      if (localName==='recolorImg' && uri==='{C62137D5-CB1D-491b-B009-E17868A290BF}') read(node,key,'val','boolean','false');
    } else if (namespaceUri===formatting) {
      if (localName==='lstStyle') add(node,key,'TextListStyle');
      if (localName==='spPr') add(node,key,'ShapeProperties');
    } else if (namespaceUri===numbering && localName==='autoBuNodeInfoLst') {
      elements(node).forEach((info,j)=>{
        if (info.name.namespaceUri!==numbering || info.name.localName!=='autoBuNodeInfo') return;
        const prefix=key+'.autoBuNodeInfo['+j+']';
        read(info,prefix,'lvl','unsignedInt');
        read(info,prefix,'ptType','StorageType');
        const props=one(info,numbering,'buPr');
        if (!props) return;
        if (attr(props,'prefix')!==undefined) read(props,prefix+'.buPr','prefix','string');
        if (attr(props,'leadZeros')!==undefined) read(props,prefix+'.buPr','leadZeros','boolean');
        const items=elements(props);
        const bullet=items.length===1?items[0]:undefined;
        const type=bullet && bullets.get(bullet.name.localName);
        if (bullet && bullet.name.namespaceUri===a && type) add(bullet,prefix+'.buPr.'+bullet.name.localName,type);
      });
    }
  });
  for (const pt of elements(one(root,dgm,'ptLst'))) {
    if (pt.name.namespaceUri!==dgm || pt.name.localName!=='pt') continue;
    const id=attr(pt,'modelId');
    const shape=one(pt,dgm,'spPr');
    if (id && valid('ModelId',id,strict) && shape && elements(shape).length)
      add(shape,'data.point['+id+'].spPr','ShapeProperties');
  }
  return result;
}

export function diagramDefinition(root:Element|undefined,source:Source,namespace:string) {
  if (!root || root.name.namespaceUri!==namespace || root.name.localName!==source.root) {
    return {part:source.part,issue:'diagram-definition-root',options:[]};
  }
  const options:DrawingOption[]=bindings(root,source).map(binding=>{
    const value=binding.raw??binding.rule.initial;
    const issue=value===undefined?'missing':!accepts(binding,value,namespace===strictDgm)?
      binding.rule.type==='ParameterVal'?'unsupported-parameter':'invalid':undefined;
    const measure=value!==undefined && unit(binding,value);
    return {key:binding.key,type:binding.rule.type,...optionalField('value', value),
      ...(measure?{unit:measure}:{}),...(issue?{issue}:{}),
      ...(binding.rule.readOnly?{readOnly:true}:{}),
      ...(binding.raw===undefined && !issue?{defaulted:true}:{})};
  });
  if (source.part==='data') return {part:source.part,options:options.concat(modelOptions(root,namespace===strictDgm))};
  return {part:source.part,options};
}

export function editDiagramDefinition(root:Element,source:Source,namespace:string,changes:Change[]) {
  if (!isList(changes) || !changes.length || changes.length>256) throw new Error('Specify 1–256 diagram options');
  if (!root || root.name.namespaceUri!==namespace || root.name.localName!==source.root)
    throw new Error('Invalid diagram definition root');
  const targets=new Map(bindings(root,source).map(b=>[b.key,b]));
  const edits=new Map<Binding,string>();
  const parametersChanged=new Map<Element,Map<string,string>>();
  for (const change of changes) {
    const binding=targets.get(change?.key);
    if (!binding || edits.has(binding) || binding.rule.readOnly) throw new Error('Missing, repeated or read-only diagram option');
    if (typeof change.expected!=='string' || change.expected!==(binding.raw??binding.rule.initial))
      throw new Error('Stale diagram option '+binding.key);
    if (typeof change.value!=='string' || change.value.length>4096 || /[\r\n\t]/u.test(change.value))
      throw new Error('Invalid diagram option value');
    if (binding.attribute==='presAssocID') {
      const collection=binding.key.slice(0,binding.key.indexOf('.pt['));
      const owner=binding.key.slice(0,binding.key.indexOf('.prSet['));
      const id=change.value;
      const canonical=(v:string)=>integer(v)?String(Number(v)):v;
      const matches=[...targets.values()].filter(t=>t.key.startsWith(collection+'.pt[') && t.attribute==='modelId' &&
        t.raw!==undefined && canonical(t.raw)===canonical(id));
      const selected=matches[0];
      const kind=selected && targets.get(selected.key.replace(/@modelId$/u,'@type'))?.raw;
      if (targets.get(owner+'@type')?.raw!=='pres' || matches.length!==1 || kind && !['node','asst','doc'].includes(kind))
        throw new Error('Invalid diagram presentation association');
    }
    if (binding.node.name.localName==='param') {
      const group=parametersChanged.get(binding.node)??new Map<string,string>();
      group.set(binding.attribute,change.value);
      parametersChanged.set(binding.node,group);
    }
    edits.set(binding,change.value);
  }
  const strict=namespace===strictDgm;
  for (const [binding,value] of edits) {
    if (!accepts(binding,value,strict,parametersChanged.get(binding.node)?.get('type')))
      throw new Error('Invalid diagram option '+binding.key);
  }
  // A parameter id and its value form a single edit. Check the resulting
  // pair even if the caller modifies only the identifier.
  for (const [node,attrs] of parametersChanged) {
    const type=attrs.get('type')??attr(node,'type');
    const value=attrs.get('val')??attr(node,'val');
    if (!type || !valid('ParameterId',type,strict) || value===undefined ||
        !parameterValue(type,value,strict))
      throw new Error('Invalid diagram parameter');
  }
  for (const [binding,value] of edits) setOoxmlAttribute(binding.node,ooxmlName('',binding.attribute,''),value);
}
