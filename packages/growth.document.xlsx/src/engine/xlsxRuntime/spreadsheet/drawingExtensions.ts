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
import { optionalField } from '@mokrew/contracts/field-values';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {worksheetDrawingObject} from './worksheetDrawingSource.js';
import {parseWordChartContent} from './chartContent.js';
import {readDiagram,resolveDrawingPart,type Source,type Element} from './diagramParts.js';

const cx='http://schemas.microsoft.com/office/drawing/2014/chartex';
const chartExRel='http://schemas.microsoft.com/office/2014/relationships/chartEx';
const chartExType='application/vnd.ms-office.chartex+xml';
const standardChartType='application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const mc=ns.markupCompatibility;
const child=(e:Element|undefined,uri:string,key:string)=>e&&firstOoxmlElement(e,uri,key);
const list=(e:Element|undefined,uri?:string,key?:string)=>e?childOoxmlElements(e,uri,key):[];
const attribute=(e:Element|undefined,name:string,uri='')=>getOoxmlAttribute(e,uri,name);
const alternate=(e:Element|undefined)=>e?.name.namespaceUri===mc&&e.name.localName==='AlternateContent';
const payload=(frame:Element|undefined,art:string)=>child(child(frame,art,'graphic'),art,'graphicData');
const isDiagram=(e:Element,dgm:string)=>attribute(e,'uri')===dgm||Boolean(child(e,dgm,'relIds'));
type Choice={anchor:Element;frame:Element;data:Element;fallback?:Element;wrapper?:'anchor'|'object';unsupported?:boolean};

// A Choice can wrap just the frame or the entire worksheet anchor. The
// matching fallback is retained separately and never supplies chartEx data.
export function drawingChoice(root:Element,owner:Element,art:string,dgm:string):Choice|undefined{
  const outer=alternate(owner);
  const carrier=outer?owner:list(owner)[2];
  if(!alternate(carrier)){
    const frame=worksheetDrawingObject(owner);
    const data=payload(frame,art);
    if(!frame||!data||!(isDiagram(data,dgm)||attribute(data,'uri')===cx||child(data,cx,'chart')))return;
    return {anchor:owner,frame,data};
  }
  const fallback=child(carrier,mc,'Fallback');
  const alt=outer?list(fallback,root.name.namespaceUri)[0]:fallback;
  const substitute=alt&&list(alt,root.name.namespaceUri).find(node=>['pic','sp','graphicFrame'].includes(node.name.localName));
  let unsupported:Choice|undefined;
  for(const branch of list(carrier,mc,'Choice')){
    const anchor=outer?list(branch,root.name.namespaceUri)[0]:owner;
    const frame=child(outer?anchor:branch,root.name.namespaceUri,'graphicFrame');
    const data=payload(frame,art);
    if(!anchor||!frame||!data)continue;
    const diagram=isDiagram(data,dgm);
    if(!diagram&&attribute(data,'uri')!==cx&&!child(data,cx,'chart'))continue;
    const required=attribute(branch,'Requires')?.trim().split(/\s+/u)??[];
    const resolved=required.map(prefix=>[branch,carrier,owner,root].map(n=>attribute(n,prefix,ns.xmlns)).find(v=>v!==undefined));
    const match:Choice={anchor,frame,data,...optionalField('fallback', substitute),wrapper:outer?'anchor':'object'};
    if(resolved.length&&resolved.every(uri=>uri===(diagram?dgm:cx)))return match;
    unsupported={...match,unsupported:true};
  }
  return unsupported;
}

function modernChart(s:Source,data:Element){
  const refs=list(data,cx,'chart');
  if(attribute(data,'uri')!==cx||refs.length!==1)throw new Error('Invalid ChartEx graphicData');
  const link=resolveDrawingPart(s,attribute(refs[0],'id',s.relAttr),chartExRel,chartExType,cx,'chartSpace');
  const ids=new Set<string>();
  for(const row of list(child(link.node,cx,'chartData'),cx,'data')){
    const id=attribute(row,'id');
    if(!id||!/^\d+$/u.test(id)||Number(id)>4294967295||ids.has(id))throw new Error('Invalid ChartEx data ID');
    ids.add(id);
  }
  const area=child(child(link.node,cx,'chart'),cx,'plotArea');
  const series=list(child(area,cx,'plotAreaRegion'),cx,'series');
  const axes=new Set(list(area,cx,'axis').map(axis=>attribute(axis,'id')));
  for(const [index,item] of series.entries()){
    // CT_Series permits a derived series without a dataId. Never fabricate
    // a binding to the first available row when the source omits it.
    const references=list(item,cx,'dataId');
    const id=attribute(references[0],'val');
    if(references.length&&(references.length!==1||!id||!ids.has(id)))throw new Error('Missing ChartEx series data');
    const owner=attribute(item,'ownerIdx');
    if(owner!==undefined&&(!/^\d+$/u.test(owner)||Number(owner)>=series.length||Number(owner)===index))
      throw new Error('Invalid ChartEx series owner');
    for(const ref of list(item,cx,'axisId')){
      const value=ref.children.filter(node=>node.kind==='text').map(node=>('value' in node?node.value:'')).join('').trim();
      if(!value||!axes.has(value))throw new Error('Missing ChartEx axis');
    }
  }
  const chart=parseWordChartContent(s.pkg,link.part);
  if(!series.length||chart?.format!=='chartex'||chart.plots.flatMap((plot:{series:unknown[]})=>plot.series).length!==series.length)
    throw new Error('Invalid ChartEx plot area');
  return {kind:'chart',chart,relationshipId:link.relationshipId,chartPartPath:link.part};
}

type ImageReader=(id:string|undefined,mode:'Internal'|'External')=>{
  relationshipId?:string;resourcePartPath?:string;resourceDiagnostic?:unknown;external:boolean;mimeType?:string;
};
function fallbackObject(s:Source,frame:Element,image:ImageReader){
  if(frame.name.localName==='pic'){
    const blip=child(child(frame,frame.name.namespaceUri,'blipFill'),s.art,'blip');
    const embed=attribute(blip,'embed',s.relAttr);
    const resource=image(embed??attribute(blip,'link',s.relAttr),embed?'Internal':'External');
    if(resource.resourceDiagnostic)throw new Error('Invalid image fallback');
    return {kind:'image',indirectObject:true,...resource};
  }
  const data=payload(frame,s.art);
  const uri=s.art===ns.strictDrawingml?ns.strictChart:ns.chart;
  const ref=child(data,uri,'chart');
  if(!ref)return {kind:frame.name.localName};
  if(attribute(data,'uri')!==uri)throw new Error('Invalid chart fallback URI');
  const target=resolveDrawingPart(s,attribute(ref,'id',s.relAttr),s.relationships+'/chart',standardChartType,uri,'chartSpace');
  const chart=parseWordChartContent(s.pkg,target.part);
  if(chart?.format!=='classic')throw new Error('Invalid chart fallback');
  return {kind:'chart',chart,relationshipId:target.relationshipId,chartPartPath:target.part};
}

export function readDrawingExtension(s:Source,choice:Choice,image:ImageReader){
  const diagram=isDiagram(choice.data,s.diagram);
  let fallback:ReturnType<typeof fallbackObject>|undefined;
  const issue=(e:unknown)=>({code:diagram?'XLSX_DIAGRAM_REFERENCE':'XLSX_CHARTEX_REFERENCE',
    partPath:s.owner,message:e instanceof Error?e.message:'Invalid drawing extension'});
  let fallbackProblem: { code: string; partPath: string; message: string; } | undefined;
  try{if(choice.fallback)fallback=fallbackObject(s,choice.fallback,image)}catch(e){fallbackProblem=issue(e)}
  const compatibility=choice.wrapper&&{wrapper:choice.wrapper,
    ...(fallback&&{fallback:{kind:fallback.kind,relationshipId:fallback.relationshipId,partPath:'resourcePartPath' in fallback?fallback.resourcePartPath:fallback.chartPartPath}})};
  try{
    if(choice.unsupported)throw new Error('Unsupported drawing extension Choice');
    const native=diagram?{kind:'diagram',diagram:readDiagram(s,choice.data)}:modernChart(s,choice.data);
    return {...native,...(compatibility&&{compatibility:{...compatibility,selected:'choice'}}),
      ...(fallbackProblem&&{resourceDiagnostic:fallbackProblem})};
  }catch(e){
    const usable=fallback && (fallback.chart||fallback.kind==='image');
    return {...(fallback&&usable?fallback:{kind:'unknown'}),resourceDiagnostic:issue(e),
      ...(compatibility&&{compatibility:{...compatibility,selected:usable?'fallback':'unavailable'}})};
  }
}
