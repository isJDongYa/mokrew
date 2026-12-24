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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

export const feature='http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag';
export const relation='http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag';
export const contentType='application/vnd.ms-excel.featurepropertybag+xml';
export const uri='{C7286773-470A-42A8-94C5-96B5CB345126}';
const dxfUri='{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}';
export const styleNamespaces=new Set([...SUPPORTED_XLSX_NAMESPACES,feature]);
type Link={id:string;type:string;targetMode:string;resolvedTarget:string};
type Graph={contentTypes:OoxmlContentTypesModel;relationshipSets:readonly {sourcePart:string;relationships:readonly Link[]}[]};
type Inspection={parts:{workbook:string;styles?:string};profile:{spreadsheetml:string}};
export type CellControl={kind:'checkbox';index:number;defaultChecked:boolean|null};
type Scalar={type:string;value:string|number|boolean};
type Property={key:string;type:string;value:Scalar['value']|Scalar[]};
type Bag={index:number;type:string;extension?:number;properties:Property[]};
type Format={collection:string;styleIndex:number;mapping:number;bagId:number;defaultChecked:boolean|null};
export type FeatureBags={partPath:string;relationshipId:string;records:Bag[];formats:Format[];
  issues:{code:'XLSX_FEATURE_PROPERTY_BAG';partPath:string;reason:string}[]};
const attr=(e:Element,name:string)=>getOoxmlAttribute(e,'',name) as string|undefined;
const children=(e:Element|undefined,ns?:string,key?:string)=>e?childOoxmlElements(e,ns,key) as Element[]:[];
const kids=(e:Element|undefined,key?:string)=>children(e,feature,key);
function invalid(reason:string):never{throw new Error('XLSX feature property bag: '+reason)}
function index(raw:string|undefined,where:string){
  const value=raw?.trim();
  if(!value||!/^\+?\d+$/u.test(value)||Number(value)>0xffffffff)return invalid('invalid '+where);
  return Number(value);
}
function scalar(node:Element,count:number,links?:readonly Link[]):Scalar{
  const type=node.name.localName;
  if(node.name.namespaceUri!==feature||children(node).length)invalid('unexpected '+type);
  const raw=node.children.map(child=>child.kind==='element'?'':child.value).join('');
  const value=raw.trim();
  if(type==='s')return {type,value:raw};
  if(type==='rel'){
    if(links&&!links.some(l=>l.id===raw))invalid('unresolved relationship '+raw);
    return {type,value:raw};
  }
  if(type==='bagId'){
    const n=index(value,'bagId');
    if(n>=count)invalid('bagId out of range '+n);
    return {type,value:n};
  }
  if(type==='b'&&['true','false','1','0'].includes(value))return {type,value:value==='true'||value==='1'};
  // Keep arbitrary precision integer and double lexicals, including INF and NaN.
  if(type==='i'&&/^[+-]?\d+$/u.test(value))return {type,value};
  if(type==='d'&&/^(?:-?INF|NaN|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)$/u.test(value))return {type,value};
  return invalid('invalid scalar '+type);
}

// MS-XLSX 2.6.229 and 2.6.230: array references use the complete bag table.
// Only a direct bagId property must point to an earlier record.
export function catalogue(root:Element,links?:readonly Link[]){
  if(root.name.namespaceUri!==feature||root.name.localName!=='FeaturePropertyBags')invalid('wrong root');
  const bags=kids(root,'bag'),ext=kids(root,'bagExt'),tail=kids(root,'extLst');
  const ordered=[...ext,...bags,...tail];
  if(tail.length>1||children(root).some((node,i)=>ordered[i]!==node))invalid('unexpected element or order');
  for(const node of ext)if(children(node).length>1||children(node).length!==kids(node,'extLst').length)invalid('invalid bagExt');
  if(attr(root,'count')!==undefined&&index(attr(root,'count'),'count')!==bags.length)invalid('count mismatch');
  const entries:Bag[]=bags.map((bag,id)=>{
    const type=attr(bag,'type')??invalid('missing type '+id);
    const extension=attr(bag,'bagExtId')===undefined?undefined:index(attr(bag,'bagExtId'),'bagExtId');
    if(extension!==undefined&&extension>=ext.length)invalid('bad bagExtId '+extension);
    const properties=children(bag).map(node=>{
      const key=attr(node,'k')??invalid('missing key '+id);
      if(node.name.namespaceUri===feature&&node.name.localName==='a'){
        const value=children(node).map(item=>scalar(item,bags.length,links));
        return {key,type:'a',value};
      }
      const item=scalar(node,bags.length,links);
      if(item.type==='bagId'&&Number(item.value)>=id)invalid('forward reference at '+id);
      return {key,...item};
    });
    return {index:id,type,extension,properties};
  });
  function keyed(bag:Bag,key:string,type:string):Property;
  function keyed(bag:Bag,key:string,type:string,optional:true):Property|undefined;
  function keyed(bag:Bag,key:string,type:string,optional=false) {
    const matches=bag.properties.filter(item=>item.key===key);
    if(!matches.length&&optional)return;
    if(matches.length!==1||itemAt(matches, 0).type!==type)return invalid('invalid '+bag.type+' #'+bag.index+' key '+key);
    return itemAt(matches, 0);
  }
  const boxes=new Map<number,boolean|null>(),groups=new Map<number,number>(),complements=new Map<number,number>();
  const mapped=new Map<string,{array:Element;records:Element[];controls:Map<number,CellControl>;ids:number[]}>();
  for(const bag of entries){
    if(bag.type==='Checkbox'){
      const value=Number(keyed(bag,'default','i',true)?.value??0);
      if(![0,1,2].includes(value))invalid('invalid checkbox default');
      boxes.set(bag.index,value===2?null:value===1);
    }
    if(bag.type==='XFControls'){
      const target=Number(keyed(bag,'CellControl','bagId').value);
      if(!boxes.has(target))invalid('expected Checkbox');
      groups.set(bag.index,target);
    }
    if(bag.type==='XFComplement'){
      const target=Number(keyed(bag,'XFControls','bagId').value);
      if(!groups.has(target))invalid('expected XFControls');
      complements.set(bag.index,target);
    }
  }
  for(const bag of entries){
    if(bag.type!=='XFComplements'&&bag.type!=='DXFComplements')continue;
    if(mapped.has(bag.type))invalid('duplicate '+bag.type);
    const key='MappedFeaturePropertyBags';
    const items=keyed(bag,key,'a').value;
    if(!Array.isArray(items)||!items.length)invalid('empty '+bag.type);
    const array=kids(bags[bag.index],'a').find(node=>attr(node,'k')===key);
    if(!array)invalid('missing '+key);
    const controls=new Map<number,CellControl>();
    const ids=items.map((item,i)=>{
      const id=Number(item.value);
      if(item.type!=='bagId'||!complements.has(id))return invalid('expected XFComplement in '+bag.type);
      const group=complements.get(id);
      const box=group===undefined?undefined:groups.get(group);
      const defaultChecked=box===undefined?undefined:boxes.get(box);
      if(defaultChecked===undefined)return invalid('missing Checkbox');
      controls.set(i,Object.freeze({kind:'checkbox',index:i,defaultChecked}));
      return id;
    });
    mapped.set(bag.type,{array,records:kids(array,'bagId'),controls,ids});
  }
  const xf=mapped.get('XFComplements');
  return {bags,entries,mapped,array:xf?.array,records:xf?.records??[],controls:xf?.controls??new Map<number,CellControl>()};
}

export function complementReference(row:Element){
  const ns=row.name.namespaceUri,dxf=row.name.localName==='dxf';
  const key=dxf?'DXFComplement':'xfComplement',expected=dxf?dxfUri:uri;
  const elements=children(children(row,ns,'extLst')[0],ns,'ext');
  const matches=elements.filter(item=>attr(item,'uri')?.toUpperCase()===expected||kids(item,key).length);
  if(!matches.length)return;
  const ext=itemAt(matches, 0),refs=kids(ext,key);
  if(matches.length!==1||attr(ext,'uri')?.toUpperCase()!==expected||refs.length!==1)
    return invalid('wrong or repeated '+key+' extension');
  return {key:dxf?'DXFComplements':'XFComplements',mapping:index(attr(itemAt(refs, 0),'i'),key+'@i')};
}


export function inspectFeaturePropertyBags(entries:ReadonlyMap<string,Uint8Array>,graph:Graph,inspection:Inspection,namespaces:ReadonlySet<string>){
  const links=graph.relationshipSets.flatMap(set=>set.relationships.filter(l=>l.type===relation)
    .map(link=>({owner:set.sourcePart,link})));
  const registered=[...entries.keys()].filter(path=>ooxmlContentTypeForPart(graph.contentTypes,path)?.toLowerCase()===contentType);
  if(!registered.length&&!links.length&&!namespaces.has(feature))return;
  const path=links[0]?.link.resolvedTarget??registered[0]??inspection.parts.workbook;
  const result:FeatureBags={partPath:path,relationshipId:links[0]?.link.id??'',records:[],formats:[],issues:[]};
  let partPath=path;
  try{
    const styles=inspection.parts.styles,ns=inspection.profile.spreadsheetml;
    const root=(name:string)=>processMarkupCompatibility(inspectXlsxPartTree(entries,name),styleNamespaces)
      .children.find((e:{kind:string})=>e.kind==='element') as Element|undefined;
    const sheet=styles?root(styles):undefined;
    const declarations=sheet?['xfComplement','DXFComplement'].flatMap(key=>findOoxmlElements(sheet,feature,key)):[];
    if(!links.length&&!registered.length&&!declarations.length)return;
    const owner=links[0];
    if(!owner||owner.owner!==inspection.parts.workbook||links.length!==1||owner.link.targetMode!=='Internal')
      invalid('missing, external or ambiguous workbook relationship');
    if(registered.length!==1||registered[0]!==path)invalid('missing or mistyped target');
    const body=root(path)??invalid('missing root');
    const mappings=catalogue(body,graph.relationshipSets.find(s=>s.sourcePart===path)?.relationships??[]);
    result.records=mappings.entries;
    partPath=styles??path;
    for(const [collection,key]of [['cellXfs','xf'],['dxfs','dxf']]as const){
      const rows=children(children(sheet,ns,collection)[0],ns,key);
      for(const [styleIndex,row]of rows.entries()){
        const ref=complementReference(row);
        if(!ref)continue;
        const {mapping}=ref;
        const map=mappings.mapped.get(ref.key);
        const control=map?.controls.get(mapping);
        if(!control||!map)return invalid(collection+' #'+styleIndex+' has no '+ref.key+' entry '+mapping);
        result.formats.push({collection,styleIndex,mapping,bagId:itemAt(map.ids, mapping),defaultChecked:control.defaultChecked});
      }
    }
    if(declarations.length!==result.formats.length)invalid('misplaced style reference');
  }catch(error){
    result.issues.push({code:'XLSX_FEATURE_PROPERTY_BAG',partPath,reason:error instanceof Error?error.message:String(error)});
  }
  return result;
}
export function validateFeaturePropertyBags(binding:FeatureBags|undefined){
  const issue=binding?.issues[0];
  if(issue)throw new Error(issue.partPath+': '+issue.reason);
}
