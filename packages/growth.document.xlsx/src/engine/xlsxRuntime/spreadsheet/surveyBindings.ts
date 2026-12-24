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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns,SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { ooxmlContentTypeForPart,type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements,getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

type Graph=ReturnType<typeof parseOoxmlPackageModel>;
type Entries=ReadonlyMap<string,Uint8Array>;
type Sheet={id:string;name:string;kind:string;partPath:string};
type Profile={spreadsheetml:string;documentRelationships:string};
type Column={index:number;name:string};
type SurveyStyle=Record<string,string|number>;
type Question={
  binding:number;columnName:string;index:number;required:boolean;type?:string;format?:string;
  text?:string;helpText?:string;defaultValue?:string;rowSource?:string;decimalPlaces?:number;
  choices?:string[];questionPr?:SurveyStyle;
};
type Survey={
  partPath:string;relationshipId:string;tablePart:string;tableName:string;sheetId:string;sheetName:string;
  id:number;guid:string;title?:string;description?:string;questions:Question[];
  surveyPr?:SurveyStyle;titlePr?:SurveyStyle;descriptionPr?:SurveyStyle;questionsPr?:SurveyStyle;
};
type Issue={code:'XLSX_SURVEY';partPath:string;relationshipId:string;reason:string};
export type SurveyBindings={items:Survey[];issues:Issue[]};
export const surveyRelationship='http://schemas.microsoft.com/office/2010/relationships/Survey';
const mime='application/vnd.ms-excel.survey+xml';
const x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const types=new Set(['checkBox','choice','date','time','multipleLinesOfText','number','singleLineOfText']);
const formats=new Set(['generalDate','longDate','shortDate','longTime','shortTime','generalNumber','standard','fixed','percent','currency']);
const positions=new Set(['absolute','fixed','relative','static','inherit']);
const attr=(e:Element,name:string)=>getOoxmlAttribute(e,'',name);
const children=(e:Element,uri?:string,key?:string)=>childOoxmlElements(e,uri,key);
const named=(e:Element,name:string)=>children(e,x15,name)[0];
const unsigned=(raw:string|undefined)=>integer(raw,false);
function integer(raw:string|undefined,signed:boolean){
  const n=Number(raw);
  if(!raw||!/^[-+]?\d+$/u.test(raw.trim())||n<(signed?-2147483648:0)||n>(signed?2147483647:4294967295))
    throw new Error('invalid survey integer');
  return n;
}
function optional(e:Element,key:string) {
  const raw=attr(e,key);
  return raw===undefined?undefined:decodeSpreadsheetText(raw);
}
function structure(e:Element,allowed:string[],sequence:string[],repeat?:string) {
  if(e.attributes.some(({name})=>name.namespaceUri!==ns.xmlns&&
      (name.namespaceUri||!allowed.includes(name.localName))))throw new Error('unexpected attribute on '+e.name.localName);
  if(e.children.some(n=>(n.kind==='text'||n.kind==='cdata')&&n.value.trim()))throw new Error('unexpected survey text');
  let previous=-1;
  for(const part of children(e)){
    const key=part.name.localName;
    const at=part.name.namespaceUri===x15?sequence.indexOf(key):-1;
    if(at<0||at<previous||(at===previous&&key!==repeat))throw new Error('unexpected survey child '+key);
    previous=at;
    if(key==='extLst'&&children(part).some(ext=>ext.name.namespaceUri!==ns.spreadsheetml||
      ext.name.localName!=='ext'||children(ext).length!==1))throw new Error('invalid survey extension list');
  }
}
function style(owner:Element,key:string) {
  const e=named(owner,key);
  if(!e)return;
  const fields=['left','right','top','bottom','width','height'];
  structure(e,[...fields,'position','cssClass'],['extLst']);
  const result:SurveyStyle={};
  for(const field of fields)if(attr(e,field)!==undefined)
    result[field]=integer(attr(e,field),field!=='width'&&field!=='height');
  const position=attr(e,'position');
  if(position!==undefined){
    if(!positions.has(position))throw new Error('invalid survey position');
    result.position=position;
  }
  const cssClass=optional(e,'cssClass');
  if(cssClass!==undefined)result.cssClass=cssClass;
  return result;
}

// MS-XLSX §2.6.144. Retain the original decoded rowSource in addition
// to presenting its choices. Quotes may also be literal value characters.
function choices(raw:string) {
  if(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(raw))throw new Error('invalid survey rowSource');
  if(!raw)return [];
  const values:string[]=[];
  let p=0;
  for(;;){
    const end=raw[p]==='"'?raw.indexOf('"',p+1):-1;
    if(end>p&&(end+1===raw.length||raw[end+1]===';')){
      values.push(raw.slice(p+1,end));
      p=end+1;
    }else{
      const next=raw.indexOf(';',p);
      if(next<0){values.push(raw.slice(p));break}
      values.push(raw.slice(p,next));
      p=next;
    }
    if(p===raw.length)break;
    p++;
  }
  return values;
}
function question(e:Element,columns:Map<number,Column>):Question {
  structure(e,['binding','text','type','format','helpText','required','defaultValue','decimalPlaces','rowSource'],['questionPr','extLst']);
  const binding=unsigned(attr(e,'binding'));
  const column=columns.get(binding);
  if(!column)throw new Error('unknown survey table column id '+binding);
  const type=attr(e,'type'),format=attr(e,'format'),required=attr(e,'required')?.trim()??'false';
  if(type!==undefined&&!types.has(type))throw new Error('invalid survey question type');
  if(format!==undefined&&!formats.has(format))throw new Error('invalid survey question format');
  if(!['0','1','true','false'].includes(required))throw new Error('invalid survey required flag');
  const decimalPlaces=attr(e,'decimalPlaces')!==undefined?unsigned(attr(e,'decimalPlaces')):undefined;
  if(decimalPlaces!==undefined&&decimalPlaces>15)throw new Error('survey decimalPlaces exceeds 15');
  const rowSource=optional(e,'rowSource');
  return omitUndefined({binding,columnName:column.name,index:column.index,required:required==='1'||required==='true',
    type,format,decimalPlaces,text:optional(e,'text'),helpText:optional(e,'helpText'),defaultValue:optional(e,'defaultValue'),
    rowSource,choices:rowSource===undefined?undefined:choices(rowSource),questionPr:style(e,'questionPr')});
}
function surveyRoot(entries:Entries,part:string,uri:string,name:string):Element {
  const tree=processMarkupCompatibility(inspectXlsxPartTree(entries,part),SUPPORTED_XLSX_NAMESPACES);
  const root=childOoxmlElements(tree,uri,name)[0];
  if(!root)throw new Error('expected '+name+' root');
  return root;
}
function parseSurvey(entries:Entries,tablePart:string,partPath:string,sml:string) {
  const table=surveyRoot(entries,tablePart,sml,'table');
  const container=children(table,sml,'tableColumns')[0];
  const columns=new Map<number,Column>();
  if(container)for(const [index,column] of children(container,sml,'tableColumn').entries()){
    const key=unsigned(attr(column,'id'));
    if(columns.has(key))throw new Error('ambiguous survey table column id');
    columns.set(key,{index,name:optional(column,'name')??''});
  }
  const root=surveyRoot(entries,partPath,x15,'survey');
  structure(root,['id','guid','title','description'],['surveyPr','titlePr','descriptionPr','questions','extLst']);
  const guid=attr(root,'guid')?.trim();
  if(!guid||!/^\{[0-9A-F]{8}-(?:[0-9A-F]{4}-){3}[0-9A-F]{12}\}$/u.test(guid))throw new Error('invalid survey guid');
  const list=named(root,'questions');
  if(!list)throw new Error('missing survey questions');
  structure(list,[],['questionsPr','question'],'question');
  const questions=children(list,x15,'question').map(item=>question(item,columns));
  if(!questions.length)throw new Error('empty survey questions');
  return omitUndefined({id:unsigned(attr(root,'id')),guid,title:optional(root,'title'),description:optional(root,'description'),
    tableName:optional(table,'displayName')??optional(table,'name')??'',questions,
    surveyPr:style(root,'surveyPr'),titlePr:style(root,'titlePr'),descriptionPr:style(root,'descriptionPr'),questionsPr:style(list,'questionsPr')});
}

// §2.1.9, §2.4.69 and §2.6.142–145. The question binds to tableColumn@id
// within the owner table, never a worksheet coordinate or display order.
export function inspectSurveyBindings(entries:Entries,graph:Graph,profile:Profile,sheets:readonly Sheet[]):SurveyBindings|undefined {
  const sets=graph.relationshipSets;
  const declared=(value:unknown)=>typeof value==='string'&&value.toLowerCase()===mime;
  const hasType=Object.values(graph.contentTypes.overrides).some(declared)||Object.values(graph.contentTypes.defaults).some(declared);
  if(!hasType&&!sets.some(set=>set.relationships.some((rel:{type:string})=>rel.type===surveyRelationship)))return;
  const origins=new Map(sheets.filter(s=>s.kind==='worksheet').map(sheet=>[sheet.partPath,sheet]));
  const owners=new Map<string,Sheet>();
  for(const set of sets){
    const owner=origins.get(set.sourcePart);
    if(!owner)continue;
    for(const link of set.relationships)if(link.type===profile.documentRelationships+'/table'&&link.targetMode==='Internal')
      owners.set(link.resolvedTarget,owner);
  }
  const items:Survey[]=[],issues:Issue[]=[];
  const ids=new Map<number,string>(),claimed=new Set<string>();
  const issue=(partPath:string,relationshipId:string,reason:string)=>issues.push({code:'XLSX_SURVEY',partPath,relationshipId,reason});
  for(const set of sets)for(const link of set.relationships){
    if(link.type!==surveyRelationship)continue;
    const tablePart=set.sourcePart,sheet=owners.get(tablePart);
    if(!sheet){issue(tablePart,link.id,'survey must originate at a worksheet table');continue}
    const partPath=link.resolvedTarget;
    if(link.targetMode!=='Internal'||!entries.has(partPath)){
      issue(tablePart,link.id,'expected internal survey part');continue;
    }
    if(!declared(ooxmlContentTypeForPart(graph.contentTypes,partPath))){
      issue(tablePart,link.id,'invalid survey content type');continue;
    }
    claimed.add(partPath);
    try{
      const details=parseSurvey(entries,tablePart,partPath,profile.spreadsheetml);
      const other=ids.get(details.id);
      if(other&&other!==partPath){
        issue(partPath,link.id,'duplicate survey id');
        issue(other,'','duplicate survey id');
        continue;
      }
      ids.set(details.id,partPath);
      items.push({partPath,tablePart,sheetId:sheet.id,sheetName:sheet.name,relationshipId:link.id,...details});
    }catch(error){issue(partPath,link.id,error instanceof Error?error.message:'invalid survey')}
  }
  if(hasType)for(const path of entries.keys())if(!claimed.has(path)&&declared(ooxmlContentTypeForPart(graph.contentTypes,path)))
    issue(path,'','missing table Survey relationship');
  const invalid=new Set(issues.map(issue=>issue.partPath));
  return {items:items.filter(item=>!invalid.has(item.partPath)),issues};
}
export function validateSurveyBindings(catalog:SurveyBindings|undefined){
  const issue=catalog?.issues[0];
  if(issue)throw new Error(issue.partPath+'#'+issue.relationshipId+': '+issue.reason);
}
