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
import { ooxmlContentTypeForPart, type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { validateOoxmlSchema } from '@mokrew/document/opc/ooxml/schemaValidation';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { permitsLowercaseMapId } from '../compatibility/source.js';
import { contentDrawingNamespace, drawingContentDetails } from './drawingContent.js';
import type { XmlElement } from './xmlMappedFields.js';

type Entries = ReadonlyMap<string,Uint8Array>;
type Model = ReturnType<typeof parseOoxmlPackageModel>;
type Relation = Model['relationshipSets'][number]['relationships'][number];
type Profile = {conformance:'strict'|'transitional';documentRelationships:string};
type Store = {
  kind:'customXml'|'additionalCharacteristics'|'bibliography'|'contentPart';sourcePart?:string;
  partPath:string; relationshipId:string; rootName:string; rootNamespace:string;
  declarations?:ReturnType<typeof drawingContentDetails>[];
  propertiesPart?:string; propertiesRelationshipId?:string; itemID?:string; schemaRefs?:string[];
};
type Issue = {code:'XLSX_XML_STORAGE';partPath:string;relationshipId:string;reason:string;outsideWorkbook?:true};
export type XmlStores = {items:Store[];issues:Issue[]};
const drawingType='application/vnd.openxmlformats-officedocument.drawing+xml';
const propertyType='application/vnd.openxmlformats-officedocument.customXmlProperties+xml';
const strict='http://purl.oclc.org/ooxml/officeDocument';
const trans='http://schemas.openxmlformats.org/officeDocument/2006';
const office=(type:string)=>type.startsWith(strict+'/relationships/')||type.startsWith(trans+'/relationships/');
const reserved=(uri:string,name:string)=>uri===strict+'/'+name||uri===trans+'/'+name;

// P1 §15.2.1, .3 and .5 all use the same customXml relationship. Resolve the
// two standardized vocabularies by their normative XSD, never by ZIP path.
export function sharedXmlSchema(uri:string) {
  if (reserved(uri,'characteristics')) return 'shared-additionalCharacteristics.xsd';
  if (reserved(uri,'bibliography')) return 'shared-bibliography.xsd';
  return undefined;
}

// §15.2.4 uses the same URI for a *different*, explicit Drawings
// relationship. Inspect both retained MC branches: the active presentation
// can be a fallback image while the original ink still owns the XML part.
function drawingContentIds(entries:Entries,part:string,profile:Profile,links:readonly Relation[],issues:Issue[]) {
  const ns=profile.conformance==='strict'?OOXML_NAMESPACE.strictSpreadsheetDrawing:OOXML_NAMESPACE.spreadsheetDrawing;
  const root=childOoxmlElements(inspectXlsxPartTree(entries,part),ns,'wsDr')[0];
  const result=new Map<string,ReturnType<typeof drawingContentDetails>[]>();
  const valid=new Set(links.filter(link=>link.type===profile.documentRelationships+'/customXml').map(link=>link.id));
  const visit=(parent:XmlElement,anchor=false)=>{
    for(const node of childOoxmlElements(parent,undefined,undefined)) {
      const {namespaceUri,localName}=node.name;
      if(namespaceUri===OOXML_NAMESPACE.markupCompatibility&&['AlternateContent','Choice','Fallback'].includes(localName))
        visit(node,anchor);
      if(namespaceUri===contentDrawingNamespace&&localName==='contentPart'){
        const id=getOoxmlAttribute(node,OOXML_NAMESPACE.relationshipAttributes,'id');
        if(!anchor||!id||!valid.has(id)){
          issues.push({code:'XLSX_XML_STORAGE',partPath:part,relationshipId:id??'',reason:
            'xdr14:contentPart requires an anchor and an explicit drawing customXml relationship'});
          continue;
        }
        const records=result.get(id)??[];
        result.set(id,records);
        try{records.push(drawingContentDetails(node))}
        catch(error){issues.push({code:'XLSX_XML_STORAGE',partPath:part,relationshipId:id,reason:String(error)})}
      }
      if(namespaceUri!==ns)continue;
      if(['absoluteAnchor','oneCellAnchor','twoCellAnchor'].includes(localName))visit(node,true);
      if(anchor&&localName==='contentPart'){
        const id=getOoxmlAttribute(node,profile.documentRelationships,'id');
        if(id&&!result.has(id))result.set(id,[]);
      }
    }
  };
  if(root)visit(root);
  return result;
}

export function inspectXlsxXmlStores(entries:Entries,model:Model,workbook:string,profile:Profile,hasDrawingContent=false):XmlStores|undefined {
  const role=profile.documentRelationships;
  const base=profile.conformance==='strict'?strict:trans;
  const isStore=(r:Relation)=>office(r.type)&&r.type.endsWith('/customXml');
  const isProps=(r:Relation)=>office(r.type)&&r.type.endsWith('/customXmlProps');
  // A declared properties part can still be reachable through a wrong
  // relationship type, even when the proper roles are missing altogether.
  if(!hasDrawingContent&&!model.relationshipSets.some(set=>set.relationships.some((r:Relation)=>isStore(r)||isProps(r)))&&
      !Object.values(model.contentTypes.overrides).includes(propertyType)&&
      !Object.values(model.contentTypes.defaults).includes(propertyType))return;
  const links=new Map(model.relationshipSets.map(set=>[set.sourcePart,set.relationships]));
  const reachable=new Set([workbook]);
  for (const path of reachable) for(const r of links.get(path)??[]) {
    if(r.targetMode==='Internal')reachable.add(itemAt(r.resolvedTarget.split(/[?#]/u), 0));
  }
  const items:Store[]=[],issues:Issue[]=[];
  const drawings=new Map<string,ReturnType<typeof drawingContentIds>>(),contents=new Set<string>();
  if(hasDrawingContent)for(const path of reachable){
    if(ooxmlContentTypeForPart(model.contentTypes,path)?.toLowerCase()===drawingType&&entries.has(path))
      drawings.set(path,drawingContentIds(entries,path,profile,links.get(path)??[],issues));
  }
  const stores=new Map<string,Store>(),properties=new Set<string>(),ids=new Set<string>(),uniqueKinds=new Set<string>();
  const issue=(partPath:string,r:Relation,reason:string,outsideWorkbook=false)=>{
    issues.push({code:'XLSX_XML_STORAGE',partPath,relationshipId:r.id,reason,...(outsideWorkbook?{outsideWorkbook:true as const}:{})});
  };
  const root=(source:string,r:Relation,token:string,type:string):XmlElement|undefined=>{
    const path=r.resolvedTarget;
    if(r.type!==role+'/'+token||r.targetMode!=='Internal'||!entries.has(path)){
      issue(source,r,'Expected internal '+token+' target matching workbook conformance');return;
    }
    if(ooxmlContentTypeForPart(model.contentTypes,path)!==type){
      issue(path,r,'Expected '+type);return;
    }
    const document=inspectXlsxPartTree(entries,path);
    const element=childOoxmlElements(document,undefined,undefined)[0];
    if(!element)issue(path,r,'Missing XML root');
    return element;
  };
  for(const {sourcePart,relationships} of model.relationshipSets)for(const link of relationships){
    if(!isStore(link))continue;
    if(sourcePart!==workbook){
      if(reachable.has(sourcePart)&&ooxmlContentTypeForPart(model.contentTypes,sourcePart)?.toLowerCase()===drawingType){
        const ids=drawings.get(sourcePart)??drawingContentIds(entries,sourcePart,profile,relationships,issues);
        drawings.set(sourcePart,ids);
        const path=link.resolvedTarget;
        const type=ooxmlContentTypeForPart(model.contentTypes,path);
        if(!ids.has(link.id)){issue(sourcePart,link,'Drawing customXml requires an explicit contentPart');continue}
        if(!type||type===propertyType||!/(?:\/|\+)xml$/iu.test(type)){
          issue(sourcePart,link,'Drawing contentPart must target XML');continue;
        }
        const element=root(sourcePart,link,'customXml',type);
        if(element){
          contents.add(path);
          const declarations=ids.get(link.id);
          items.push({kind:'contentPart',sourcePart,partPath:path,relationshipId:link.id,
            ...(declarations?.length?{declarations}:{}),
            rootName:element.name.localName,rootNamespace:element.name.namespaceUri??''});
        }
        continue;
      }
      // Some producers attach application data at package level. Keep the
      // original bytes, but do not treat this as a workbook XML store.
      issue(sourcePart,link,'customXml must originate at the workbook',!reachable.has(sourcePart));continue;
    }
    const path=link.resolvedTarget;
    const element=root(sourcePart,link,'customXml','application/xml');
    if(!element)continue;
    if(stores.has(path)){issue(path,link,'Duplicate customXml target');continue}
    const {namespaceUri:rootNamespace='',localName:rootName}=element.name;
    const schema=sharedXmlSchema(rootNamespace);
    const kind=schema==='shared-bibliography.xsd'?'bibliography':schema?'additionalCharacteristics':'customXml';
    if(kind!=='customXml'){
      const bibliography=kind==='bibliography';
      if(rootNamespace!==base+(bibliography?'/bibliography':'/characteristics')||
         rootName!==(bibliography?'Sources':'additionalCharacteristics'))issue(path,link,'Unexpected '+kind+' root');
      if(uniqueKinds.has(kind))issue(path,link,'Duplicate '+kind+' part');
      uniqueKinds.add(kind);
    }
    if(reserved(rootNamespace,'customXml')||reserved(rootNamespace,'customXmlDataProps')||reserved(rootNamespace,'additionalCharacteristics'))
      issue(path,link,'Invalid customXml storage role or vocabulary');
    const item:Store={partPath:path,relationshipId:link.id,rootName,rootNamespace,kind};
    items.push(item);stores.set(path,item);
  }
  for(const {sourcePart,relationships} of model.relationshipSets)for(const link of relationships){
    if(!office(link.type)||!reachable.has(sourcePart))continue;
    const data=stores.get(sourcePart);
    if(!isProps(link)){
      if(data)issue(sourcePart,link,'Unexpected outgoing XML storage relationship');
      continue;
    }
    if(!data){issue(sourcePart,link,'customXmlProps must originate at an XML store');continue}
    const path=link.resolvedTarget;
    const props=root(sourcePart,link,'customXmlProps',propertyType);
    if(!props)continue;
    if(properties.has(path)||data.propertiesPart){issue(path,link,'Duplicate customXmlProps binding');continue}
    properties.add(path);
    data.propertiesPart=path;
    data.propertiesRelationshipId=link.id;
    const ns=base+'/customXml';
    if(props.name.namespaceUri!==ns||props.name.localName!=='datastoreItem'){
      issue(path,link,'Expected datastoreItem in the workbook customXml namespace');continue;
    }
    const id=getOoxmlAttribute(props,ns,'itemID')?.trim();
    // External writes lowercase GUIDs in transitional custom XML properties.
    // Preserve their spelling, but compare identities case-insensitively.
    const key=id?.toUpperCase();
    if(!id||!key||!/^\{[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}$/u.test(id)
      ||(id!==key && !permitsLowercaseMapId(profile.conformance,entries,model)))
      issue(path,link,'Missing or invalid custom XML itemID');
    else if(ids.has(key))issue(path,link,'Duplicate custom XML itemID');
    else {data.itemID=id;ids.add(key)}
    data.schemaRefs=[];
    for(const list of childOoxmlElements(props,ns,'schemaRefs'))for(const ref of childOoxmlElements(list,ns,'schemaRef')){
      const uri=getOoxmlAttribute(ref,ns,'uri');
      if(uri===undefined)issue(path,link,'Missing custom XML schemaRef uri');
      else data.schemaRefs.push(uri);
    }
  }
  for(const path of contents){
    if(stores.has(path))issues.push({code:'XLSX_XML_STORAGE',partPath:path,relationshipId:'',reason:'Conflicting XML storage and drawing content roles'});
    for(const link of links.get(path)??[])if(office(link.type))issue(path,link,'Unexpected outgoing drawing content relationship');
  }
  for(const path of reachable){
    if(!properties.has(path)&&ooxmlContentTypeForPart(model.contentTypes,path)===propertyType)
      issues.push({code:'XLSX_XML_STORAGE',partPath:path,relationshipId:'',reason:'Missing customXmlProps relationship'});
    if(properties.has(path))for(const link of links.get(path)??[]){
      if(office(link.type))issue(path,link,'Unexpected outgoing XML property relationship');
    }
  }
  return {items,issues};
}

export function validateXlsxXmlStores(entries:Entries,stores:XmlStores|undefined,profile:Profile) {
  if(!stores)return;
  const issue=stores.issues.find(item=>!item.outsideWorkbook);
  if(issue)throw new Error(issue.partPath+'#'+issue.relationshipId+': '+issue.reason);
  const parts:{path:string;contentType:string}[]=[];
  for(const item of stores.items){
    if(item.kind==='additionalCharacteristics'||item.kind==='bibliography')parts.push({path:item.partPath,contentType:'application/xml'});
    if(item.propertiesPart)parts.push({path:item.propertiesPart,contentType:propertyType});
  }
  if(!parts.length)return;
  // Only validate standardized parts. schemaRef values are metadata, never
  // names of files to open, and generic XML may contain any vocabulary.
  const lowercaseIds=new Set(stores.items.filter(s=>s.itemID!==s.itemID?.toUpperCase()).map(s=>s.propertiesPart));
  const result = validateOoxmlSchema(path => {
    let tree=inspectXlsxPartTree(entries,path);
    if(lowercaseIds.has(path)){
      // Project only the validated itemID onto an XSD copy. The original
      // property part must remain unchanged in full and incremental exports.
      tree=structuredClone(tree);
      const ns=trans+'/customXml';
      const item:XmlElement|undefined=firstOoxmlElement(tree,ns,'datastoreItem');
      const id=item?.attributes.find(a=>a.name.namespaceUri===ns && a.name.localName==='itemID');
      if(id)id.value=id.value.toUpperCase();
    }
    return tree;
  }, parts, profile.conformance);
  if(result.issues.length)throw new Error(itemAt(result.issues, 0).part+': '+itemAt(result.issues, 0).detail);
  if(result.checkedParts!==parts.length)throw new Error('Missing XSD for an XLSX shared XML part');
}
