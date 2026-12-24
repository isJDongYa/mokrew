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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { ooxmlContentTypeForPart,type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { parseOoxmlXml,decodeOoxmlXmlSource } from '@mokrew/document/opc/ooxml/xmlAst';
import type { XmlElement } from './xmlMappedFields.js';

// Read-only Analysis Services backup metadata. Only the internal directory,
// log and the named script/dimension XML files are interpreted. Neither
// command text nor partition data is returned to a caller.
const engine='http://schemas.microsoft.com/analysisservices/2003/engine';
const signature='\ufeffSTREAM_STORAGE_SIGNATURE_)!@#$%^&*(';
const budget=16*1024*1024;
const children=(e:XmlElement|undefined,local:string,uri='')=>e?.children.filter((node):node is XmlElement=>
  node.kind==='element'&&node.name.namespaceUri===uri&&node.name.localName===local)??[];
const one=(e:XmlElement|undefined,local:string,uri='')=>children(e,local,uri)[0];
const text=(e:XmlElement|undefined,key:string,uri='')=>one(e,key,uri)?.children.map(n=>
  n.kind==='text'||n.kind==='cdata'?n.value:'').join('');
function xml(raw:string,name:string,uri='') {
  const root=(parseOoxmlXml(raw,'model metadata').children).find(n=>n.kind==='element');
  if(!root||root.name.localName!==name||root.name.namespaceUri!==uri)throw new Error('model-xml');
  return root;
}
function number(e:XmlElement,key:string) {
  const raw=text(e,key);
  if(!raw||!/^\d+$/u.test(raw)||!Number.isSafeInteger(Number(raw)))throw new Error('model-size');
  return Number(raw);
}
function span(data:Buffer,offset:number,len:number) {
  if(len<0||offset<0||offset+len>data.length)throw new Error('model-offset');
  return data.subarray(offset,offset+len);
}

// Each compressed metadata stream uses independent 4 KiB LZ77 blocks.
// Bounds are checked against both the directory size and the declared
// block size before expanding any match (including overlapping matches).
function metadata(source:Buffer,expected:number,compressed:boolean) {
  if(!compressed){
    if(source.length!==expected)throw new Error('model-length');
    return source;
  }
  const dest=Buffer.alloc(expected);
  let pos=0,start=0;
  while(pos<source.length){
    const size=source.readUInt16LE(pos),packed=source.readUInt16LE(pos+2);
    if(!size||size>4096||!packed||start+size>expected)throw new Error('model-block');
    const block=span(source,pos+4,packed);
    pos+=4+packed;
    if(packed===size)block.copy(dest,start);
    else{
      let i=0,t=0,flags=0,bits=0,nibble:number|undefined;
      while(t<size){
        if(!bits){flags=block.readUInt32LE(i);i+=4;bits=32}
        if(!(flags&(1<<--bits))){
          dest[start+t++]=block.readUInt8(i++);
          continue;
        }
        const code=block.readUInt16LE(i);
        i+=2;
        const distance=(code>>3)+1;
        let length=code&7;
        if(length===7){
          if(nibble===undefined){
            const pair=block.readUInt8(i++);
            nibble=pair>>4;
            length=pair&15;
          }else{length=nibble;nibble=undefined}
          if(length===15){
            length=block.readUInt8(i++);
            if(length===255){
              length=block.readUInt16LE(i)-22;
              i+=2;
              if(length<255)throw new Error('model-length');
            }
            length+=15;
          }
          length+=7;
        }
        length+=3;
        if(distance>t||t+length>size)throw new Error('model-distance');
        for(let j=0;j<length;j++,t++)dest[start+t]=itemAt(dest, start+t-distance);
      }
      if(i!==packed)throw new Error('model-trailing-data');
    }
    start+=size;
  }
  if(start!==expected)throw new Error('model-stream');
  return dest;
}

function* definitions(data:Buffer) {
  const prefix=span(data,0,4096).toString('utf16le').replace(/\0+$/u,'');
  if(!prefix.startsWith(signature))throw new Error('model-signature');
  const header=xml(prefix.slice(signature.length),'BackupLog');
  if(text(header,'EncryptionFlag')!=='false'||text(header,'Fault')!=='false')throw new Error('model-unsupported');
  const offset=number(header,'m_cbOffsetHeader'),len=number(header,'DataSize');
  if(offset<4096||len>budget)throw new Error('model-directory');
  const directory=xml(span(data,offset,len).toString('utf16le'),'VirtualDirectory');
  const records=children(directory,'BackupFile');
  if(records.length!==number(header,'Files'))throw new Error('model-count');
  const blocks=new Map<string,Buffer>();
  const trailer=text(header,'ErrorCode')==='true'?4:0;
  for(const rec of records){
    if(text(rec,'Delete')==='true')continue;
    const key=text(rec,'Path'),size=number(rec,'Size'),position=number(rec,'m_cbOffsetHeader');
    if(!key||blocks.has(key)||position<4096||position+size>offset)throw new Error('model-directory');
    blocks.set(key,span(data,position,size-trailer));
  }
  const bytes=blocks.get('LOG');
  if(!bytes||bytes.length>budget)throw new Error('model-log');
  const log=xml(decodeOoxmlXmlSource(bytes),'BackupLog');
  let total=0;
  for(const group of children(one(log,'FileGroups'),'FileGroup')){
    for(const file of children(one(group,'FileList'),'BackupFile')){
      const suffix=/\.(scr|dim)\.xml$/iu.exec(text(file,'Path')??'')?.[1]?.toLowerCase();
      if(!suffix)continue;
      const key=text(file,'StoragePath'),length=number(file,'Size');
      const payload=key&&blocks.get(key);
      total+=length;
      if(!payload||total>budget)throw new Error('model-metadata');
      const raw=metadata(payload,length,text(header,'ApplyCompression')==='true');
      const load=xml(decodeOoxmlXmlSource(raw),'Load',engine);
      const role=suffix==='scr'?'MdxScript':'Dimension';
      const node=one(one(load,'ObjectDefinition',engine),role,engine);
      if(!node)throw new Error('model-definition');
      yield {role,node};
    }
  }
}

// MS-XLSX §2.1.6.1–2 extends the annotations of two different object
// classes. Never infer a measure from a script or an unrelated Name node.
const aggregates=['SUM','MAX','COUNTA','AVERAGE','STDEV.S','STDEV.P','VAR.S','DISTINCTCOUNT'];
type Command={script:string;ordinal:number;type?:string;name?:string;fullName?:string;table?:string;column?:string;
  aggregation?:string;application?:string;issues:string[];shortColumnId?:string};
type Attribute={table:string;column:string;columnId:string;shortColumnId:string};
export type ModelMetadata={state:'inspected'|'opaque';commands:Command[];attributes:Attribute[]};
function annotations(element:XmlElement) {
  const result=new Map<string,string>();
  for(const annotation of children(one(element,'Annotations',engine),'Annotation',engine)){
    const key=text(annotation,'Name',engine);
    const value=text(annotation,'Value',engine);
    if(key&&value!==undefined)result.set(key,value);
  }
  return result;
}
function read(data:Buffer):ModelMetadata {
  const commands:Command[]=[],attributes:Attribute[]=[];
  for(const {role,node} of definitions(data)){
    if(role==='Dimension'){
      const table=text(node,'Name',engine)??text(node,'ID',engine)??'';
      for(const element of children(one(node,'Attributes',engine),'Attribute',engine)){
        const shortColumnId=annotations(element).get('ShortColumnId');
        if(shortColumnId===undefined)continue;
        const columnId=text(element,'ID',engine)??'';
        attributes.push({table,columnId,column:text(element,'Name',engine)??columnId,shortColumnId});
      }
    }else{
      const script=text(node,'ID',engine)??'';
      for(const [ordinal,element] of children(one(node,'Commands',engine),'Command',engine).entries()){
        const ann=annotations(element);
        if(!['Type','Name','Table','Column','Application','Aggregation'].some(key=>ann.has(key)))continue;
        const type=ann.get('Type'),name=ann.get('Name'),table=ann.get('Table'),column=ann.get('Column');
        const aggregation=ann.get('Aggregation'),application=ann.get('Application');
        const issues:string[]=[];
        if(type!==undefined&&!['Implicit','Explicit'].includes(type))issues.push('invalid-Type');
        if(type==='Implicit')for(const key of ['Name','Table','Column','Application'])
          if(!ann.has(key))issues.push('missing-'+key);
        if(aggregation!==undefined&&(type!=='Implicit'||!aggregates.some(op=>aggregation===op+'('+table+'.'+column+')')))
          issues.push('invalid-Aggregation');
        // Some producers use FullName and a short function token. Report
        // those literally without substituting them for the required values.
        commands.push(omitUndefined({script,ordinal,type,name,fullName:ann.get('FullName'),table,column,aggregation,application,issues}));
      }
    }
  }
  const columns=new Map<string,string|undefined>();
  for(const attr of attributes){
    const key=JSON.stringify([attr.table,attr.column]);
    columns.set(key,columns.has(key)?undefined:attr.shortColumnId);
  }
  for(const command of commands){
    const short=columns.get(JSON.stringify([command.table,command.column]));
    if(short!==undefined)command.shortColumnId=short;
  }
  return {state:'inspected',commands,attributes};
}
const cache=new WeakMap<Uint8Array,ModelMetadata>();
function modelMetadata(bytes:Uint8Array) {
  let result=cache.get(bytes);
  if(result)return result;
  try{result=read(Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength))}
  catch{result={state:'opaque',commands:[],attributes:[]}}
  cache.set(bytes,result);
  return result;
}

export const dataModelType='application/vnd.openxmlformats-officedocument.model+data';
type ModelSource={sourcePart:string;relationshipId:string;relationshipType:string};
export type ModelPart=ModelMetadata&{partPath:string;references:ModelSource[]};
export function inspectModelParts(entries:ReadonlyMap<string,Uint8Array>,graph:ReturnType<typeof parseOoxmlPackageModel>){
  // §2.1.6 identifies a model by declared MIME. No /model suffix or
  // directory convention identifies a model in place of this declaration.
  const matches=(v:unknown)=>typeof v==='string'&&v.toLowerCase()===dataModelType;
  if(!Object.values(graph.contentTypes.overrides).some(matches)&&!Object.values(graph.contentTypes.defaults).some(matches))return;
  const parts=new Map<string,ModelPart>();
  for(const path of entries.keys()){
    if(!matches(ooxmlContentTypeForPart(graph.contentTypes,path)))continue;
    const value=entries.get(path);
    if(value)parts.set(path,{partPath:path,references:[],...modelMetadata(value)});
  }
  for(const {sourcePart,relationships} of graph.relationshipSets)for(const link of relationships){
    if(link.targetMode!=='Internal')continue;
    const target=parts.get(link.resolvedTarget);
    if(target)target.references.push({sourcePart,relationshipId:link.id,relationshipType:link.type});
  }
  return parts.size?[...parts.values()]:undefined;
}
