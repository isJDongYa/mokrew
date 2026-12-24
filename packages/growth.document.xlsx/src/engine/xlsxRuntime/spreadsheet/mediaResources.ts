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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import {cellImageMime,cellImageRelationship} from '../compatibility/displayImages.js';
import { crc32 } from 'node:zlib';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart,type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements,decodeOoxmlXmlSource,parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type Entries=ReadonlyMap<string,Uint8Array>;
type Model=ReturnType<typeof parseOoxmlPackageModel>;
type Role='image'|'thumbnail'|'font'|'audio'|'video'|'media';
type Item={role:Role;sourcePart:string;relationshipId:string;partPath?:string;contentType?:string;external:boolean;
  issue?:string;owner:string;uses?:number};
export type XlsxMedia={items:Item[]};

export const packageThumbnail='http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail';
const strictThumbnail=ns.strictRelationshipAttributes+'/metadata/thumbnail';
const officeTypes=[ns.relationshipAttributes,ns.strictRelationshipAttributes];
const officeRole=(type:string)=>{
  const base=officeTypes.find(prefix=>type.startsWith(prefix+'/'));
  return base?type.slice(base.length+1):undefined;
};
const msoMedia='http://schemas.microsoft.com/office/2007/relationships/media';
const rasterTypes=['image/png','image/jpeg','image/gif','image/webp'] as const;
type Raster=typeof rasterTypes[number];
const isRaster=(type:string|undefined):type is Raster=>!!type&&rasterTypes.some(mime=>type===mime);

// Check the container, including chunk bounds and integrity, without decoding
// pixels or allocating buffers proportional to the claimed image dimensions.
function png(bytes:Buffer) {
  if(bytes.length<57||bytes.toString('hex',0,8)!=='89504e470d0a1a0a'||bytes.readUInt32BE(8)!==13||
      bytes.toString('latin1',12,16)!=='IHDR'||!bytes.readUInt32BE(16)||!bytes.readUInt32BE(20))return false;
  let data=false;
  for(let i=8;i+12<=bytes.length;){
    const length=bytes.readUInt32BE(i),end=i+8+length;
    if(end+4>bytes.length||bytes.readUInt32BE(end)!==crc32(bytes.subarray(i+4,end)))return false;
    const kind=bytes.toString('latin1',i+4,i+8);
    if(kind==='IHDR'&&i!==8)return false;
    if(kind==='IDAT'&&length)data=true;
    if(kind==='IEND')return data&&!length;
    i=end+4;
  }
  return false;
}
function jpeg(bytes:Buffer) {
  if(bytes.length<10||bytes.readUInt16BE(0)!==0xffd8)return false;
  let frame=false;
  for(let i=2;i+4<=bytes.length;){
    if(bytes[i++]!==0xff)return false;
    while(bytes[i]===0xff)i++;
    const marker=bytes[i++];
    if(marker===undefined||marker===0xd9||i+2>bytes.length)return false;
    const length=bytes.readUInt16BE(i);
    if(length<2||i+length>bytes.length)return false;
    // Skip EXIF and other variable-sized segments. A signature embedded
    // inside their metadata cannot stand in for the actual frame or scan.
    if(marker>=0xc0&&marker<=0xcf&&![0xc4,0xc8,0xcc].includes(marker)){
      if(length<11||!bytes.readUInt16BE(i+5))return false;
      frame=true;
    }
    if(marker===0xda)return frame&&length>=8&&bytes.lastIndexOf(Buffer.from([0xff,0xd9]))>i+length;
    i+=length;
  }
  return false;
}
function gif(bytes:Buffer) {
  if(bytes.length<14||!/^GIF8[79]a$/u.test(bytes.toString('latin1',0,6))||
    !bytes.readUInt16LE(6)||!bytes.readUInt16LE(8))return false;
  const palette=(flags:number)=>flags&128?3*(2<<(flags&7)):0;
  let frame=false;
  for(let i=13+palette(itemAt(bytes, 10));i<bytes.length;){
    const tag=bytes[i++];
    if(tag===0x3b)return frame;
    if(tag===0x21)i++;
    else if(tag===0x2c){
      if(i+10>bytes.length||!bytes.readUInt16LE(i+4)||!bytes.readUInt16LE(i+6))return false;
      i+=10+palette(itemAt(bytes, i+8));
      if(!bytes[i])return false;
      frame=true;
    }else return false;
    while(bytes[i])i+=1+itemAt(bytes, i);
    i++;
  }
  return false;
}
function imageMatches(bytes:Buffer,type:string) {
  switch(type) {
    case 'image/png':return png(bytes);
    case 'image/jpeg':return jpeg(bytes);
    case 'image/gif':return gif(bytes);
    case 'image/bmp':return bytes.length>=26&&bytes.toString('latin1',0,2)==='BM'&&
      bytes.readUInt32LE(2)<=bytes.length&&bytes.readUInt32LE(10)>=26&&bytes.readUInt32LE(10)<bytes.readUInt32LE(2);
    case 'image/webp':return bytes.length>=20&&bytes.toString('latin1',0,4)==='RIFF'&&
      bytes.readUInt32LE(4)+8<=bytes.length&&/^WEBPVP8[ LX]$/u.test(bytes.toString('latin1',8,16))&&
      bytes.readUInt32LE(16)>=5&&bytes.readUInt32LE(16)+12<=bytes.readUInt32LE(4);
    case 'image/svg+xml':
      try {
        const tree=parseOoxmlXml(decodeOoxmlXmlSource(bytes),'spreadsheet picture');
        return childOoxmlElements(tree,'http://www.w3.org/2000/svg','svg').length===1;
      } catch {return false}
    default:return;
  }
}

// Called on demand, never while merely enumerating lazy package resources.
export function xlsxImageIssue(bytes:Uint8Array|undefined,mimeType:string|undefined) {
  if(!bytes)return 'missing-part';
  const valid=imageMatches(Buffer.from(bytes.buffer,bytes.byteOffset,bytes.byteLength),mimeType?.toLowerCase()??'');
  return valid===undefined?'unsupported-image-type':valid?undefined:'invalid-image-data';
}

function mediaRole(type:string):Role|undefined {
  if(type===packageThumbnail||officeRole(type)==='metadata/thumbnail')return 'thumbnail';
  if(type===msoMedia)return 'media';
  const role=officeRole(type);
  if(role==='image'||role==='font'||role==='audio'||role==='video')return role;
  return undefined;
}
const ooxml='application/vnd.openxmlformats-officedocument.';
const imageOwners=new Map([
  ['drawing',ooxml+'drawing+xml'],['worksheet',ooxml+'spreadsheetml.worksheet+xml'],
  // CT_Chartsheet permits a picture (§18.3.1.67). A chart part is not a
  // chartsheet. Neither it nor chartUserShapes can own a standard image.
  ['chartsheet',ooxml+'spreadsheetml.chartsheet+xml'],['vmlDrawing',ooxml+'vmldrawing'],
  ['diagramData',ooxml+'drawingml.diagramdata+xml'],['diagramLayout',ooxml+'drawingml.diagramlayout+xml'],
  ['theme',ooxml+'theme+xml'],['richValueRel','application/vnd.ms-excel.richvaluerel+xml'],
  ['rdRichValueWebImage','application/vnd.ms-excel.rdrichvaluewebimage+xml'],
  ['cellImage',cellImageMime],
  ['chartEx','application/vnd.ms-office.chartex+xml'],['diagramDrawing','application/vnd.ms-office.drawingml.diagramdrawing+xml'],
]);
const extensionOwners=new Map([
  ['http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage','rdRichValueWebImage'],
  [cellImageRelationship,'cellImage'],
  ['http://schemas.microsoft.com/office/2022/10/relationships/richValueRel','richValueRel'],
  ['http://schemas.microsoft.com/office/2014/relationships/chartEx','chartEx'],
  ['http://schemas.microsoft.com/office/2007/relationships/diagramDrawing','diagramDrawing'],
]);

const extensionNames=new Set(extensionOwners.values());

// P1 §15.2.2, .13–14, .16–17 and P2 §9. A relationship is scoped to its
// source. The same target may serve as both a graphic and a thumbnail, and
// independent owners may reuse both the target and the relationship id.
export function inspectXlsxMedia(entries:Entries,graph:Model,profile:{documentRelationships:string}):XlsxMedia|undefined {
  const items:Item[]=[];
  const owners=new Map<string,string>(),uses=new Map<string,number>();
  const thumbnailOwners=new Map<string,Item>(),outgoing=new Set<string>();
  for(const {sourcePart,relationships} of graph.relationshipSets)for(const rel of relationships){
    const role=officeRole(rel.type);
    if(role||rel.type===packageThumbnail)outgoing.add(sourcePart);
    if(rel.targetMode!=='Internal')continue;
    const path=itemAt(rel.resolvedTarget.split(/[?#]/u), 0);
    uses.set(path,(uses.get(path)??0)+1);
    // The extension catalogues are not SpreadsheetML drawings. Their image
    // consumers have their own parser and remain distinct in the AST.
    const name=extensionOwners.get(rel.type)??(role&&rel.type===profile.documentRelationships+'/'+role&&
      !extensionNames.has(role)?role:undefined);
    if(name&&imageOwners.has(name)&&imageOwners.get(name)===ooxmlContentTypeForPart(graph.contentTypes,path)?.toLowerCase())
      owners.set(path,name);
  }
  for(const {sourcePart,relationships} of graph.relationshipSets)for(const rel of relationships){
    const role=mediaRole(rel.type);
    if(!role)continue;
    const owner=sourcePart?owners.get(sourcePart)??'part':'package';
    const external=rel.targetMode==='External';
    const partPath=external?undefined:itemAt(rel.resolvedTarget.split(/[?#]/u), 0);
    const contentType=partPath?ooxmlContentTypeForPart(graph.contentTypes,partPath)?.toLowerCase():undefined;
    const item:Item={role,owner,sourcePart,relationshipId:rel.id,external,
      ...(partPath?{partPath,...optionalField('contentType', contentType),...optionalField('uses', uses.get(partPath))}:{})};
    items.push(item);
    if(role==='thumbnail'){
      const prior=thumbnailOwners.get(sourcePart);
      thumbnailOwners.set(sourcePart,item);
      if(prior){prior.issue=item.issue='duplicate-thumbnail';continue}
      if(external){item.issue='external-thumbnail';continue}
      if(rel.type!==packageThumbnail&&(rel.type!==strictThumbnail||profile.documentRelationships!==ns.strictRelationshipAttributes)){
        item.issue='thumbnail-conformance';continue;
      }
    }else if(role!=='image'){
      // Fonts belong to a Word font table or a presentation. Spreadsheet
      // drawings cannot host standard audio or video parts. Never execute,
      // install or follow these producer-specific attachments.
      item.issue='unsupported-'+role+'-owner';continue;
    }else if(!imageOwners.has(owner)){item.issue='unsupported-image-owner';continue}
    else if(rel.type!==profile.documentRelationships+'/image'){item.issue='image-conformance';continue}
    if(!partPath)continue;
    if(!entries.has(partPath))item.issue='missing-part';
    else if(!contentType?.startsWith('image/'))item.issue='non-image-content-type';
    else if(outgoing.has(partPath))item.issue='unexpected-media-relationship';
  }
  return items.length?{items}:undefined;
}

export function validateXlsxThumbnailRelationships(catalog:XlsxMedia|undefined) {
  const invalid=catalog?.items.find(item=>item.role==='thumbnail'&&item.issue);
  if(invalid)throw new Error((invalid.sourcePart||'<package>')+'#'+invalid.relationshipId+': '+invalid.issue);
}

// Callers supply an owner, not an arbitrary target path. Only a raster preview
// is exposed; unsupported image formats and corrupt bytes stay in the package.
export function xlsxThumbnail(entries:Entries,catalog:XlsxMedia|undefined,source:unknown) {
  const candidates=catalog?.items.filter(item=>item.role==='thumbnail'&&item.sourcePart===source)??[];
  const item=candidates[0];
  if(candidates.length!==1||!item?.partPath||item.issue||!isRaster(item.contentType))
    throw new Error('没有可预览的工作簿缩略图');
  const bytes=entries.get(item.partPath);
  if(!bytes||xlsxImageIssue(bytes,item.contentType))throw new Error('工作簿缩略图内容与格式不一致');
  return {section:'thumbnail' as const,mediaType:item.contentType,base64:Buffer.from(bytes).toString('base64')};
}
