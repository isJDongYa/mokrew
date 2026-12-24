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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDictValue as Dict, PdfStreamValue as Stream, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { createHash } from 'node:crypto';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { pdfPrinterMarkDetails } from './pdfPrintCropMarks.js';
import { inspectPdfPageTransparency } from './pdfPageTransparencyInspection.js';

import type { PdfPaint as Paint } from './pdfPageTransparencyInspection.js';
type Space = {family:string; components?:number; profile?:Icc; inks?:string[]; alternate?:string; named?:string};
type Icc = {ref?:string; valid:boolean; color?:string; components?:number; names?:string[]; hash?:string; deviceClass?:string};
type Intent = { id:string; outputConditionIdentifier?:string; destinationOutputProfile?:{ref?:string}; externalProfile?:{name?:string} };
type Target = {id:string; source:string; color?:string; pages:number[]; valid?:boolean};
type Issue = {code:string;passed:boolean|null;objects:string[]};
type PaintSource = {
  page:number; stream?:string; index:number; span:Paint['node']['sourceSpan']; operator:string; kind:Paint['kind']; object?:string;
};
type ColorSource = Omit<PaintSource,'span'> & {
  nodeId?:string; resource?:string; profile:Icc; declaredChannels?:number; alternate?:string;
};
const asName=(v:PdfValue|undefined)=> isPdfName(v) ? v.value : undefined;
const inside=(small:number[],big:number[])=>small.length===4 && big.length===4 && small.every(Number.isFinite) &&
  itemAt(small, 0) < itemAt(small, 2) && itemAt(small, 1) < itemAt(small, 3) && itemAt(small, 0) >= itemAt(big, 0) && itemAt(small, 1) >= itemAt(big, 1) &&
  itemAt(small, 2) <= itemAt(big, 2) && itemAt(small, 3) <= itemAt(big, 3);
const deviceNames=new Map([['G','DeviceGray'],['RGB','DeviceRGB'],['CMYK','DeviceCMYK'],['I','Indexed']]);
const channels=new Map([['GRAY',1],['RGB',3],['CMYK',4]]);

function iccInfo(document:PdfDocumentModel,value:Stream,ref?:string):Icc {
  const invalid={...(ref !== undefined && { ref }),valid:false};
  try {
    const data:Buffer=decodePdfEmbeddedStreamData(document.objects,value);
    const end=data.readUInt32BE(0), count=data.readUInt32BE(128);
    if (data.toString('latin1',36,40)!=='acsp' || end>data.length || end<132 || !count || count>(end-132)/12) return invalid;
    const color=data.toString('latin1',16,20).trim();
    const components=channels.get(color) ?? (/^[2-9A-F]CLR$/u.test(color)?Number.parseInt(itemAt(color, 0),16):0);
    const deviceClass=data.toString('latin1',12,16);
    let names:string[]|undefined;
    for(let i=0;i<count;i++){
      const tag=132+i*12, p=data.readUInt32BE(tag+4), size=data.readUInt32BE(tag+8);
      if (p<132+count*12 || p+size>end || size<8) return invalid;
      if (data.toString('latin1',tag,tag+4)!=='clrt') continue;
      if (names || size<12 || data.toString('latin1',p,p+4)!=='clrt' ||
          data.readUInt32BE(p+8)!==components || size<12+38*components) return invalid;
      // ICC.1, colorantTableType. The order is the device channel order.
      names=[];
      for(let j=0;j<components;j++){
        const offset=p+12+j*38;
        const ink=itemAt(data.toString('latin1',offset,offset+32).split('\0'), 0);
        if (!ink || ink.length===32 || names.includes(ink)) return invalid;
        names.push(ink);
      }
    }
    return {...(ref !== undefined && { ref }),color,components,deviceClass,valid:!!components && components===document.resolve(value.dict.entries.N),
      hash:createHash('sha256').update(data.subarray(0,end)).digest('hex'),...(names&&{names})};
  } catch { return invalid }
}

function paintResources(document:PdfDocumentModel){
  const refs=new Map<object,string>();
  const streams=new Map<string,Stream>();
  for(const [key,entry] of document.objects) {
    if (!isPdfStream(entry.value)) continue;
    const id=key.replace(' ',':');
    refs.set(entry.value,id);
    streams.set(id,entry.value);
  }
  const resolve=(v:PdfValue|undefined)=>document.resolve(v);
  const fields=(value:PdfValue|undefined):Dict['entries']=>{
    const result=resolve(value);
    return isPdfDict(result)?result.entries:{};
  };
  const profiles=new Map<Stream,Icc>();
  function profile(v:PdfValue|undefined):Icc {
    const stream=resolve(v);
    if(!isPdfStream(stream))return {valid:false};
    const cached=profiles.get(stream);
    if(cached)return cached;
    const decoded=iccInfo(document,stream,refs.get(stream));
    profiles.set(stream,decoded);
    return decoded;
  }
  function space(raw:PdfValue|undefined,pool:Dict,depth=0):Space {
    if (depth>8) return {family:'Unresolved'};
    const value=resolve(raw);
    const name=asName(isList(value)?resolve(value[0]):value) ?? '';
    const family=deviceNames.get(name) ?? name;
    if (isList(value)){
      if (family==='Indexed' || family==='Pattern' && value.length>1)
        return {...space(value[1],pool,depth+1),named:family};
      if (family==='ICCBased') return {family,profile:profile(value[1])};
      if (family==='Separation' || family==='DeviceN'){
        const colors=resolve(value[1]);
        const inks=(isList(colors)?colors:[colors]).map(n=>asName(resolve(n))??'');
        const alternate=space(value[2],pool,depth+1);
        return {family,inks,alternate:alternate.family,...(alternate.profile&&{profile:alternate.profile})};
      }
      return {family:family||'Unresolved'};
    }
    const colors=fields(pool?.entries.ColorSpace);
    const device=['DeviceGray','DeviceRGB','DeviceCMYK'].includes(family);
    const key=device?family.replace('Device','Default'):family;
    if(key && Object.hasOwn(colors,key)) return {...space(colors[key],pool,depth+1),named:key};
    return {family:device?family:'Unresolved'};
  }

  return {refs,streams,resolve,fields,profile,space};
}

// Report only actual paint operations, including profile use inside a Form.
// A named resource alone is not evidence that a page uses the profile.
export function inspectPdfSourceProfiles(document:PdfDocumentModel,signal?:AbortSignal){
  const {refs,streams,space,resolve,fields}=paintResources(document);
  const sources:ColorSource[]=[],incomplete:number[]=[];
  for(const page of document.getPages()){
    signal?.throwIfAborted();
    const scan=inspectPdfPageTransparency(document,page,signal,undefined,(event:Paint)=>{
      const color=space(event.space,event.pool),profile=color.profile;
      if(!profile)return;
      const {operator,operands,nodeId}=event.node;
      const objectKey=operator==='Do'?'XObject':operator==='sh'?'Shading':undefined;
      const resource=objectKey?asName(operands[0]):color.named;
      const raw=resource&&objectKey?fields(event.pool.entries[objectKey])[resource]:undefined;
      const object=isPdfRef(raw)?raw.objectNumber+':'+raw.generationNumber:event.object&&refs.get(event.object);
      const entries=profile.ref&&streams.get(profile.ref)?.dict.entries;
      const count=entries?resolve(entries.N):undefined;
      const alternate=entries?asName(resolve(entries.Alternate)):undefined;
      sources.push(omitUndefined({page:page.pageNumber,stream:refs.get(event.stream),index:event.index,operator,nodeId,object,
        kind:event.kind,resource,profile,declaredChannels:typeof count==='number'?count:undefined,alternate}));
    });
    if(scan.unresolved)incomplete.push(page.pageNumber);
  }
  return {sources,incomplete};
}

export function inspectPdfPrintContent(document:PdfDocumentModel,edition:string,base:string,
    targets:Target[],intents:Intent[],signal?:AbortSignal) {
  const {refs,streams,resolve,fields,profile,space}=paintResources(document);
  const legacy=base==='PDF/X-1a' || base==='PDF/X-1';
  const violations:string[]=[], dependencies:string[]=[], unmapped:string[]=[], boxes:string[]=[], misaligned:string[]=[];
  const pageReports: {
    page:number; target?:string; paints:(PaintSource & {color:Space;problems:string[]})[];
    references:(PaintSource & {file?:string;embedded:boolean;targetPage?:PdfValue})[];
    incomplete:boolean; transparency:ReturnType<typeof inspectPdfPageTransparency>;
    mediaBox:number[]; cropBox:number[]; trimBox?:number[]; artBox?:number[]; bleedBox?:number[];
    marks:ReturnType<typeof pdfPrinterMarkDetails>[];
  }[]=[];
  const byPage=new Map(targets.flatMap(t=>t.pages.map(p=>[p,t] as const)));
  const details=intents.map(intent=>{
    const ref=intent.destinationOutputProfile?.ref;
    return {id:intent.id,condition:intent.outputConditionIdentifier,icc:ref?profile(streams.get(ref)):undefined,
      external:intent.externalProfile?.name};
  });
  for (const page of document.getPages()) {
    signal?.throwIfAborted();
    const n=page.pageNumber, target=byPage.get(n);
    const output=details.find(item=>item.id===target?.id);
    const paints:(PaintSource & {color:Space;problems:string[]})[]=[];
    const references:(PaintSource & {file?:string;embedded:boolean;targetPage?:PdfValue})[]=[];
    let incomplete=false;
    const trim=page.dict.entries.TrimBox!==undefined, art=page.dict.entries.ArtBox!==undefined;
    const boundary=trim?page.trimBox:page.artBox;
    const bleed=page.dict.entries.BleedBox===undefined?page.cropBox:page.bleedBox;
    if (trim===art || !boundary || !bleed || !inside(boundary,bleed) || !inside(bleed,page.cropBox)
        || !inside(page.cropBox,page.mediaBox)) boxes.push(String(n));
    const annotations=resolve(page.dict.entries.Annots);
    const marks: ReturnType<typeof pdfPrinterMarkDetails>[]=[];
    for(const annotation of isList(annotations)?annotations:[]){
      const entry=fields(annotation);
      if (asName(resolve(entry.Subtype))!=='PrinterMark' || !(Number(resolve(entry.F))&4)) continue;
      const resolved=resolve(annotation);
      if (!isPdfDict(resolved)) continue;
      const mark=pdfPrinterMarkDetails(document,resolved,page);
      marks.push(mark);
      const finished = mark.linkedBoxes?.find(box=>box.name===(trim?'TrimBox':'ArtBox'));
      const detached = mark.markName==='CropMarks' && (!finished?.alignedEdges.length || finished.position==='inside');
      if (!mark.rectangle || !inside(mark.rectangle,page.mediaBox) || detached) misaligned.push(String(n));
    }
    if (target?.source==='external') dependencies.push([n,target.id,output?.external ?? 'ICC'].join(' · '));
    function observe(event:Paint) {
      if (paints.length+references.length>=4096) { incomplete=true; return }
      const object=event.object && refs.get(event.object);
      const source={page:n,...optionalField('stream', refs.get(event.stream)),index:event.index,span:event.node.sourceSpan,
        operator:event.node.operator,kind:event.kind,...(object !== undefined && { object })};
      const location=[n,source.stream,event.index,source.operator,object].filter(x=>x!==undefined).join(' · ');
      if (event.kind==='reference'){
        const reference=fields(event.object && 'dict' in event.object ? event.object.dict.entries.Ref : undefined);
        const spec=fields(reference.F), path=resolve(spec.UF??spec.F??reference.F);
        const file=typeof path==='string'?path.slice(0,256):undefined;
        const embedded=fields(spec.EF);
        const available=isPdfStream(resolve(embedded.UF??embedded.F));
        references.push({...source,...(file !== undefined && { file }),embedded:available,...optionalField('targetPage', resolve(reference.Page))});
        if (!available) dependencies.push(location+' · '+(file??'Ref'));
        return;
      }
      const color=space(event.space,event.pool);
      const icc=color.profile;
      const problems:string[]=[];
      if (icc && !icc.valid) problems.push('invalid-icc');
      if (color.family==='Unresolved') incomplete=true;
      else if (legacy && (!['DeviceGray','DeviceCMYK','Separation','DeviceN'].includes(color.family)
          || color.alternate && !['DeviceGray','DeviceCMYK'].includes(color.alternate))) problems.push('process-color');
      else if (color.family==='DeviceRGB' || color.family==='DeviceCMYK') {
        if (!target?.color) incomplete=true;
        else if (target.color!==color.family.substring(6)) problems.push('device-mismatch');
      }
      if (base==='PDF/X-5n' && color.family==='DeviceN'){
        const inks=output?.icc?.names;
        if (!inks || !color.inks || inks.length!==color.inks.length || inks.some((ink,i)=>ink!==color.inks?.[i]))
          unmapped.push(location);
      }
      if (problems.length) violations.push(location+' · '+color.family);
      paints.push({...source,color,problems});
    }
    const transparency=inspectPdfPageTransparency(document,page,signal,undefined,observe);
    if (transparency.unresolved) incomplete=true;
    pageReports.push(omitUndefined({page:n,target:target?.id,paints,references,incomplete,transparency,
      mediaBox:page.mediaBox,cropBox:page.cropBox,trimBox:trim?page.trimBox:undefined,
      artBox:art?page.artBox:undefined,bleedBox:bleed,marks}));
  }
  const report=(code:string,objects:string[],uncertain=false):Issue=>({
    code,passed:objects.length?false:uncertain?null:true,objects:objects.slice(0,80),
  });
  const pressChecks=[
    report('pdfx-painted-color',violations,pageReports.some(p=>p.incomplete)),
    report('pdfx-boundaries',boxes),
    report('pdfx-printer-marks',misaligned,!pageReports.some(p=>p.marks.length)),
    report('pdfx-dependencies',dependencies),
  ];
  const version=effectivePdfVersion(document);
  const year=edition.split(':')[1];
  const ceiling=year==='2001'||year==='2002'?'1.3':year==='2003'?'1.4':undefined;
  if (ceiling) pressChecks.push(report('pdfx-version-limit',Number(version)>Number(ceiling)?[String(version),ceiling]:[]));
  if (legacy || base==='PDF/X-3') pressChecks.push(report('pdfx-opaque',
    pageReports.filter(p=>p.transparency.containsTransparency).map(p=>String(p.page)),
    pageReports.some(p=>p.transparency.containsTransparency===null)));
  if (base==='PDF/X-5n') pressChecks.push(report('pdfx-inks',unmapped,
    !pageReports.some(p=>p.paints.some(item=>item.color.family==='DeviceN'))));
  return {edition,pressChecks,press:{version,ceiling,intents:details,pages:pageReports}};
}
