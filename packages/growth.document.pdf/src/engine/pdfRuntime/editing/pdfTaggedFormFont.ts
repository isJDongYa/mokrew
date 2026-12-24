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
import {isPdfStream,isPdfDict,type PdfIndirectObject,type PdfValue} from '@mokrew/document/pdf/syntax/pdfValues';
import {createHash} from 'node:crypto';
import {deflateSync} from 'node:zlib';
import {isDeepStrictEqual} from 'node:util';
import {extractPdfMetadata} from '../document/pdfMetadataStructure.js';
import type {PdfDocumentModel} from '../document/pdfDocumentModel.js';
import {packagedPdfStandardFace} from '../font/pdfSystemFonts.js';
import {pdfFontDescriptorForFont,pdfFontFileStreamForDescriptor} from '../font/pdfFontDescriptors.js';
import {buildPdfEncodingMaps} from '../font/pdfEncodingMaps.js';
import { pdfDict as dict, pdfName as name, pdfRef, pdfStream as stream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Ref=ReturnType<typeof pdfRef>;
type Bonds=import('../pdfTypes.js').PdfEnvironment;
type Plan={text:string;fontResource:PdfValue;multiline:boolean;advances:number[];quadding:number};
const packagedHeros='6ae1a09d5a940367b7aaaa91ee8bd8a2c333bfe193e7096e23f931357d62081f';

// Embed only the unmodified bundled face. A system font match or a user
// mapping (even with the same PostScript name) is not an embedding source.
function packagedFace(bonds:Bonds|undefined) {
  const material=bonds?.requireById('mokrew.trait.environment.filesystem');
  if (material && 'readFileSync' in material) {
    const face=packagedPdfStandardFace('Helvetica',material);
    if (face && face.sha256===packagedHeros && face.cffFont?.postScriptName==='TeXGyreHeros-Regular') {
      const bytes=material.readFileSync(face.path);
      if (createHash('sha256').update(bytes).digest('hex')===packagedHeros) return {face:face.cffFont,bytes};
    }
  }
  throw new Error('可访问表单所需的内嵌字体不可用，已保留原文件。');
}

function unicodeMap(codes:string[]) {
  const ranges=['/CIDInit /ProcSet findresource begin','12 dict begin','begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /FormTextUnicode def','/CMapType 2 def','1 begincodespacerange','<00> <FF>','endcodespacerange'];
  for(let i=0;i<codes.length;i+=100) {
    const block=codes.slice(i,i+100);
    ranges.push(block.length+' beginbfchar',...block,'endbfchar');
  }
  return Buffer.from([...ranges,'endcmap','CMapName currentdict /CMap defineresource pop','end','end',''].join('\n'),'ascii');
}

function writeFace(model:PdfDocumentModel,bonds:Bonds|undefined,next:()=>Ref,add:(ref:Ref,value:PdfValue)=>void) {
  const {face,bytes}=packagedFace(bonds);
  if(!face.postScriptName || !face.advanceWidth)throw new Error('可访问表单缺少字体名称或字宽。');
  const font=name(face.postScriptName);
  const encoding=name('WinAnsiEncoding');
  const {unicode}=buildPdfEncodingMaps(new Map<string, PdfIndirectObject>(),dict({Encoding:encoding}));
  const codes:string[]=[],widths:number[]=[];
  for (let c=32;c<=255;c++) {
    const char=unicode.get(c);
    const point=char?.codePointAt(0);
    const gid=point === undefined ? undefined : face.glyphIndexForCodePoint?.(point);
    const advance=gid && face.advanceWidth(gid);
    widths.push(advance || 0);
    if (advance && char) codes.push('<'+c.toString(16)+'> <'+Buffer.from(char,'utf16le').swap16().toString('hex')+'>');
  }
  const packed=deflateSync(bytes);
  const program=stream(packed,{Filter:name('FlateDecode'),Subtype:name('OpenType')});
  let resource:Ref|undefined;
  for (const {value,objectNumber,generationNumber} of model.objects.values()) {
    if (!isPdfStream(value) || value.data.length !== packed.length || !value.data.equals(packed)) continue;
    const {Length,...fields}=value.dict.entries;
    if (isDeepStrictEqual(fields,program.dict.entries)) {
      resource={kind:'ref',objectNumber,generationNumber};
      break;
    }
  }
  if (!resource) {resource=next();add(resource,program)}
  const descriptor=next(),map=next(),reference=next();
  add(descriptor,dict({Type:name('FontDescriptor'),FontName:font,Flags:32,ItalicAngle:0,StemV:80,
    FontBBox:[-529,-284,1353,1148],Ascent:1148,Descent:-284,CapHeight:729,FontFile3:resource}));
  add(map,stream(unicodeMap(codes)));
  add(reference,dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:font,FontDescriptor:descriptor,
    FirstChar:32,LastChar:255,Widths:widths,Encoding:encoding,ToUnicode:map}));
  return {reference,widths,unicode};
}

// Missing fonts in an empty widget's DA may never have been painted on input.
// Once the widget has text, its AP must be self-contained. Preserve the DA and
// AcroForm resources so fields which share the original font remain unchanged.
export function taggedFormAppearances(model:PdfDocumentModel,bonds:Bonds|undefined,next:()=>Ref,add:(ref:Ref,value:PdfValue)=>void) {
  let required:boolean|undefined, fallback:ReturnType<typeof writeFace>|undefined;
  return (plan:Plan)=>{
    if (!plan.text) return;
    required??=extractPdfMetadata(model).declarations.some(d=>d.family==='PDF/UA');
    if (!required) return;
    const font=model.resolve(plan.fontResource);
    if (!font || pdfFontFileStreamForDescriptor(model.objects,pdfFontDescriptorForFont(model.objects,isPdfDict(font)?font:null),isPdfDict(font)?font:null)) return;
    const {reference,widths,unicode}=fallback??=writeFace(model,bonds,next,add);
    const lines=plan.multiline ? plan.text.split(/\r\n?|\n/u) : [plan.text.replace(/\r\n?|\n/gu,' ')];
    plan.advances=lines.map(line=>[...line].reduce((sum,char)=>{
      const code=char.codePointAt(0);
      if(code===undefined)throw new Error('无法映射空字符。');
      const width=widths[code-32];
      if (!width || unicode.get(code)!==char) throw new Error('无法为可访问表单的所有字符生成无损外观。');
      return sum+width/1000;
    },0));
    plan.fontResource=reference;
  };
}
