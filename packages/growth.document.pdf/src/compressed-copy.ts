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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type {CanvasEnvironment} from '@mokrew/contracts/environment';
import {createPdfImageEncodingContext} from './engine/pdfRuntime/content/pdfStreamContexts.js';
import {applyPdfDocumentAstMutation,parsePdfDocumentAst} from './engine/pdfRuntime/document/pdfDocumentAst.js';
import {compilePdfDocumentAst,serializePdfDocumentAst} from './engine/pdfRuntime/document/pdfDocumentCompiler.js';
import {pdfImageDefinitionUses} from './engine/pdfRuntime/editing/pdfImageDefinition.js';
import {compressPdfImageSamples} from './engine/pdfRuntime/editing/pdfPngImport.js';
import {pdfName,pdfStream} from '@mokrew/document/pdf/syntax/pdfObjectValues';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';

const allowed=new Set(['Type','Subtype','Name','Width','Height','ColorSpace','BitsPerComponent','Filter','DecodeParms',
  'Length','Interpolate','Intent']);
const filters=new Set(['ASCII85Decode','ASCIIHexDecode','FlateDecode','LZWDecode','RunLengthDecode']);
type Ast=ReturnType<typeof parsePdfDocumentAst>;

function reduce(raw:Uint8Array | Uint8ClampedArray,width:number,height:number,stride:number,signal:AbortSignal) {
  const w=Math.ceil(width/2),h=Math.ceil(height/2);
  const rgb=Buffer.alloc(w*h*3);
  for(let y=0;y<h;y++) {
    signal.throwIfAborted();
    for(let x=0;x<w;x++){
      const a=(y*2*width+x*2)*stride,b=a+(x*2+1<width?stride:0);
      const row=y*2+1<height?width*stride:0;
      for(let i=0;i<3;i++)rgb[(y*w+x)*3+i]=Math.round((itemAt(raw, a+i)+itemAt(raw, b+i)+itemAt(raw, a+row+i)+itemAt(raw, b+row+i))/4);
    }
  }
  return {width:w,height:h,rgb};
}

// Only page resources with a fully resolved ownership graph can be resampled.
// Never touch appearance streams, embedded files, masks or the source revision.
export async function compressedPdfCopy(ast:Ast,quality:unknown,drawing:CanvasEnvironment,signal:AbortSignal) {
  if (quality!=='lossless'&&quality!=='half')throw new Error('请选择保真或降低图像分辨率。');
  signal.throwIfAborted();
  const before=serializePdfDocumentAst(ast).length;
  const context=createPdfImageEncodingContext(ast.model.objects,undefined,undefined);
  const objects: Array<import('@mokrew/document/pdf/syntax/pdfValues').PdfDocumentMutation['objects'][number]>=[];
  let skipped=0,reduced=0;
  for(const {objectNumber,generationNumber,value} of ast.model.objects.values()){
    signal.throwIfAborted();
    if(!isPdfStream(value)||pdfNameValue(value.dict.entries.Subtype)!=='Image')continue;
    const ref={kind:'ref' as const,objectNumber,generationNumber};
    const e=value.dict.entries;
    const width=ast.model.resolve(e.Width),height=ast.model.resolve(e.Height);
    const filter=context.imageFilters(value.dict);
    const chain=(isList(filter)?filter:filter?[filter]:[]).map(pdfNameValue);
    const jpeg=chain.at(-1)==='DCTDecode';
    if(pdfNameValue(e.ColorSpace)!=='DeviceRGB'||e.BitsPerComponent!==8||Object.keys(e).some(k=>!allowed.has(k))
      ||typeof width!=="number"||typeof height!=="number"
      ||!Number.isSafeInteger(width)||!Number.isSafeInteger(height)||width<1||height<1||width*height>30_000_000
      || (jpeg?chain.slice(0,-1):chain).some(f=>!filters.has(f??'')) || jpeg&&e.DecodeParms!==undefined){
      skipped++;
      continue;
    }
    try {
      if(!pdfImageDefinitionUses(ast.model,ref).length){skipped++;continue}
    } catch {
      skipped++;
      continue;
    }
    const downsample=quality==='half'&&width>=2&&height>=2;
    let data: Buffer | Uint8ClampedArray=context.decodeStream(value,{withoutLastFilter:jpeg});
    const entries={...e};
    delete entries.Length;
    delete entries.DecodeParms;
    if (!jpeg && data.length!==width*height*3)throw new Error('图像像素长度与声明不符，未生成副本。');
    if(downsample) {
      if(jpeg) {
        const {loadImage,createCanvas}=await drawing.context();
        const image=await loadImage(Buffer.from(data));
        if(image.width!==width||image.height!==height)throw new Error('JPEG 尺寸与页面资源不符。');
        const source=createCanvas(width,height).getContext('2d');
        source.drawImage(image,0,0);
        data=source.getImageData(0,0,width,height).data;
      }
      const smaller=reduce(data,width,height,jpeg?4:3,signal);
      entries.Width=smaller.width;
      entries.Height=smaller.height;
      data=smaller.rgb;
      reduced++;
    }
    if(jpeg&&!downsample)entries.Filter=pdfName('DCTDecode');
    else {
      entries.Filter=pdfName('FlateDecode');
      data=compressPdfImageSamples(data);
    }
    if(!downsample&&data.length>=value.data.length)continue;
    objects.push({ref,value:pdfStream(data,entries)});
  }
  signal.throwIfAborted();
  const draft=objects.length?applyPdfDocumentAstMutation(ast,{objects}):ast;
  const bytes=compilePdfDocumentAst(draft,{mode:'full'});
  const verified=parsePdfDocumentAst(bytes);
  if(verified.pages.length!==ast.pages.length||verified.model.objectReferences.unresolved.length) {
    throw new Error('压缩副本的页数或对象引用未通过复核。');
  }
  signal.throwIfAborted();
  return {bytes,compression:{quality,before,after:bytes.length,processed:objects.length,reduced,skipped}};
}
