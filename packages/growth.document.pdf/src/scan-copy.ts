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
import { numbers } from '@mokrew/contracts/field-values';
import type { ScanImage } from '@mokrew/contracts/document-engine';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import type { imageRecognition, OcrLine } from '@mokrew/document/canvas/image-recognition';
import { compilePdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';
import { previewPdfDocumentAstCommand } from './engine/pdfRuntime/editing/pdfDocumentSession.js';
import { createScanPdfAst } from './scan-compose.js';

type Rendered={bytes:Uint8Array;width:number;height:number};
type Recognition=ReturnType<typeof imageRecognition>;

// Seed a new tree from the exact visible pixels. Text, when requested,
// is recognized from those pixels, never copied from the original streams.
export async function rasterPdfCopy(drawing:CanvasEnvironment,ocr:Recognition,request:Record<string,unknown>,
  name:string,dpi:number,count:number,render:(page:number)=>Promise<Rendered>,signal:AbortSignal) {
  const {pageNumbers,textLayer}=request;
  if(!numbers(pageNumbers)||!pageNumbers.length||pageNumbers.length>64
    ||new Set(pageNumbers).size!==pageNumbers.length
    ||pageNumbers.some(n=>!Number.isSafeInteger(n)||n<1||n>count))
    throw new RangeError('扫描版 PDF 需选择 1 至 64 个不重复的页面。');
  if(typeof textLayer!=='boolean')throw new TypeError('请选择是否添加识别文字层。');
  const images:ScanImage[]=[];
  const layers:{pageNumber:number;runs:OcrLine[]}[]=[];
  let size=0;
  for(const page of pageNumbers){
    signal.throwIfAborted();
    const {bytes,width,height}=await render(page);
    size+=bytes.byteLength;
    if(size>96*1024*1024)throw new RangeError('扫描图像过大，请降低分辨率或减少页数。');
    images.push({name:'page-'+page+'.png',bytes});
    if(textLayer){
      const runs=await ocr.recognize(bytes,[],[0,0,width*72/dpi,height*72/dpi],signal);
      if(runs.length)layers.push({pageNumber:images.length,runs});
    }
  }
  signal.throwIfAborted();
  if(textLayer&&!layers.length)throw new Error('未识别到文字。可以重试识别或改为仅图像。');
  const tree=await createScanPdfAst(drawing,images,name,{paper:'image',orientation:'auto',margin:0,dpi},signal);
  const output=layers.length?previewPdfDocumentAstCommand(tree,{operation:'writeOcrTextLayer',pages:layers}):tree;
  signal.throwIfAborted();
  const pdf=compilePdfDocumentAst(output,{mode:'full'});
  signal.throwIfAborted();
  return {name,mimeType:'application/pdf',entries:[name],base64:pdf.toString('base64'),
    pages:images.length,recognized:layers.map(item=>item.pageNumber)};
}
