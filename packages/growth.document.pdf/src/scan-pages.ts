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
import { type PdfMatrix } from './engine/pdfRuntime/pdfTypes.js';
import { itemAt, isList, numbers } from '@mokrew/contracts/field-values';
import { isMatrix, isBox } from '@mokrew/contracts/pdf-values';
import type { Pdf2DocumentEditCommand } from './engine/pdfRuntime/pdfTypes.js';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import { record } from '@mokrew/contracts/schema';
import { crc32 } from 'node:zlib';
import { zipSync } from 'fflate';
import type { createPdfPreviewDocumentSourceFromModel } from './engine/pdfRuntime/pdfEngine.js';
import { readPdfPageGeometry, pdfPageUserSpaceTransform } from './engine/pdfRuntime/geometry/pdfPageGeometry.js';
import { transformPdfOcrBox } from './engine/pdfRuntime/editing/pdfOcrTextLayer.js';
import { parsePdfImageResourceId, parsePdfInlineImageResourceId } from './engine/pdfRuntime/document/pdfResourceIds.js';
import { isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { resourceUrl } from '@mokrew/document/native';
import { adjustScan, editsScanPixels } from './scan-filters.js';
import type { ScanFilter, ScanRect, ScanScope } from './scan-filters.js';

export type ScanSource = ReturnType<typeof createPdfPreviewDocumentSourceFromModel>;
type ImageResource = { resourceId: string; name: string; transform: PdfMatrix; width: number; height: number; inPageResources: boolean };
type ImageFile = { bytes: Uint8Array; mimeType: string };
type PageRaster = (content: Record<string, unknown>, resource: (id: string) => Promise<ImageFile | undefined>,
  signal: AbortSignal, maxDimension: number, maxScale: number, whitePaper?: boolean) =>
  Promise<{ canvas: { toBuffer(mime: 'image/png'): Uint8Array } }>;

export async function scanPage(source: ScanSource, page: number) {
  if (!Number.isSafeInteger(page) || page<1 || page>source.document.pages.length) throw new RangeError('Invalid PDF scan page');
  const snapshot=await source.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1},0);
  const view=record(snapshot.pages[0]);
  const images:ImageResource[]=[];
  for (const raw of (isList(view.images) ? view.images : [])) {
    const item=record(raw);
    if (typeof item.resourceId==='string'&&typeof item.name==='string'&&isMatrix(item.transform)&&typeof item.intrinsicWidth==='number'&&typeof item.intrinsicHeight==='number') {
      images.push({resourceId:item.resourceId,name:item.name,transform:item.transform,width:item.intrinsicWidth,
        height:item.intrinsicHeight,inPageResources:item.inPageResources === true});
    }
  }
  return {snapshot,view,images};
}
function imageBox(matrix: number[]) {
  return transformPdfOcrBox([0,0,1,1],matrix);
}
function scopeInImage(region: unknown, page: Record<string,unknown>, matrix: PdfMatrix): ScanScope | undefined {
  if (region===undefined) return undefined;
  if (!isBox(region)||region[2]<=region[0]||region[3]<=region[1]) throw new TypeError('Invalid scan image selection');
  const view = transformPdfOcrBox(region, pdfPageUserSpaceTransform(readPdfPageGeometry(page)));
  const [a,b,c,d,e,f]=matrix;
  const determinant=a*d-b*c;
  if (!determinant) throw new RangeError('The scan image has no invertible placement');
  const inverse:PdfMatrix=[d/determinant,-b/determinant,-c/determinant,a/determinant,(c*f-d*e)/determinant,(b*e-a*f)/determinant];
  const [x0,y0,x1,y1]=transformPdfOcrBox(view,inverse);
  const bounds: ScanRect = [Math.max(0,x0), Math.max(0,1-y1), Math.min(1,x1), Math.min(1,1-y0)];
  if (bounds[0] >= bounds[2] || bounds[1] >= bounds[3]) throw new RangeError('The selected area must intersect the scan image');
  return {
    bounds,
    contains(x, y) {
      const horizontal = a * x + c * (1 - y) + e;
      const vertical = b * x + d * (1 - y) + f;
      return horizontal >= view[0] && horizontal <= view[2] && vertical >= view[1] && vertical <= view[3];
    },
  };
}

export async function scanCommands(source:ScanSource, canvas:CanvasEnvironment, page:number, options:ScanFilter, imageSelection:unknown,
  region:unknown, signal:AbortSignal) {
  const {view,images,snapshot}=await scanPage(source,page);
  const commands:Extract<Pdf2DocumentEditCommand,{kind:'pdf.replaceImage'|'pdf.setPageGeometry'}>[]=[];
  let originalBytes=0, outputBytes=0, removed=0;
  if (editsScanPixels(options)) {
    const rawPage=itemAt(source.document.pages, page-1);
    const table=resolvePdfValue(source.document.objects,rawPage.resources.entries.XObject);
    const width=Number(view.width), height=Number(view.height);
    const editable=images.flatMap(image=>{
      const parsed=parsePdfImageResourceId(image.resourceId);
      const target=isPdfDict(table) ? table.entries[image.name] : undefined;
      const matches=parsed && isPdfRef(target) && parsed.objectNumber===target.objectNumber && parsed.generationNumber===target.generationNumber;
      if (!image.inPageResources || !matches || image.width < 4 || image.height < 4) return [];
      const [x,y,right,top]=imageBox(image.transform);
      const area=Math.max(0,Math.min(width,right)-Math.max(0,x))*Math.max(0,Math.min(height,top)-Math.max(0,y));
      return area>0 ? [{image,area}] : [];
    });
    const selected=typeof imageSelection==='string'
      ? editable.find(item=>item.image.resourceId===imageSelection)
      : editable.sort((a,b)=>b.area-a.area)[0];
    if (!selected) throw new Error('第 '+page+' 页没有可单独校正的扫描图像。原生文字会保留。如需改变整页方向，请使用页面旋转。');
    const {image}=selected;
    const scope=options.ink==='none'?undefined:scopeInImage(region,view,image.transform);
    if (scope && images.filter(candidate => candidate.inPageResources && candidate.name === image.name
      && candidate.resourceId === image.resourceId).length > 1) {
      throw new Error('The selected image is placed more than once on this page. Choose a whole-image filter for this resource');
    }
    const original=await source.readOriginalImageResourceBuffer(image.resourceId);
    const input=await source.readImageResourceBuffer(image.resourceId);
    if (!input.mimeType.startsWith('image/')) throw new Error('The selected scan does not have a readable raster format');
    const ref=isPdfDict(table)?table.entries[image.name]:undefined;
    const stream=resolvePdfValue(source.document.objects,ref);
    const masked=isPdfStream(stream) && !!(stream.dict.entries.Mask || stream.dict.entries.SMask);
    const hidden=isList(view.textItems) && view.textItems.some(raw=>{
      const item=record(raw);
      return item.source==='ocr'||item.paintsVisibleInk===false||item.glyphOutlineStatus==='not-painted';
    });
    if(options.deskew && (masked || hidden))
      throw new Error('图片已有蒙版或隐藏文字，单独纠偏会改变配准。请使用识别增强中的纠偏，或旋转整个页面。');
    const replacement=await adjustScan(await canvas.context(),input.buffer,options,scope,signal,masked);
    originalBytes=original.storedBytes;
    outputBytes=replacement.bytes.byteLength;
    removed=replacement.removed;
    commands.push({kind:'pdf.replaceImage',pageNumber:page,imageName:image.name,resourceId:image.resourceId,
      mimeType:replacement.mimeType,dataBase64:Buffer.from(replacement.bytes).toString('base64')});
  }
  if (options.turn) {
    const rotation=(Number(view.rotation)+options.turn)%360;
    if (rotation!==0 && rotation!==90 && rotation!==180 && rotation!==270) throw new RangeError('Invalid scan page rotation');
    commands.push({kind:'pdf.setPageGeometry',pageNumber:page,rotation});
  }
  return {commands,snapshot,originalBytes,outputBytes,removed};
}

export async function renderScanPage(source:ScanSource,page:number,raster:PageRaster,signal:AbortSignal,limit=1800) {
  const {snapshot}=await scanPage(source,page);
  const {canvas}=await raster(snapshot,async id=>{
    const image=await source.readImageResourceBuffer(id);
    return {mimeType:image.mimeType,bytes:image.buffer};
  },signal,limit,2,true);
  return canvas.toBuffer('image/png');
}

const extensions: Record<string,string> = { 'image/png':'png', 'image/jpeg':'jpg', 'image/jp2':'jp2', 'image/j2c':'j2c',
  'image/jpx':'jpx', 'image/webp':'webp', 'image/tiff':'tiff' };
function safeName(value: string) {
  let name = '';
  let bytes = 0;
  const cleaned = value.replace(/[<>:"/\\|?*\x00-\x1f]/gu, '-').trim();
  for (const character of cleaned) {
    bytes += Buffer.byteLength(character, 'utf8');
    if (bytes > 170) break;
    name += character;
  }
  name = name.replace(/^[\s.]+|[\s.]+$/gu, '') || 'PDF';
  return /^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$)/iu.test(name) ? '_' + name : name;
}
// Canvas PNG encoders may emit a fixed 96 dpi. Preserve the chosen physical size in pHYs.
export function pdfPngDensity(png:Buffer,dpi:number) {
  const chunk=Buffer.alloc(21);
  chunk.writeUInt32BE(9,0);
  chunk.write('pHYs',4);
  const metre=Math.round(dpi/.0254);
  chunk.writeUInt32BE(metre,8);
  chunk.writeUInt32BE(metre,12);
  chunk[16]=1;
  chunk.writeUInt32BE(crc32(chunk.subarray(4,17)),17);
  const parts=[png.subarray(0,8)];
  for (let offset=8;offset<png.length;) {
    const type=png.toString('ascii',offset+4,offset+8);
    const end=offset+12+png.readUInt32BE(offset);
    if (type!=='pHYs') parts.push(png.subarray(offset,end));
    if (type==='IHDR') parts.push(chunk);
    offset=end;
  }
  return Buffer.concat(parts);
}

// Only for freshly encoded pages. Never alter embedded image streams.
export function pdfJpegDensity(jpeg:Buffer,dpi:number) {
  if(jpeg.length<20||jpeg.readUInt16BE(0)!==0xffd8)throw new Error('JPEG 编码失败。');
  const jfif=jpeg.readUInt16BE(2)===0xffe0&&jpeg.readUInt16BE(4)>=16&&jpeg.toString('latin1',6,11)==='JFIF\0';
  const output=jfif?jpeg:Buffer.concat([jpeg.subarray(0,2),Buffer.from('ffe000104a46494600010101000000000000','hex'),jpeg.subarray(2)]);
  output[13]=1;
  output.writeUInt16BE(dpi,14);
  output.writeUInt16BE(dpi,16);
  return output;
}

// Resource aliases and page numbers describe the placement, not the object.
function imageKey(id:string) {
  const ref=parsePdfImageResourceId(id);
  if(ref?.objectNumber)return 'object:'+ref.objectNumber+':'+ref.generationNumber;
  const inline=parsePdfInlineImageResourceId(id);
  if(inline)return 'inline:'+inline.objectNumber+':'+inline.generationNumber+':'+inline.operatorIndex;
  return id;
}

export async function exportScanImages(source:ScanSource, request:Record<string,unknown>, raster:PageRaster,signal:AbortSignal,
  render?:(page:number)=>Promise<ImageFile & {width:number;height:number}>) {
  const pages=request.pageNumbers;
  const grouping=request.imageGrouping??'resource';
  if(request.imageGrouping!==undefined&&(request.mode!=='original'||request.imageGrouping!=='resource'&&request.imageGrouping!=='occurrence'))throw new TypeError('请选择按资源或按出现位置提取原图。');
  const seen=new Set<string>();
  if (!numbers(pages)||!pages.length||pages.length>200||pages.some(page=>!Number.isSafeInteger(page)||page<1||page>source.document.pages.length)) {
    throw new RangeError('Select valid pages to export PDF images');
  }
  const template=typeof request.template==='string' ? request.template.trim() : '{name}-{page}';
  if (!template||template.length>120) throw new RangeError('Choose a filename pattern with up to 120 characters');
  const name=safeName(String(source.filePath).split(/[\\/]/u).at(-1)?.replace(/\.pdf$/iu,'') ?? 'PDF');
  const files:Record<string,Uint8Array>={};
  Reflect.setPrototypeOf(files,null);
  let total=0,index=0, fileType='';
  const selected=[...new Set(pages)];
  if(!render||request.imageFormat===undefined)selected.sort((a,b)=>a-b);
  let dimensions:{width:number;height:number}|undefined;
  for (const page of selected) {
    signal.throwIfAborted();
    let values:ImageFile[];
    if(request.mode==='original') {
      const {images}=await scanPage(source,page);
      const matches=images.filter(item=>request.resourceId===undefined || item.resourceId===request.resourceId);
      if(request.resourceId!==undefined && (pages.length!==1||typeof request.resourceId!=='string'||!matches.length))
        throw new Error('选中的图片已更改，请重新选择。');
      if (!matches.length) throw new Error('第 '+page+' 页没有可提取的图片，未导出本批文件。');
      values=[];
      for (const {resourceId:id,width,height} of matches) {
        const key=imageKey(id);
        if(grouping==='resource'&&seen.has(key))continue;
        seen.add(key);
        dimensions=index+values.length===0?{width,height}:undefined;
        if (index + values.length >= 4_000) throw new RangeError('The PDF export contains too many image files');
        signal.throwIfAborted();
        const image=await source.readOriginalImageResourceBuffer(id);
        signal.throwIfAborted();
        if (!extensions[image.mimeType]) throw new TypeError('The original image format cannot be exported from page '+page);
        total += image.buffer.byteLength;
        if (total > 96 * 1024 * 1024) throw new RangeError('The PDF image export is too large for a single download');
        values.push({mimeType:image.mimeType,bytes:image.buffer});
      }
    } else if (request.mode==='page') {
      if(render){
        const pageImage=await render(page);
        if(selected.length===1)dimensions={width:pageImage.width,height:pageImage.height};
        values=[pageImage];
      }else values=[{mimeType:'image/png',bytes:await renderScanPage(source,page,raster,signal)}];
      total += itemAt(values, 0).bytes.byteLength;
      if (total > 96 * 1024 * 1024) throw new RangeError('The PDF image export is too large for a single download');
    }
    else throw new TypeError('Choose original images or rendered PDF pages');
    for (const [occurrence,file] of values.entries()) {
      const base=safeName(template.replace(/\{(name|page|index|image)\}/gu,(_,key:'name'|'page'|'index'|'image')=>
        String(({name,page,index:index+1,image:occurrence+1})[key])));
      index++;
      const ext=extensions[file.mimeType];
      let output=base+'.'+ext;
      let suffix=2;
      while (Object.hasOwn(files,output)) {
        output=base+'-'+suffix+'.'+ext;
        suffix++;
      }
      files[output]=file.bytes;
      fileType=file.mimeType;
    }
  }
  signal.throwIfAborted();
  const names=Object.keys(files);
  if(!names.length) throw new Error('No images were found on the selected PDF pages');
  const first=itemAt(names, 0);
  const payload=names.length===1?files[first]:zipSync(files,{level:0});
  if(!payload) throw new Error('No images were found on the selected PDF pages');
  signal.throwIfAborted();
  return { name:names.length===1?first:name+'-images.zip', mimeType:names.length===1?fileType:'application/zip',
    base64:Buffer.from(payload).toString('base64'),entries:names,...dimensions };
}
