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
import { isBox } from '@mokrew/contracts/pdf-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import { createHash } from 'node:crypto';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import { record } from '@mokrew/contracts/schema';
import { replacePdfImageUrls } from '@mokrew/document/canvas/images';
import { resourceUrl } from '@mokrew/document/native';
import { pdfPngDensity } from './scan-pages.js';
import { readPdfAgentAst } from './engine/pdfRuntime/document/pdfAgentAst.js';
import { parsePdfImageResourceId, parsePdfInlineImageResourceId } from './engine/pdfRuntime/document/pdfResourceIds.js';
import { createPdfPreviewDocumentSourceFromAst } from './engine/pdfRuntime/pdfEngine.js';

type Fields = Record<string,unknown>;
type Options = NonNullable<Parameters<typeof readPdfAgentAst>[2]>;
type Tree = Parameters<typeof readPdfAgentAst>[0];

function published(bytes: Buffer, mimeType: string, metadata: Fields) {
  return {bytes, mimeType, metadata:{...metadata,mimeType,bytes:bytes.length,sha256:createHash('sha256').update(bytes).digest('hex')}};
}

export async function extractPdfImage(ast:Tree, filename:string, options:Options, request:Fields,
  drawing:CanvasEnvironment, signal:AbortSignal) {
  signal.throwIfAborted();
  const mode=request.imageMode;
  if (typeof mode!=='string' || !['encoded','decoded','placement','page'].includes(String(mode))) throw new Error('PDF 图像提取方式无效');
  const resource=typeof request.resource==='string' ? request.resource : '';
  const parsed=parsePdfImageResourceId(resource) ?? parsePdfInlineImageResourceId(resource);
  const page=request.page ?? parsed?.pageNumber ?? 1;
  if (typeof page!=='number' || !Number.isSafeInteger(page) || page<1 || page>ast.pages.length ||
      (mode==='page' ? request.resource!==undefined : !parsed || parsed.pageNumber!==page)) {
    throw new Error('PDF 图像资源与所选页面不符');
  }
  const occurrenceId=request.occurrenceId;
  if ((mode==='placement' && (typeof occurrenceId!=='string' || !occurrenceId)) ||
      (mode!=='placement' && occurrenceId!==undefined)) throw new Error('请指定当前页面上的 PDF 图像实例');
  if (mode!=='page' && request.rect!==undefined) throw new Error('只有整页渲染可以另外指定区域');
  if ((mode==='encoded'||mode==='decoded') && (request.dpi!==undefined || request.background!==undefined))
    throw new Error('原始和解码图像保留固有分辨率，不能套用纸面背景');
  const reader=createPdfPreviewDocumentSourceFromAst(filename,ast,options,!options.readOnly);
  let rect=request.rect;
  const meta:Fields={mode,page,pageId:pdfPageAt(ast.pages,page).meta.nodeId};
  if (mode!=='page') {
    const result=record(readPdfAgentAst(ast,{scope:'objects',page,imageResource:resource,imageInstance:occurrenceId,limit:1},options));
    const match=record(isList(result.items)?result.items[0]:undefined,'当前 PDF 图像实例');
    const image=record(match.item);
    if (match.type!=='image'||image.resourceId!==resource || occurrenceId!==undefined && image.occurrenceId!==occurrenceId)
      throw new Error('所选图像不在当前 PDF 修订的页面中');
    const source=reader.readEncodedImageResourceBuffer(resource);
    Object.assign(meta,{resource,reference:source.ref,inline:source.inline,filters:image.filters,
      intrinsicWidth:image.width,intrinsicHeight:image.height,hasMask:source.hasMask,
      encodedSha256:createHash('sha256').update(source.buffer).digest('hex')});
    if (mode==='encoded') {
      return published(source.buffer,'application/octet-stream',{...meta,storage:'AST-stream-before-filters',
        includesPlacement:false,includesMask:false,background:'none'});
    }
    if (mode==='decoded') {
      const decoded=await reader.readImageResourceBuffer(resource);
      let bytes=decoded.buffer;
      if (decoded.mimeType!=='image/png') {
        const {loadImage,createCanvas}=await drawing.context();
        const bitmap=await loadImage(bytes);
        if (bitmap.width*bitmap.height>32_000_000) throw new Error('解码图像超过输出预算');
        const canvas=createCanvas(bitmap.width,bitmap.height);
        canvas.getContext('2d').drawImage(bitmap,0,0);
        bytes=canvas.toBuffer('image/png');
      }
      signal.throwIfAborted();
      return published(bytes,'image/png',{...meta,includesPlacement:false,includesMask:source.hasMask,
        width:image.width,height:image.height,background:'none',color:'sRGB'});
    }
    rect=match.rect;
    Object.assign(meta,{occurrenceId,transform:image.transform,clipCount:isList(image.hitClips)?image.hitClips.length:0,
      includesPlacement:true,includesPageContent:true,includesMask:source.hasMask});
  }
  const dpi=request.dpi ?? 144;
  const background=request.background ?? 'transparent';
  if (typeof dpi!=='number' || !Number.isFinite(dpi) || dpi<1 || dpi>2400 ||
      (background!=='white'&&background!=='transparent')) throw new Error('PDF 图像输出参数无效');
  const scale=dpi/72;
  const preview=await reader.createPreviewSnapshot(resourceUrl,{pageOffset:page-1,pageLimit:1});
  const sheet=itemAt(preview.pages, 0);
  const {width,height}=sheet;
  const area=rect ?? [0,0,width,height];
  if (!isBox(area)||area[0]>=area[2]||area[1]>=area[3] ||
    mode==='page'&&(area[0]<0||area[1]<0||area[2]>width||area[3]>height)) throw new Error('PDF 输出范围超出当前页面');
  const {renderPdfPageToCanvas,resolvePdfCanvasBitmapSize}=await import('@mokrew/document/canvas/pdfCanvasDevice');
  const bitmap=resolvePdfCanvasBitmapSize(sheet,scale);
  const x=Math.max(0,Math.floor(area[0]*scale)),y=Math.max(0,Math.floor((height-area[3])*scale));
  const tile={x,y,width:Math.min(bitmap.width,Math.ceil(area[2]*scale))-x,
    height:Math.min(bitmap.height,Math.ceil((height-area[1])*scale))-y};
  if (tile.width<=0 || tile.height<=0 || tile.width>16384 || tile.height>16384 || tile.width*tile.height>32_000_000)
    throw new Error('PDF 图像区域不可见或超过输出预算');
  const {createCanvas, Image}=await drawing.context();
  const canvas=createCanvas(1,1);
  const prepared=await replacePdfImageUrls(sheet,async id=>{
    signal.throwIfAborted();
    const image=await reader.readImageResourceBuffer(id);
    return 'data:'+image.mimeType+';base64,'+image.buffer.toString('base64');
  });
  await renderPdfPageToCanvas({canvas,
  page: prepared,
  renderResources: preview.renderResources,scale,signal,rasterTile:tile,
    browserRuntime:{window:{Image, DOMException},document:{createElement:()=>createCanvas(1,1)}}});
  signal.throwIfAborted();
  if (background==='white') {
    const ctx=canvas.getContext('2d');
    ctx.save();
    ctx.setTransform(1,0,0,1,0,0);
    ctx.globalCompositeOperation='destination-over';
    ctx.fillStyle='white';
    ctx.fillRect(0,0,canvas.width,canvas.height);
    ctx.restore();
  }
  return published(pdfPngDensity(canvas.toBuffer('image/png'),dpi),'image/png',{...meta,space:'page',rect:area,dpi,background,
    color:'sRGB',width:tile.width,height:tile.height,pixels:tile,rotation:sheet.rotation,includesPageContent:true});
}
