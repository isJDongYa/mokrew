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
import * as fs from 'node:fs';
import { createRequire } from 'node:module';
import { installed, packageFile } from '../../document-check.mjs';
import { engine } from './runtime.mjs';

const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { replacePdfImageUrls: images } = await installed('document/dist/canvas/images.js');
const { createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
export const canvas = createRequire(packageFile('growth.document.pdf/dist/format.js'))('@napi-rs/canvas');
const { createCanvas, Image, DOMMatrix } = canvas;

export const environmentBonds={
  requireById:id=>id==='mokrew.trait.environment.module'?{createRequire}:
    id==='mokrew.trait.environment.process'?{environment:()=>({ECHO_PDF_SYSTEM_FONT_PATHS:process.env.MOKREW_PDF_TEST_FONT_MAP})}:
    id==='mokrew.trait.environment.filesystem'?fs:undefined,
};

export async function paintPage(name,ast,pageNumber,scale,bonds=environmentBonds,inspectImage) {
  const view=reader(name,ast,{environmentBonds:bonds});
  const snapshot=await view.createPreviewSnapshot((_,key)=>'echo-resource:'+key,{pageOffset:pageNumber-1,pageLimit:1});
  const page=await images(snapshot.pages[0],async id=>{
    const resource=await view.readImageResourceBuffer(id);
    if (inspectImage) await inspectImage(resource, () => view.readOriginalImageResourceBuffer(id));
    const {buffer,mimeType}=resource;
    return 'data:'+mimeType+';base64,'+buffer.toString('base64');
  });
  const canvas=createCanvas(1,1);
  await paint({page,canvas,renderResources:snapshot.renderResources,scale,
    browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}});
  return {canvas,page};
}

export async function raster(name,ast,pageNumber,scale,bonds=environmentBonds) {
  const {canvas}=await paintPage(name,ast,pageNumber,scale,bonds);
  return canvas.toBuffer('image/png');
}
