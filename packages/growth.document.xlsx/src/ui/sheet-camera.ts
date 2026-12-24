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
import { isSheetRecord, numericFields, recordsOf } from './sheet-inputs.js';
import { element } from '@mokrew/workbench/ui/elements';
import { object, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { resolveSheetPaper, isSheetPaper } from './sheet-print-view.js';
import { renderOfficeChart } from './sheet-chart-render.js';
import { paintWorksheetPicture,paintWorksheetShape,worksheetGroupPicture,worksheetMemberImages } from './sheet-drawing-source.js';
import { paintSavedSlicer } from './sheet-slicer.js';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';

export type SheetCameraPage = Parameters<typeof resolveSheetPaper>[0] & {
  source: string;
  cameraDrawings: {x:number;y:number;width:number;height:number;drawing:Fields}[];
};

function isCameraPage(value: unknown): value is SheetCameraPage {
  return isSheetRecord(value) && typeof value.source === 'string'
    && recordsOf(value.cameraDrawings, item => numericFields(item,'x','y','width','height') && isSheetRecord(item.drawing))
    && isSheetPaper(value);
}

export function cameraPage(value: unknown) {
  if (!isCameraPage(value)) throw new Error('Invalid worksheet camera image');
  return value;
}

export async function renderSheetCamera(page:SheetCameraPage,pictureUrl:(id:string)=>Promise<string>):Promise<HTMLElement> {
  const result=await resolveSheetPaper(page,pictureUrl);
  result.classList.add('worksheet-camera-surface');
  result.style.backgroundColor='#fff';
  result.setAttribute('data-camera-source',page.source);
  const graphics=await Promise.all(page.cameraDrawings.map(async ({x,y,width,height,drawing})=>{
    const frame=element('div','worksheet-camera-object');
    Object.assign(frame.style,{position:'absolute',left:x+'px',top:y+'px',width:width+'px',height:height+'px',overflow:'hidden'});
    const id=stringValue(drawing.resourceId);
    if (drawing.chart) {
      const canvas=renderOfficeChart(object(drawing.chart));
      Object.assign(canvas.style,{width:'100%',height:'100%'});
      frame.append(canvas);
    } else if (id) {
      const image=element('img');
      image.src=await pictureUrl(id).catch(()=> '');
      Object.assign(image.style,{position:'absolute',width:'100%',height:'100%',objectFit:'fill'});
      frame.append(paintWorksheetPicture(drawing,image));
    } else if (drawing.tree) {
      const members=new Set(worksheetMemberImages(object(drawing.tree)));
      const images=new Map(await Promise.all([...members].map(async id=>[id,await pictureUrl(id).catch(()=>'')] as const)));
      frame.append(paintWorksheetShape(object(drawing.tree),undefined,{width,height},worksheetGroupPicture(images)));
    } else if (drawing.slicer) {
      frame.append(paintSavedSlicer(object(drawing.slicer),(_chinese,english)=>english));
    }
    frame.dataset.drawingName=stringValue(drawing.name);
    return frame;
  }));
  result.append(...graphics);
  return result;
}

export async function captureSheetCamera(page:SheetCameraPage,pictureUrl:(id:string)=>Promise<string>,signal:AbortSignal):Promise<Uint8Array> {
  const source=await renderSheetCamera(page,pictureUrl);
  const frame=element('div');
  frame.setAttribute('aria-hidden','true');
  Object.assign(frame.style,{position:'fixed',left:'-10000px',top:'0',width:page.width+'px',height:page.height+'px',pointerEvents:'none'});
  frame.append(source);
  document.body.append(frame);
  try {
    await document.fonts.ready;
    signal.throwIfAborted();
    const blob=await exportOfficeObjectImage(source,frame);
    signal.throwIfAborted();
    return new Uint8Array(await blob.arrayBuffer());
  } finally { frame.remove() }
}
