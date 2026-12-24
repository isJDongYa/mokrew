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
import type { SourceCommand } from './sheet-workbench.js';
import { sheetAxes, sheetDrawingBox } from '@mokrew/document/sheet-layout';
import { itemAt, object, stringValue, type Fields } from '@mokrew/contracts/field-values';

type Axes=ReturnType<typeof sheetAxes>;
export const arrangementActions=[
  ['left','左对齐','Left','align-horizontal-justify-start'],
  ['center','水平居中','Center','align-horizontal-justify-center'],
  ['right','右对齐','Right','align-horizontal-justify-end'],
  ['top','顶端对齐','Top','align-vertical-justify-start'],
  ['middle','垂直居中','Middle','align-vertical-justify-center'],
  ['bottom','底端对齐','Bottom','align-vertical-justify-end'],
  ['distributeX','横向分布','Distribute horizontally','align-horizontal-space-between'],
  ['distributeY','纵向分布','Distribute vertically','align-vertical-space-between'],
  ['height','等高','Same height','move-vertical'],
  ['width','等宽','Same width','move-horizontal'],
  ['both','等尺寸','Same size','scaling'],
  ['snap','对齐网格','Snap to grid','grid-2x2'],
] as const;
export type Arrangement=typeof arrangementActions[number][0];
export const minimumObjects=(action:Arrangement)=>action==='snap'?1:action.startsWith('distribute')?3:2;
export function canGroup(drawings:Fields[]){
  return drawings.length>=2 && drawings.every(d=>!d.lockedCanvas &&
    (d.kind==='shape'||(d.kind==='image'&&d.resourceId&&!d.resourceDiagnostic&&object(d.tree).storage==='pic')));
}
export function anchorCommand(axes:Axes,sheetId:string) {
  const marker=(x:number,y:number)=>{
    const column=axes.columns.at(x),row=axes.rows.at(y);
    return {row,column,columnOffset:x-axes.columns.offset(column),rowOffset:y-axes.rows.offset(row)};
  };
  return (o:Fields,x:number,y:number,width:number,height:number): SourceCommand<'sheet.setDrawingAnchor'> =>{
    const kind=object(o.anchor).kind;
    const anchor:SourceCommand<'sheet.setDrawingAnchor'>['anchor']=kind==='absolute'?{kind,x,y,width,height}:kind==='twoCell'?{kind,from:marker(x,y),to:marker(x+width,y+height)}
      :{kind:'oneCell',from:marker(x,y),width,height};
    return {kind:'sheet.setDrawingAnchor',sheetId,drawingId:stringValue(o.id),anchor};
  };
}
export function arrangeDrawings(axes:Axes,sheetId:string,list:Fields[],action:Arrangement) {
  if(list.length<minimumObjects(action))return [];
  const move=anchorCommand(axes,sheetId);
  const boxes=list.map(d=>({d,...sheetDrawingBox(axes,object(d.anchor))}));
  const frame=itemAt(boxes, 0);
  const left=Math.min(...boxes.map(b=>b.start.x)),right=Math.max(...boxes.map(b=>b.start.x+b.width));
  const top=Math.min(...boxes.map(b=>b.start.y)),bottom=Math.max(...boxes.map(b=>b.start.y+b.height));
  const horizontal=action==='distributeX';
  if (action.startsWith('distribute')) boxes.sort((a,b)=>horizontal?a.start.x-b.start.x:a.start.y-b.start.y);
  const gap=((horizontal?right-left:bottom-top)-boxes.reduce((sum,b)=>sum+(horizontal?b.width:b.height),0))/Math.max(1,boxes.length-1);
  let cursor=horizontal?left:top;
  return boxes.flatMap(b=>{
    let {x,y}=b.start,{width,height}=b;
    if (action==='left') x=left;
    if (action==='center') x=(left+right-width)/2;
    if (action==='right') x=right-width;
    if (action==='top') y=top;
    if (action==='middle') y=(top+bottom-height)/2;
    if (action==='bottom') y=bottom-height;
    if (action==='distributeX') {x=cursor;cursor+=width+gap}
    if (action==='distributeY') {y=cursor;cursor+=height+gap}
    if (action==='width'||action==='both') width=frame.width;
    if (action==='height'||action==='both') height=frame.height;
    if (action==='snap') {x=axes.columns.offset(axes.columns.at(x));y=axes.rows.offset(axes.rows.at(y))}
    return x===b.start.x && y===b.start.y && width===b.width && height===b.height ? [] : [move(b.d,x,y,width,height)];
  });
}
