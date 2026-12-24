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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import assert from 'node:assert/strict';

export const square='square-marker',line='adjacent',part='word/document.xml';
export const rotate={kind:'word.updateDrawing',drawingId:square,rotation:30};
export const resize={kind:'word.updateDrawing',drawingId:square,width:108,height:54,horizontalOffset:36,verticalOffset:78};
export function withLine(bytes){
  const parts=unzipSync(bytes),source=strFromU8(parts[part]);
  const sibling='<v:line id="adjacent" from="180pt,84pt" to="236pt,126pt" style="position:absolute;" strokecolor="#284766" strokeweight="1pt"><w10:wrap type="none" anchorx="margin" anchory="page"/></v:line>';
  assert.ok(source.includes('xmlns:w10='));
  parts[part]=strToU8(source.replace('</v:rect>','</v:rect>'+sibling));
  return zipSync(parts);
}
export function geometry(d){
  const {drawingId,width,height,horizontalOffset:x,verticalOffset:y,rotation,points,anchor}=d;
  const {horizontal,vertical}=anchor;
  return {drawingId,width,height,x,y,rotation:rotation??0,points:points??[],
    from:[horizontal.relativeFrom,vertical.relativeFrom],position:[horizontal.offset,vertical.offset],center:[x+width/2,y+height/2]};
}
export function shapes(word){
  const drawings=word.blocks.flatMap(b=>b.drawingId?[b]:(b.runs??[]).map(r=>r.image).filter(Boolean));
  return [square,line].map(id=>geometry(drawings.find(d=>d.drawingId===id)));
}
export function verify(pair,changed){
  const [box,neighbor]=pair,width=changed?108:84,height=changed?54:42,x=changed?36:48,y=changed?78:84;
  const from=['margin','page'];
  assert.deepEqual(box,{drawingId:square,width,height,x,y,rotation:30,points:[],from,position:[x,y],center:[90,105]});
  assert.deepEqual(neighbor,{drawingId:line,width:56,height:42,x:180,y:84,rotation:0,points:[{x:180,y:84},{x:236,y:126}],from,position:[180,84],center:[208,105]});
}
