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

// The local recognizer reports normalized rectangles with the origin at bottom left.
import { itemAt } from '@mokrew/contracts/field-values';
export type WordImageLine={text:string;rect:[number,number,number,number];confidence:number};
type Row=WordImageLine[];
const middle=(line:WordImageLine)=>(line.rect[1]+line.rect[3])/2;
const height=(line:WordImageLine)=>line.rect[3]-line.rect[1];
const left=(a:WordImageLine,b:WordImageLine)=>a.rect[0]-b.rect[0];
const rowText=(row:Row)=>row.map(item=>item.text.trim()).join(' ');

function splitAt(rows:Row[],aspect:number) {
  // Only a recurring wide gutter supports reading down a column.
  const events:{at:number;delta:number}[]=[];
  for(const row of rows) for(let i=1;i<row.length;i++){
    const a=itemAt(row, i-1),b=itemAt(row, i);
    const space=b.rect[0]-a.rect[2];
    if(space<.04 || space*aspect<1.5*Math.min(height(a),height(b)))continue;
    events.push({at:a.rect[2],delta:1},{at:b.rect[0],delta:-1});
  }
  events.sort((a,b)=>a.at-b.at);
  let active=0,prior=0,best=0,gap=0,divider:number|undefined;
  for(const {at,delta} of events){
    const length=at-prior;
    if(active>=2 && length>=.04 && (active>best || active===best && length>gap)){
      best=active;gap=length;divider=(prior+at)/2;
    }
    active+=delta;prior=at;
  }
  return divider;
}

export function wordImageOrder(lines:readonly WordImageLine[],aspect:number,automatic=true) {
  const rows:Row[]=[];
  for(const line of lines.filter(item=>item.text.trim()).sort((a,b)=>middle(b)-middle(a)||left(a,b))){
    const previous=rows.at(-1),anchor=previous?.[0];
    if(anchor && previous && middle(anchor)-middle(line)<=.5*Math.min(height(anchor),height(line)))previous.push(line);
    else rows.push([line]);
  }
  for(const row of rows)row.sort(left);
  const render=(band:Row[],depth:number):{lines:string[];columns:number}=>{
    let columns=1;
    const x=automatic && depth<2?splitAt(band,aspect):undefined;
    if(x===undefined)return {lines:band.map(rowText),columns};
    const output:string[]=[];
    let between:Row[]=[],first:Row[]=[],last:Row[]=[],shared=0;
    const flush=()=>{
      if(shared>=2){
        const a=render(first,depth+1),b=render(last,depth+1);
        columns=Math.max(columns,a.columns+b.columns);
        output.push(...a.lines,...b.lines);
      }else output.push(...between.map(rowText));
      first=[];last=[];between=[];shared=0;
    };
    for(const row of band){
      if(row.some(cell=>cell.rect[0]<x && cell.rect[2]>x)){
        // A title, separator or full-width paragraph is outside both columns.
        flush();output.push(rowText(row));
      }else{
        between.push(row);
        const a=row.filter(cell=>cell.rect[2]<=x),b=row.filter(cell=>cell.rect[0]>=x);
        if(a.length)first.push(a);
        if(b.length)last.push(b);
        if(a.length&&b.length)shared++;
      }
    }
    flush();
    return {lines:output,columns};
  };
  const result=render(rows,0);
  return {text:result.lines.join('\n'),columns:result.columns};
}
