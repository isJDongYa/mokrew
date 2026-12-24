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
import { finite, list, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { SheetWorkbench } from './sheet-workbench.js';

export type SheetOcrLine={text:string;rect:[number,number,number,number];confidence:number};
function rectangle(value: unknown): value is SheetOcrLine['rect'] {
  return isList(value) && value.length === 4 && value.every(finite);
}
const readOcr = reader(shape({ content:shape({
  lines:list(shape<SheetOcrLine>({text, rect:rectangle, confidence:finite})),
}) }), 'worksheet OCR result');
export type SheetOcrResult={lines:SheetOcrLine[];text:string;table:string[][]};

// Vision coordinates are normalized and use a bottom-left origin.
export function sheetOcrResult(lines:readonly SheetOcrLine[]):SheetOcrResult {
  const middle=({rect}:SheetOcrLine)=>(rect[1]+rect[3])/2;
  const height=({rect}:SheetOcrLine)=>rect[3]-rect[1];
  const ordered=lines.filter(line=>line.text.trim()).sort((a,b)=>middle(b)-middle(a));
  const rows:SheetOcrLine[][]=[];
  for(const line of ordered){
    const last=rows.at(-1);
    const baseline=last?.[0];
    if(baseline&&Math.abs(middle(line)-middle(baseline))<=.5*Math.max(height(line),height(baseline)))last.push(line);
    else rows.push([line]);
  }
  for(const row of rows)row.sort((a,b)=>a.rect[0]-b.rect[0]);
  const text=rows.map(row=>row.map(cell=>cell.text).join(' ')).join('\n');
  const longest=rows.reduce((best,row)=>row.length>best.length?row:best,[] as SheetOcrLine[]);
  const table=rows.map(row=>{
    if(row.length===longest.length)return row.map(cell=>cell.text);
    // A header may be detected as a single line above several well-separated columns.
    const parts=row.flatMap(cell=>cell.text.trim().split(/\s+/u));
    if(parts.length===longest.length)return parts;
    const result=longest.map(()=>'');
    let column=0;
    for(const [index,cell] of row.entries()){
      const distance=(slot:number)=>Math.abs(cell.rect[0]-itemAt(longest, slot).rect[0]);
      while(column<longest.length-(row.length-index)&&distance(column+1)<distance(column))column++;
      result[column++]=cell.text;
    }
    return result;
  });
  return {lines:rows.flat(),text,table};
}

export async function recognizeSheetImage(view:SheetWorkbench,pngBase64:string,signal?:AbortSignal):Promise<SheetOcrResult>{
  const {tools,localData}=view;
  if(!tools.app.localRuntime)throw new Error(tools.label(['文字识别需要本机连接。','Text recognition requires a local connection.']));
  // Do not route the selected pixels to a remote runtime, even if the active target changes.
  const result=await tools.app.api('document.preview',
    {...localData.scope,view:'screenshot-ocr',pngBase64},signal,false,true).then(readOcr);
  return sheetOcrResult(result.content.lines);
}
