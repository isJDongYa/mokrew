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
import {sheetDrawingBox,type sheetAxes} from '@mokrew/document/sheet-layout';
type Axes=ReturnType<typeof sheetAxes>;
type Line={index:number;size:number};
type Page={rows:Line[];columns:Line[];scale:number;rightToLeft:boolean};
type Point={column:number;row:number;columnOffset?:number;rowOffset?:number};
type Anchor={from?:Point;to?:Point;x?:number;y?:number;width?:number;height?:number};
type Drawing={emptyGeometry?:boolean;tree?:unknown;chart?:unknown;id?:unknown;kind?:unknown;name?:unknown;anchor?:Anchor;anchorSource?:{printsWithSheet?:boolean};resourceId?:unknown;crop?:unknown;printObject?:unknown};

function printable(drawing:Drawing){
  const flags=drawing.anchorSource;
  return !drawing.emptyGeometry&&drawing.printObject!==false&&flags?.printsWithSheet!==false;
}

// A floating drawing can extend past the last cell. The default print range
// must include it without changing the worksheet's used cells or a set area.
export function printExtent(axes:Axes,sheet:{drawings:readonly Drawing[];maxRow:number;maxColumn:number}){
  let {maxRow,maxColumn}=sheet;
  for(const drawing of sheet.drawings){
    if(!drawing.anchor||!printable(drawing))continue;
    const {start,width,height}=sheetDrawingBox(axes,drawing.anchor);
    if(!(width>0&&height>0))continue;
    maxColumn=Math.max(maxColumn,axes.columns.at(Math.max(0,start.x+width-1e-6)));
    maxRow=Math.max(maxRow,axes.rows.at(Math.max(0,start.y+height-1e-6)));
  }
  return {maxRow,maxColumn};
}

// Manual breaks and repeated titles may put disjoint bands on one page.
// Intersect the anchor with each band pair, in sheet coordinates, before
// applying the one print scale. Offsets are relative to the printed grid.
function fragments(lines:Line[],axis:Axes['rows'],scale:number){
  let position=0;
  const output:{start:number;end:number;offset:number}[]=[];
  for(const line of lines){
    const start=axis.offset(line.index);
    const end=axis.offset(line.index+1);
    if(end<=start) continue;
    const prior=output.at(-1);
    if(prior && prior.end===start) prior.end=end;
    else output.push({start,end,offset:position});
    position+=(end-start)*scale;
  }
  return {segments:output,size:position};
}
export function pageObjects(page:Page,axes:Axes,drawings:readonly Drawing[]){
  if(!drawings.length) return [];
  const columns=fragments(page.columns,axes.columns,page.scale);
  const rows=fragments(page.rows,axes.rows,page.scale);
  const left=(point:Point)=>axes.columns.offset(point.column)+(point.columnOffset??0);
  const top=(point:Point)=>axes.rows.offset(point.row)+(point.rowOffset??0);
  const result: Array<Pick<Drawing,'tree'|'chart'|'id'|'name'|'kind'|'resourceId'|'crop'> & {left:number;top:number;width:number;height:number;sourceWidth:number;sourceHeight:number;clipX:number;clipY:number}>=[];
  for(const drawing of drawings){
    const anchor=drawing.anchor;
    if(!anchor || !printable(drawing)) continue;
    const x=anchor.from?left(anchor.from):anchor.x??0;
    const y=anchor.from?top(anchor.from):anchor.y??0;
    const endX=anchor.to?left(anchor.to):x+(anchor.width??0);
    const endY=anchor.to?top(anchor.to):y+(anchor.height??0);
    for(const row of rows.segments) for(const column of columns.segments){
      const a=Math.max(column.start,x),b=Math.max(row.start,y);
      const width=(Math.min(column.end,endX)-a)*page.scale;
      const height=(Math.min(row.end,endY)-b)*page.scale;
      if(!(width>0&&height>0))continue;
      const offset=column.offset+(a-column.start)*page.scale;
      result.push({tree:drawing.tree,chart:drawing.chart,id:drawing.id,name:drawing.name,kind:drawing.kind,resourceId:drawing.resourceId,crop:drawing.crop,
        left:page.rightToLeft?columns.size-offset-width:offset,top:row.offset+(b-row.start)*page.scale,
        width,height,sourceWidth:(endX-x)*page.scale,sourceHeight:(endY-y)*page.scale,
        clipX:(a-x)*page.scale,clipY:(b-y)*page.scale});
    }
  }
  return result;
}
