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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { sheetAxes, sheetSplitPanes, type SheetLayout, type SheetView } from '@mokrew/document/sheet-layout';

export type GridTypeface={name?:string;size?:number;fixedHeight?:boolean;
  ruler?:{scale:number;digitWidth:number;minimumHeight:number}};

// The macOS grid keeps the two three-pixel heading margins at screen size
// while magnifying the label with the cell text. Split panes share headings,
// so use their common unzoomed size when the pane scales differ.
export function worksheetColumnHeading(density:number,zoom=1){
  if(density===1)return {height:22,padding:0};
  const padding=6;
  return {height:(20+padding/zoom)/density,padding};
}

type RowMeasure={normal:number;custom:Map<number,number>};
type Screen={scale:number;layout?:SheetLayout;measure?:RowMeasure};
const snapped=(size:number,zoom:number)=>size>0?Math.max(1,Math.round(size*zoom)):0;

// The first three digits fit in the normal row header. Zoom the ruler,
// keeping its two margins and the grid separator at screen resolution.
export function worksheetRowHeading(density:number,last:number,zoom=1){
  if(density===1)return 32+Math.max(0,String(last).length-2)*7;
  const digits=Math.max(4,String(last).length+1);
  return (Math.ceil(6.25*digits*zoom)+7)/(density*zoom);
}

export function worksheetScreen(layout:SheetLayout|undefined,normal:GridTypeface|undefined,mac:boolean):Screen{
  if(!layout||!normal?.ruler||!mac)return {scale:1,...optionalField('layout', layout)};
  const {scale,digitWidth,minimumHeight}=normal.ruler;
  const pixelsPerPoint=scale*4/3;
  const height=layout.defaultRowHeight??15;
  const specified=height*pixelsPerPoint;
  // Keep the fractional font measurement through zoom. Rounding the normal
  // row at 100% first would accumulate an error on every successive row.
  const measure:RowMeasure={
    normal:Math.min(546,normal.fixedHeight||!height?specified:Math.max(specified,minimumHeight)),
    custom:new Map<number, number>(),
  };
  for(const r of layout.rows??[]){
    if(measure.custom.has(r.row))continue;
    // Explicit sizes use whole points on the screen ruler. They remain
    // fractional in the workbook, paper layout and properties dialog.
    const size=r.hidden||r.height===0?0:r.height===undefined?measure.normal:
      Math.min(546,Math.max(2,Math.floor(r.height)*pixelsPerPoint));
    if(size!==measure.normal)measure.custom.set(r.row,size);
  }
  return {scale,measure,layout:{
    ...layout,columnDigitWidth:digitWidth,
    defaultColumnWidth:layout.defaultColumnWidth??(layout.baseColumnWidth??8)+1,
  }};
}

// Group the custom sizes once. A whole-column fit must not materialise a
// million cells or rebuild the sheet's axis at every candidate percentage.
export function worksheetFitRows({measure}:Screen,first:number,last:number,frozen:number){
  if(!measure)return;
  const start=Math.max(first,frozen+1);
  let ordinary=frozen+Math.max(0,last-start+1);
  const heights=new Map<number,number>();
  for(const [row,size] of measure.custom){
    if(row>frozen&&(row<start||row>last))continue;
    ordinary--;
    if(size)heights.set(size,(heights.get(size)??0)+1);
  }
  if(ordinary>0&&measure.normal)heights.set(measure.normal,ordinary);
  let nominal=0;
  for(const [size,count] of heights)nominal+=size*count;
  return (zoom:number)=>{
    let pixels=0;
    for(const [size,count] of heights)pixels+=snapped(size,zoom)*count;
    // A scaled row can round either way. Allow for both the unrounded text
    // bounds and the snapped hit targets across the full selection.
    return Math.max(nominal*zoom,pixels);
  };
}

// Count a frozen column once even if the fitted selection includes it.
// Column runs have the same first-defined precedence as the sheet axis.
export function worksheetFitColumns({layout,measure}:Screen,first:number,last:number,frozen:number){
  if(!measure||!layout||layout.columnDigitWidth===undefined||layout.defaultColumnWidth===undefined)return;
  const digit=layout.columnDigitWidth;
  const normal=layout.defaultColumnWidth;
  const start=Math.max(first,frozen+1);
  let ordinary=frozen+Math.max(0,last-start+1);
  const widths=new Map<number,number>();
  let next=1;
  for(const col of [...layout.columns??[]].sort((a,b)=>a.min-b.min)){
    const left=Math.max(next,col.min);
    if(col.max<left)continue;
    next=col.max+1;
    const count=Math.max(0,Math.min(col.max,frozen)-left+1)
      +Math.max(0,Math.min(col.max,last)-Math.max(left,start)+1);
    if(!count||(!col.hidden&&col.width===undefined))continue;
    ordinary-=count;
    if(!col.hidden&&col.width)widths.set(col.width,(widths.get(col.width)??0)+count);
  }
  if(ordinary)widths.set(normal,(widths.get(normal)??0)+ordinary);
  return (zoom:number)=>{
    let pixels=0;
    for(const [width,count] of widths)pixels+=snapped(width*digit,zoom)*count;
    return pixels;
  };
}

// Keep row boundaries in integral screen pixels. A quarter of the physical
// size fits the document axis limit even at the maximum 400% magnification.
// The inverse converts back to the grid's unzoomed coordinate system.
export function worksheetScreenAxes({layout,scale,measure}:Screen,zoom=1){
  if(!measure||!layout||layout.columnDigitWidth===undefined||layout.defaultColumnWidth===undefined)return sheetAxes(layout);
  const points=(n:number)=>snapped(n,zoom)*3/16;
  // A unit digit lets sheetAxes consume the already snapped pixel widths.
  // Rounding at 100% first compounds the error across wide selections.
  const digit=layout.columnDigitWidth;
  const pixels=(width:number)=>snapped(width*digit,zoom);
  const axes=sheetAxes({columnDigitWidth:1,defaultColumnWidth:pixels(layout.defaultColumnWidth),
    ...optionalField('columns', layout.columns?.map(({min,max,width,hidden})=>omitUndefined({min,max,hidden,width:width===undefined?undefined:pixels(width)}))),
    defaultRowHeight:points(measure.normal),
    rows:Array.from(measure.custom,([row,size])=>({row,height:points(size)}))});
  const restore=(axis:typeof axes.rows,ratio:number)=>({...axis,total:axis.total/ratio,
    size:(index:number)=>axis.size(index)/ratio,
    offset:(index:number)=>axis.offset(index)/ratio,
    at:(point:number)=>{
      const scaled=point*ratio,whole=Math.round(scaled*4)/4;
      return axis.at(Math.abs(whole-scaled)<=Math.abs(scaled)*Number.EPSILON*2 ? whole : scaled);
    }});
  return {columns:restore(axes.columns,scale*zoom),rows:restore(axes.rows,scale*zoom/4)};
}

// Split sizes are physical twips in the document. The overlay is outside
// the density-adjusted pane host. Size the new split on the same ruler as
// the cells, then convert once at the boundary between those two spaces.
export function worksheetSplitAt(screen:Screen,row:number,column:number,formulas:boolean) {
  const axes=worksheetScreenAxes(screen);
  return {
    xSplit: Math.round(axes.columns.offset(column)*screen.scale*15*(formulas ? 2 : 1)),
    ySplit: Math.round(axes.rows.offset(row)*screen.scale*15),
  };
}

export function worksheetPanes(view:SheetView|undefined,axes:ReturnType<typeof sheetAxes>,density:number) {
  const pane=view?.pane;
  if (density===1 || pane?.state!=='split') return sheetSplitPanes(view,axes);
  return sheetSplitPanes({...view,pane:{...pane,
    xSplit:(pane.xSplit??0)/density,ySplit:(pane.ySplit??0)/density,
  }},axes);
}
