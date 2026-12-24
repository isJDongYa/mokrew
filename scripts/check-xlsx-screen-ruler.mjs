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
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import * as canvas from '@napi-rs/canvas';
import {blank,open,sheet,set} from './xlsx-function-roundtrip.mjs';

const modules=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const api=relative=>import(pathToFileURL(resolve(modules,relative)).href);
const {sheetAxes,sheetDrawingBox}=await api('document/dist/sheet-layout.js');
const {worksheetColumnHeading,worksheetRowHeading,worksheetFitRows,worksheetFitColumns,worksheetScreen,worksheetScreenAxes}=await api('growth.document.xlsx/dist/ui/sheet-screen.js');
const {macGridRuler}=await api('growth.document.xlsx/dist/grid-ruler.js');
const ruler={scale:0.9,digitWidth:6.24,minimumHeight:19};
const face={name:'Test',size:11,ruler};
const source={defaultRowHeight:15,columnDigitWidth:8,baseColumnWidth:8,
  columns:[{min:1,max:6,width:17},{min:25,max:29,hidden:true},{min:94,max:94,width:43.6}],
  rows:[{row:1,height:32},{row:3,height:23},{row:140,hidden:true},{row:205,height:0}]};
const near=(a,b)=>assert.ok(Math.abs(a-b)<1e-7,a+' != '+b);

test('heading padding remains visible and fit reserves it even at reduced zoom',async()=>{
  const {worksheetFitScale}=await api('growth.document.xlsx/dist/ui/sheet-zoom.js');
  const scroller={offsetWidth:800,clientWidth:800,offsetHeight:600,clientHeight:600,style:{getPropertyValue:()=>''}};
  for(const zoom of [0.1,0.25,0.5,1,2,3.33,4]){
    near(worksheetColumnHeading(1,zoom).height,22);
    near(worksheetColumnHeading(0.9,zoom).height*0.9*zoom,20*zoom+6);
  }
  const box={width:800,height:600};
  const {height,padding}=worksheetColumnHeading(0.9);
  for(let rows=1;rows<=300;rows++){
    const fit=worksheetFitScale(scroller,box,400,rows*19+height*0.9,padding)/100;
    assert.ok(fit*(rows*19+20)+padding<=box.height+1e-6);
  }
});

test('the desktop ruler measures the requested typeface, including size and fallback',()=>{
  const read=macGridRuler(canvas);
  assert.equal(read(undefined),undefined);
  assert.equal(read({size:0}),undefined);
  const small=read({name:'Arial',size:11}),large=read({name:'Arial',size:14});
  assert.ok(large.digitWidth>small.digitWidth&&large.minimumHeight>small.minimumHeight);
  near(small.scale,0.9);
  if(canvas.GlobalFonts.has('Songti SC')){
    near(read({name:'_missing_font_for_the_workbook_',size:11}).digitWidth,
      read({name:'Songti SC',size:11}).digitWidth);
  }
});

test('screen sizes honour explicit dimensions without rewriting document or paper units',()=>{
  const pristine=structuredClone(source),physical=sheetAxes(source);
  const view=worksheetScreen(source,face,true),axes=worksheetScreenAxes(view);
  near(axes.columns.size(1)*view.scale,106);
  near(axes.columns.size(7)*view.scale,56);
  near(axes.rows.size(1)*view.scale,38);
  near(axes.rows.size(2)*view.scale,19);
  near(axes.rows.size(3)*view.scale,28);
  near(worksheetScreenAxes(worksheetScreen(source,{...face,fixedHeight:true},true)).rows.size(2)*view.scale,18);
  near(physical.columns.size(1),136);
  near(physical.rows.size(1),32*4/3);
  for(const fallback of [worksheetScreen(source,face,false),worksheetScreen(source,undefined,true)]){
    assert.equal(fallback.scale,1);
    assert.equal(fallback.layout,source);
    near(worksheetScreenAxes(fallback).columns.size(1),136);
  }
  assert.deepEqual(source,pristine);
});

test('screen offsets retain both sides of cell boundaries past hidden spans',()=>{
  const view=worksheetScreen(source,face,true);
  const {rows,columns}=worksheetScreenAxes(view);
  for(const axis of [rows,columns]){
    for(const i of [...Array.from({length:1024},(_,k)=>k+1),4097,16384,...(axis===rows?[400003,900007,1048576]:[])]){
      if(!axis.size(i))continue;
      const x=axis.offset(i);
      assert.equal(axis.at(x),i);
      assert.equal(axis.at(x+axis.size(i)-0.01),i);
      if(i>1)assert.ok(axis.at(x-0.01)<i);
    }
  }
  assert.equal(columns.at(columns.offset(25)),30);
  assert.equal(rows.at(rows.offset(140)),141);
});

test('projecting desktop sizes does not move saved anchors or change print settings',()=>{
  const session=blank('ruler.xlsx');
  session.apply(set('B2','ruler'));
  session.apply({kind:'sheet.setRowProperties',sheetId:sheet,row:1,height:32});
  session.apply({kind:'sheet.setColumnProperties',sheetId:sheet,min:1,max:6,width:17});
  const original=session.serialize();
  session.close();
  const copy=open('ruler.xlsx',original,{layoutMetrics:{gridRuler:()=>ruler,measureText:()=>7}});
  try{
    const before=copy.readWorkbookView({view:'print',sheet,page:1});
    const work=copy.readWorkbookView({view:'workbench'}).workbook.sheets[0];
    const native=sheetAxes(work.layout),view=worksheetScreen(work.layout,work.gridTypeface,true);
    const anchor={kind:'oneCell',from:{row:2,column:4},width:204,height:65};
    const paper=sheetDrawingBox(native,anchor);
    const screen=sheetDrawingBox(worksheetScreenAxes(view),anchor);
    assert.equal(screen.width,paper.width);assert.equal(screen.height,paper.height);
    assert.deepEqual(copy.readWorkbookView({view:'print',sheet,page:1}),before);
    assert.deepEqual(copy.serialize(),original);
  }finally{copy.close()}
});


test('a fractional baseline is snapped at the selected magnification, including distant and hidden rows',()=>{
  const grid=worksheetScreen(source,{...face,ruler:{...ruler,minimumHeight:19.2}},true);
  const original=structuredClone(source);
  for(const zoom of [.1,.18,.25,.46,.65,1,1.58,1.9,1.92,2.79,3.05,3.33,4]){
    const {rows}=worksheetScreenAxes(grid,zoom);
    const physical=grid.scale*zoom;
    near(rows.size(1)*physical,Math.round(38.4*zoom));
    near(rows.size(3)*physical,Math.round(27.6*zoom));
    near(rows.size(4)*physical,Math.round(19.2*zoom));
    near((rows.offset(130)-rows.offset(4))*physical,126*Math.round(19.2*zoom));
    for(const index of [1,3,4,22,139,141,206,65537,1048576]){
      assert.equal(rows.at(rows.offset(index)),index);
      assert.equal(rows.at(rows.offset(index)+rows.size(index)-.01),index);
    }
    for(const index of [140,205]){
      assert.equal(rows.size(index),0);
      assert.equal(rows.at(rows.offset(index)),index+1);
    }
  }
  assert.deepEqual(source,original);
});
test('selection fit combines frozen rows once, omits hidden rows and keeps the fill mark visible',async()=>{
  const {worksheetFitScale}=await api('growth.document.xlsx/dist/ui/sheet-zoom.js');
  const view=worksheetScreen(source,{...face,ruler:{...ruler,minimumHeight:19.2}},true);
  const scroller={offsetWidth:800,clientWidth:800,offsetHeight:717,clientHeight:717,style:{getPropertyValue:()=>''}};
  const box={width:800,height:717};
  const extra={heading:26,margin:3.5};
  for(const [first,last,frozen] of [[1,12,0],[4,23,2],[1,3,4],[134,171,2],[74,231,0],[130,205,0],[990005,990033,2]]){
    const rows=worksheetFitRows(view,first,last,frozen);
    const fit=worksheetFitScale(scroller,box,140,0,6,{...extra,rows})/100;
    const axis=worksheetScreenAxes(view,fit).rows;
    const required=(axis.offset(last+1)-Math.max(0,axis.offset(first)-axis.offset(frozen+1)))*fit*view.scale;
    assert.ok(required<=rows(fit)+1e-6);
    assert.ok(rows(fit)+20*fit+6+extra.margin<=box.height+1e-6);
    const larger=fit+.01;
    if(fit<3.33)assert.ok(rows(larger)+20*larger+6+extra.margin>box.height-1e-6);
  }
  const full=worksheetFitRows(view,1,1048576,4);
  assert.ok(Number.isFinite(full(4)));
  assert.equal(worksheetFitRows(worksheetScreen(source,face,false),1,10,0),undefined);
});

test('fractional column widths round only at the final zoom and agree with fit and pointer geometry',()=>{
  const layout={...source,columns:[...source.columns,
    {min:43,max:51,width:14.375},{min:48,max:60,width:14.625},
    {min:633,max:667,width:0},{min:89,max:92,width:0.01}]};
  const work=worksheetScreen(layout,face,true);
  const selections=[[1,8,0],[2,14,3],[24,51,4],[43,60,1],[89,99,0],[623,789,32],[1,16384,5]];
  for (const zoom of [.1,.46,1,1.21,1.8,2.2,2.98,3.33,4]){
    const {columns}=worksheetScreenAxes(work,zoom),physical=work.scale*zoom;
    near(columns.size(1)*physical,Math.round(17*6.24*zoom));
    near(columns.size(43)*physical,Math.round(14.375*6.24*zoom));
    near(columns.size(52)*physical,Math.round(14.625*6.24*zoom));
    assert.equal(columns.at(columns.offset(25)),30);
    assert.equal(columns.at(columns.offset(633)),668);
    for (const c of [1,13,24,30,48,89,94,1024,10133,16384]){
      assert.equal(columns.at(columns.offset(c)),c);
      assert.equal(columns.at(columns.offset(c+1)-.01),c);
    }
    for(const [first,last,frozen] of selections){
      const actual=columns.offset(last+1)-Math.max(0,columns.offset(first)-columns.offset(frozen+1));
      near(worksheetFitColumns(work,first,last,frozen)(zoom),actual*physical);
    }
  }
  assert.equal(worksheetFitColumns(worksheetScreen(layout,face,false),1,16384,0),undefined);
});

test('row header margins and digit thresholds use the target scale, independently of the active selection',()=>{
  for(const [last,zoom,pixels] of [[80,1,32],[155,1,32],[1555,1,39],[50,3.33,91],
    [1555,2.6,89],[15555,2.6,105],[155555,2.6,121],[1048055,2.6,137]]){
    near(worksheetRowHeading(.9,last,zoom)*.9*zoom,pixels);
  }
  near(worksheetRowHeading(1,155,2.6),39);
});
