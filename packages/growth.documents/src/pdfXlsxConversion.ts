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
import { object as obj, records as list, itemAt, isList } from '@mokrew/contracts/field-values';
import {randomUUID} from 'node:crypto';
import type {DocumentEngine,OpenDocument} from '@mokrew/contracts/document-engine';

type Fields=Record<string,unknown>;
type CellValue=string|number|null;
type CellMode='display'|'calculate'|'source';
type Table={mode:CellMode;page:number;lastPage:number;omittedHeaders:number;values:CellValue[][];merges:string[];headers:string[]};
const str=(value:unknown):string=>typeof value==='string'?value:'';
const num=(value:unknown):number=>typeof value==='number'?value:0;
const book=(id:string,name:string,bytes:Uint8Array):OpenDocument=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});

function cellValue(cell:Fields,mode:CellMode):CellValue {
  const text=str(cell.text),type=obj(cell.dataType);
  if(!text) return null;
  if(mode==='source'||cell.role==='TH') return text;
  if(mode==='calculate' && type.kind==='number-candidate'){
    const decimal=str(type.decimal);
    // Only convert unambiguous display values. The companion sheet always
    // keeps the original characters, sign, decimal scale, currency and units.
    if(/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/u.test(decimal) && decimal.replace(/\D/gu,'').length<=15)
      return Number(decimal)/(type.unit==='%'?100:1);
  }
  if(/^-?(?:0|[1-9]\d*)(?:\.\d*[1-9])?$/u.test(text) && text!=='-0'
      && text.replace(/\D/g,'').length<=15) return Number(text);
  return text;
}

function address(r:number,c:number) {
  let column='';
  for(let number=c+1;number>0;number=Math.floor((number-1)/26)) {
    column=String.fromCharCode(65+(number-1)%26)+column;
  }
  return column+(r+1);
}

function worksheet(page:number,lastPage:number,omittedHeaders:number,cells:Fields[],mode:CellMode):Table {
  let height=0,width=0;
  for (const cell of cells) {
    height=Math.max(height,num(cell.rowIndex)+num(cell.rowSpan)-1);
    width=Math.max(width,num(cell.columnIndex)+num(cell.columnSpan)-1);
  }
  if(height>500||width>128||height*width>50000) throw new RangeError('表格太大，请缩小转换范围。');
  const values=Array.from({length:height},()=>Array<CellValue>(width).fill(null));
  const headers:string[]=[],merges:string[]=[];
  for(const cell of cells) {
    const r=num(cell.rowIndex)-1,c=num(cell.columnIndex)-1;
    const h=num(cell.rowSpan),w=num(cell.columnSpan);
    itemAt(values, r)[c]=cellValue(cell,mode);
    if(cell.role==='TH') headers.push(address(r,c));
    if(h>1||w>1) merges.push(address(r,c)+':'+address(r+h-1,c+w-1));
  }
  return {mode,page,lastPage,omittedHeaders,values,headers,merges};
}

export async function convertPdfToXlsx(source:DocumentEngine,id:string,target:DocumentEngine,blank:Uint8Array,
  filename:string,pages:number[],signal:AbortSignal,mode:unknown='display',layout:unknown='tables') {
  const selected=str(obj(layout).tableId);
  if(selected ? pages.length!==1 : layout!=='tables'&&layout!=='pages'&&layout!=='continuous')
    throw new RangeError('请选择有效的拆表方式或一张指定表格。');
  if(mode!=='display' && mode!=='calculate' && mode!=='source') throw new Error('未知的 PDF 表格数值转换方式。');
  const full=obj(await source.project(id,{view:'pdf-output-origin'},signal));
  if(!pages.length||pages.length>80||pages.some(page=>!Number.isSafeInteger(page)||page<1||page>num(full.pageCount))) {
    throw new RangeError('请选择 1 至 80 个有效 PDF 页码。');
  }
  const tables:Table[]=[];
  const warnings:Fields[]=[];
  for(let start=0;start<pages.length;start++) {
    signal.throwIfAborted();
    const first=itemAt(pages, start);
    if(layout==='continuous'){
      while(start+1<pages.length && pages[start+1]===itemAt(pages, start)+1)start++;
    }
    const last=itemAt(pages, start);
    const report=obj(await source.project(id,{view:'pdf-output-tables',page:first,
      ...(layout==='continuous'?{lastPage:last}:{})},signal));
    if(report.documentId!==full.documentId || report.revision!==full.revision)
      throw new Error('PDF 已更改，请重新选择要导出的页面。');
    warnings.push(...list(report.warnings));
    const groups=new Map<string,{page:number;lastPage:number;headers:Set<number>;cells:Fields[]}>();
    const seen=new Set<number>();
    for(const cell of list(report.cells)){
      const page=num(cell.page);
      seen.add(page);
      if(selected&&cell.table!==selected)continue;
      const key=str(layout==='continuous'?cell.logicalTable:cell.table);
      if(!key)throw new Error('无法定位表格来源。');
      let group=groups.get(key);
      if(!group){
        group={page,lastPage:page,headers:new Set<number>(),cells:[]};
        groups.set(key,group);
      }
      group.lastPage=page;
      if(layout==='continuous'&&cell.repeatedHeader===true){group.headers.add(page);continue}
      group.cells.push(layout==='continuous'?{...cell,rowIndex:cell.logicalRowIndex}:cell);
    }
    if(selected&&!groups.size)throw new Error('没有找到所选表格，请重新选择。');
    for(let page=first;page<=last;page++)if(!seen.has(page)&&!warnings.some(w=>w.page===page))
      warnings.push({page,code:'no-reliable-grid'});
    if(layout==='pages'&&groups.size>1){
      // All cell anchors, including merged areas, move by the same row offset.
      const cells:Fields[]=[];
      let row=0;
      for(const group of groups.values()){
        const offset=row;
        for(const cell of group.cells){
          const rowIndex=offset+num(cell.rowIndex);
          cells.push({...cell,rowIndex});
          row=Math.max(row,rowIndex+num(cell.rowSpan));
        }
      }
      groups.clear();
      groups.set(String(first),{page:first,lastPage:first,headers:new Set<number>(),cells});
    }
    for(const {page,lastPage,cells,headers} of groups.values()){
      tables.push(worksheet(page,lastPage,headers.size,cells,mode));
      if(mode==='calculate') tables.push(worksheet(page,lastPage,headers.size,cells,'source'));
    }
  }
  if(!tables.length) {
    const first=warnings[0];
    const region=isList(first?.rect)?'，区域 ['+first.rect.join(', ')+']':'';
    throw new Error('所选 PDF 页面中没有可转换的可靠表格。请检查第 '+(first?.page??pages[0])+' 页'+region+'。');
  }
  if(tables.length>40||tables.reduce((sum,{values})=>sum+values.length*itemAt(values, 0).length,0)>50_000) {
    throw new RangeError('请选择更少的 PDF 表格或页码。');
  }
  const edit=randomUUID(),reopened=randomUUID();
  const sheets=async(id:string)=>list(obj(obj(await target.project(id,{view:'workbench'},signal)).workbook).sheets);
  await target.open(book(edit,filename,blank));
  try {
    const initial=str((await sheets(edit))[0]?.id);
    const names=tables.map(({page,lastPage,mode:kind},i)=>layout==='pages'
      ?(kind==='source'?'Source ':'Page ')+page
      :(kind==='source'?'Source ':'Table ')+(mode==='calculate'?Math.floor(i/2)+1:i+1)
        +' · p'+page+(lastPage>page?'–'+lastPage:''));
    target.apply(edit,{kind:'workbook.renameSheet',sheetId:initial,name:names[0]});
    names.slice(1).forEach(name=>target.apply(edit,{kind:'workbook.addSheet',name}));
    const targets=await sheets(edit);
    for(const [i,table] of tables.entries()) {
      signal.throwIfAborted();
      const sheet=str(targets[i]?.id);
      target.apply(edit,{kind:'sheet.setRange',sheet,startCell:'A1',values:table.values});
      for(const range of table.merges) target.apply(edit,{kind:'sheet.mergeCells',sheetId:sheet,range});
      for(const range of table.headers) target.apply(edit,{kind:'sheet.setRangeStyle',sheetId:sheet,range,style:{font:{bold:true}}});
    }
    const bytes=await target.serialize(edit,false);
    await target.open(book(reopened,filename,bytes));
    try {
      const projected=await sheets(reopened);
      const worksheets: {
        name:string; mode:CellMode; page:number; rows:number; columns:number;
        lastPage?:number; omittedHeaders?:number; merges:Fields[];
        data:{row:number;column:number;value:unknown;bold:boolean}[];
      }[] = [];
      for(const [i,table] of tables.entries()) {
        const sheet=itemAt(projected, i);
        const rows=table.values.length,columns=itemAt(table.values, 0).length;
        const grid=obj(await target.project(reopened,{view:'grid',sheet:sheet.id,rowStart:1,columnStart:1,rowCount:rows,columnCount:columns},signal));
        worksheets.push({name:str(sheet.name),mode:table.mode,page:table.page,rows,columns,
          ...(table.omittedHeaders?{lastPage:table.lastPage,omittedHeaders:table.omittedHeaders}:{}),
          merges:list(sheet.merges),data:list(grid.rows).flatMap(row=>list(row.cells).map(cell=>({
            row:num(cell.row),column:num(cell.column),
            value:cell.textKind==='number'?Number(cell.rawValue??cell.value):cell.rawValue??cell.value,bold:obj(cell.style).fontWeight===700})))});
      }
      return {filename,bytes,worksheets,warnings};
    } finally { target.close(reopened); }
  } finally { target.close(edit); }
}
