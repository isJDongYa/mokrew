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
import type { SingleEdit, SheetWorkbench } from './sheet-workbench.js';
import { finite, isObject, reader, shape, text } from '@mokrew/contracts/response-checks';
import { worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import { sheetColumn } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { pdfPageRange } from '@mokrew/document/ui/page-range';

type PdfDocument={id:string;name:string;revision:number;format:string};
const sourcePdf = shape<PdfDocument>({id:text, name:text, revision:finite, format:text});
const readPdf = reader(sourcePdf, 'PDF document');
const readPreview = reader(shape({document:sourcePdf, content:isObject}), 'PDF import preview');
type Preview=(id:string,request:Fields)=>Promise<{document:PdfDocument;content:Fields}>;
type Label=(zh:string,en:string)=>string;
type Scalar=string|number|boolean|null;
type Table={name:string;page:number;values:Scalar[][];types:string[];merges:Fields[];headings:Fields[]};
const ref=(row:number,column:number)=>sheetColumn(column)+row;
const outputName=(sheets:Fields[],base:string)=>{
  const names=new Set(sheets.map(item=>stringValue(item.name).toLowerCase()));
  let name=base;
  for(let n=2;names.has(name.toLowerCase());n++)name=base+' '+n;
  return name;
};

function tableModel(sheet:Fields,t:Label):Table {
  const height=Number(sheet.rows),width=Number(sheet.columns);
  if(!Number.isSafeInteger(height)||!Number.isSafeInteger(width)||height<=0||width<=0||height*width>50000)
    throw new Error(t('表区大小无效','Invalid table dimensions'));
  const data=records(sheet.data),headings=data.filter(c=>c.bold);
  const values:Scalar[][]=Array.from({length:height},()=>Array<null>(width).fill(null));
  for(const c of data){
    const row=Number(c.row)-1,column=Number(c.column)-1;
    if(!Number.isInteger(row)||!Number.isInteger(column)||row<0||row>=height||column<0||column>=width)
      throw new Error(t('表区单元格越界','Cell outside table'));
    const v=c.value;
    itemAt(values, row)[column]=typeof v==='string'||typeof v==='number'||typeof v==='boolean'?v:null;
  }
  let skip=0;
  const bold=new Set(headings.map(h=>h.row+'-'+h.column));
  while(skip+1<height&&itemAt(values, skip).every((v,i)=>v==null||bold.has((skip+1)+'-'+(i+1))))skip++;
  if(!skip&&height>1&&itemAt(values, 0).every(v=>v==null||typeof v==='string'))skip=1;
  const types=Array.from({length:width},(_,i)=>{
    const dataRows=values.slice(skip).map(row=>row[i]).filter(v=>v!=null&&v!=='');
    const kinds=new Set(dataRows.map(v=>typeof v));
    if(!kinds.size)return t('空列','Empty');
    if(kinds.size>1)return t('混合','Mixed');
    return kinds.has('number')?t('数值','Number'):kinds.has('boolean')?t('逻辑值','Boolean'):t('文本','Text');
  });
  return {name:stringValue(sheet.name),page:Number(sheet.page),values,types,merges:records(sheet.merges),headings};
}

export async function previewPdfTables(preview:Preview,source:PdfDocument,range:string,total:number,t:Label){
  const pages=pdfPageRange(range,total,80);
  if(!pages.length)throw new Error(t('请输入 1 至 80 个有效页码，例如 1–3,5','Enter 1 to 80 valid pages such as 1–3,5'));
  const converted=await preview(source.id,{view:'pdf-xlsx-conversion',pages});
  if(converted.document.id!==source.id||converted.document.revision!==source.revision)
    throw new Error(t('PDF 已变化，请重新选择文件','PDF changed. Select the file again.'));
  const tables=records(converted.content.worksheets).map(item=>tableModel(item,t));
  const missing=pages.filter(page=>!tables.some(table=>table.page===page));
  return {tables,missing,resource:stringValue(converted.content.resource),filename:stringValue(converted.content.filename)};
}

export function pdfTableCommands(tables:Table[],name:string,model:Fields,t:Label){
  const sheetId=stringValue(model.nextSheetId);
  if(!sheetId||model.locked)throw new Error(t('工作簿结构受保护，不能添加工作表','Cannot add a sheet to a protected workbook'));
  if(!tables.length)throw new Error(t('请至少勾选一个表区','Select at least one table'));
  const title=name.trim();
  if(worksheetNameIssue(title) ||
    records(model.sheets).some(s=>stringValue(s.name).toLowerCase()===title.toLowerCase()))
    throw new Error(t('请输入未使用的有效工作表名称','Choose an unused worksheet name'));
  const commands:SingleEdit[]=[{kind:'workbook.addSheet',name:title}];
  let offset=0;
  for(const table of tables){
    commands.push({kind:'sheet.setRange',sheet:sheetId,startCell:'A'+(offset+1),values:table.values});
    for(const m of table.merges){
      const from=ref(offset+Number(m.startRow),Number(m.startColumn)),to=ref(offset+Number(m.endRow),Number(m.endColumn));
      commands.push({kind:'sheet.mergeCells',sheetId,range:from+':'+to});
    }
    for(const h of table.headings)commands.push({kind:'sheet.setRangeStyle',sheetId,
      range:ref(offset+Number(h.row),Number(h.column)),style:{font:{bold:true}}});
    offset+=table.values.length+1;
  }
  if(commands.length>1000)throw new Error(t('格式或合并区域过多，请减少所选表区或下载整个工作簿','Select fewer tables or download the full workbook'));
  return commands;
}

export function sheetPdfImport(view:SheetWorkbench):MenuAction {
  const {tools,localData}=view,{app}=tools;
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const label=t('PDF 转 Excel','PDF to Excel');
  const ensureLocal=()=>{
    if(!app.localRuntime)throw new Error(t('请连接本机后再转换 PDF','Use a local connection to convert a PDF'));
  };
  return {label,disabled:!app.localRuntime,run:()=>tools.app.act(async()=>{
    ensureLocal();
    const target=localData.current();
    if(!target)return;
    const initialTarget=target;
    const dialog=element('dialog','sheet-settings sheet-pdf-import');
    dialog.setAttribute('aria-label',label);dialog.style.inlineSize='min(740px,94vw)';
    const form=element('div','sheet-local-body sheet-range-fields'),footer=element('div','sheet-settings-actions');
    const status=element('div','muted'),name=element('div','muted'),areas=element('div','sheet-local-body');
    status.setAttribute('role','status');status.style.overflowWrap=name.style.overflowWrap='anywhere';
    const range=input(t('转换页码范围','Page range'));
    const caption=input(t('新工作表名','New sheet name'));
    const note=element('small','muted',t('本机识别带标签或完整边框的文字表格。勾选的表区依次写入一张新工作表，表间留一空行。扫描页不自动识别文字。',
      'Local conversion detects tagged or ruled text tables. Selected tables are stacked with one blank row in a new sheet. Image-only pages are not OCRed.'));
    let source:PdfDocument|undefined,total=0,generation=0,busy=false;
    let output:Awaited<ReturnType<typeof previewPdfTables>>|undefined;
    const selected=new Set<number>(),controller=new AbortController(),{signal}=controller;
    const workspace=localData.scope.workspace;
    const preview:Preview=(id,request)=>{
      ensureLocal();return app.api('document.preview',{workspace,id,...request},signal,false,true).then(readPreview);
    };
    const close=()=>{controller.abort();generation++;dialog.close();dialog.remove()};
    const cancel=button(t('取消','Cancel'),close);
    const commit=button(t('合并到新工作表','Import to new sheet'),()=>void perform(false),undefined,'primary-button');
    const download=button(t('下载全部表区为 XLSX','Download all tables as XLSX'),()=>void perform(true));
    const inspect=button(t('检测表区','Detect tables'),()=>void detect());
    const choose=button(t('选择本地 PDF','Choose local PDF'),()=>tools.app.act(async()=>{
      ensureLocal();
      let chosen='';
      openPathPicker(app,{kind:'file',...optionalField('workspace', workspace),extensions:['pdf'],title:t('选择本地 PDF','Choose local PDF'),accept:app.tr('confirm'),
        confirm:async([path])=>{chosen=path},accepted:()=>load(chosen)});
    }));
    function enable(){
      commit.disabled=busy||!selected.size;
      download.disabled=busy||!output?.resource;
      inspect.disabled=busy||!source;
      choose.disabled=busy;
    }
    function reset(){
      generation++;selected.clear();output=undefined;areas.replaceChildren();status.textContent='';enable();
    }
    const message=(error:unknown)=>error instanceof Error?error.message:String(error);
    async function load(path:string){
      if(signal.aborted)return;
      reset();const token=generation;
      source=undefined;total=0;name.textContent='';range.value='';busy=true;enable();
      try{
        ensureLocal();
        if(!/\.pdf$/iu.test(path)||/^(?:[a-z]+:\/\/|\\\\|\/\/)/iu.test(path))throw new Error(t('请选择本机 PDF 文件','Choose a local PDF file'));
        const doc=await app.api('document.open',{workspace,path,editor:false},signal,false,true).then(readPdf);
        if(doc.format!=='pdf')throw new Error(t('不是 PDF 文件','Not a PDF'));
        const info=await preview(doc.id,{view:'workbench',pageLimit:0});
        if(token!==generation||signal.aborted)return;
        total=Number(info.content.pageCount);
        if(!Number.isSafeInteger(total)||total<1)throw new Error(t('无法读取 PDF 页数','Cannot read page count'));
        source=info.document;
        name.textContent=doc.name+' · '+total+t(' 页',' pages');
        range.value=total===1?'1':'1–'+Math.min(total,80);
        status.textContent=t('选择页码后检测表格。每次最多 80 页。','Choose up to 80 pages and detect tables.');
      }catch(error){if(!signal.aborted)status.textContent=message(error)}
      finally{busy=false;enable()}
    }
    function show(table:Table,index:number){
      const row=element('div','sheet-local-body');
      const checkbox=input(table.name,'','checkbox');checkbox.checked=true;selected.add(index);
      checkbox.oninput=()=>{if(checkbox.checked)selected.add(index);else selected.delete(index);enable()};
      row.append(field(table.name+' · '+table.values.length+' × '+table.types.length,checkbox));
      const header=element('small','muted',table.types.map((type,i)=>sheetColumn(i+1)+' '+type).join(' · '));
      header.style.overflowWrap='anywhere';row.append(header);
      const grid=element('table','sheet-range-preview');
      for(const values of table.values.slice(0,5)){
        const tr=grid.insertRow();
        for(const value of values.slice(0,8)){const c=tr.insertCell();c.title=c.textContent=stringValue(value)}
        if(values.length>8)tr.insertCell().textContent='…';
      }
      row.append(grid);areas.append(row);
    }
    async function detect(){
      if(!source||busy)return;
      reset();const token=generation;
      busy=true;range.disabled=true;enable();status.textContent=t('正在检测表格…','Detecting tables…');
      try{
        const result=await previewPdfTables(preview,source,range.value,total,t);
        if(signal.aborted||token!==generation)return;
        const {content}=await preview(initialTarget.id,{view:'sheet-organization'});
        if(signal.aborted||token!==generation)return;
        output=result;output.tables.forEach(show);
        caption.value=outputName(records(content.sheets),t('PDF 表格','PDF tables'));
        status.textContent=output.tables.length+t(' 个表区',' tables')+(output.missing.length?
          t(' · 未单独检测到表区的页 ',' · Pages with no separate table ')+output.missing.join('、'):'');
      }catch(error){if(!signal.aborted)status.textContent=t('页码 ','Pages ')+range.value+' · '+message(error)}
      finally{busy=false;range.disabled=false;enable()}
    }
    async function perform(all:boolean){
      if(busy||!source||!output)return;
      busy=true;form.inert=true;cancel.disabled=true;enable();
      try{
        ensureLocal();
        const current=await app.api('document.status',{workspace,id:source.id},signal,false,true).then(readPdf);
        if(current.id!==source.id||current.revision!==source.revision)throw new Error(t('PDF 已变化，请重新检测','PDF changed. Detect tables again.'));
        if(all){
          const blob=await app.resourceBlob(output.resource);
          signal.throwIfAborted();ensureLocal();
          const url=URL.createObjectURL(blob),link=element('a');
          link.href=url;link.download=output.filename;link.click();window.setTimeout(()=>URL.revokeObjectURL(url),30000);
        }else{
          const {document:book,content}=await preview(initialTarget.id,{view:'sheet-organization'});
          const state=localData.current();
          if(!state||state.id!==initialTarget.id||state.revision!==initialTarget.revision||book.revision!==state.revision)
            throw new Error(t('工作簿已更改，请重新打开转换窗口','Workbook changed. Reopen the converter.'));
          const commands=pdfTableCommands(output.tables.filter((_,i)=>selected.has(i)),caption.value,content,t);
          await tools.dispatch({kind:'document.batch',commands});
          localData.locate(stringValue(content.nextSheetId),'A1');
        }
        close();
      }catch(error){if(!signal.aborted)status.textContent=message(error)}
      finally{busy=false;form.inert=false;cancel.disabled=false;enable()}
    }
    range.oninput=reset;
    form.append(choose,name,field(range.placeholder,range),inspect,note,status,areas,field(caption.placeholder,caption));
    footer.append(cancel,download,commit);
    dialog.append(element('h3','',label),form,footer);
    dialog.oncancel=e=>{e.preventDefault();if(!busy)close()};
    document.body.append(dialog);dialog.showModal();reset();
  })};
}
