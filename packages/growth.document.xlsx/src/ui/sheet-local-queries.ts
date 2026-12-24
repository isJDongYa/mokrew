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
import type { SingleEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { errorText } from '@mokrew/contracts/schema';
import { readPathListing } from '@mokrew/contracts/action-results';
import { finite, flag, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { reserveWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import {sheetAddress,sheetColumn,sheetRange} from '@mokrew/document/sheet-layout';
import type {WorkbookDataSourceRecord as RecordRow} from '@mokrew/contracts/spreadsheet-package';
import { element, button, field, input } from '@mokrew/workbench/ui/elements';
import { invoke } from '@mokrew/workbench/ui/panel-tools';
import type {DataContext} from './sheet-local-data.js';
import { optionalField, itemAt, records, object, stringValue, type Fields } from '@mokrew/contracts/field-values';

import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import {openQueryEditor,type QueryItem,type QueryResult} from './sheet-query-editor.js';
import {openTextConnection} from './sheet-text-connection.js';
import {openQueryImport,type ImportItem,type ImportSelection} from './sheet-query-import.js';
import type {QueryMatrix} from './sheet-query-plan.js';
import {parseQuerySource,checkedQuery,connectionRows,connectionMatrix,decodeQueryText,folderRows,sourceRows,textMatrix,type QuerySource} from './sheet-query-source.js';

type Book={id:string;revision:number;sheets:Fields[];name:string;version?:string};
const readQueryStatus = reader(shape({
  revision:finite, version:optional(text), dirty:flag, sourceState:optional(text),
}), 'query source status');
type Host={
  tools:SheetTools;context:DataContext;locked:boolean;current:()=>Book;
  selected:()=>SheetSelection|undefined;book:(path:string)=>Promise<Book>;
  records:()=>Promise<RecordRow[]>;grid:(b:Book,s:Fields,r:string)=>Promise<{matrix:QueryMatrix}>;
  read:(id:string,fields:Fields)=>Promise<{document:{revision:number};content:Fields}>;
};
type SourceItem=ImportItem & {path:string;sheet:string};
type Input={name:string;spec:QuerySource;path:string};
const books=['xlsx','xlsm','xltx','xltm'],texts=['csv','tsv','txt'];
const leaf=(path:string)=>path.split(/[\\/]/u).at(-1)??path;
const title=(s:Fields)=>stringValue(s.name);
const equals=(a:QueryMatrix,b:QueryMatrix)=>JSON.stringify(a)===JSON.stringify(b);
const activeTab=(b:Book,name:string)=>b.sheets.find(s=>s.name===name);
const contains=(range:string,selection:SheetSelection)=>{
  const b=sheetRange(range),p=sheetAddress(selection.cell);
  return b&&p&&p.row>=b.start.row&&p.row<=b.end.row&&p.column>=b.start.column&&p.column<=b.end.column;
};
const used=(s:Fields)=>{
  const end=object(s.usedCell);
  return 'A1:'+sheetColumn(Number(end.column)||1)+(Number(end.row)||1);
};
const strip=(value:string)=>value.replace(/\.(?:xlsx|xlsm|xltx|xltm|csv|txt|tsv)$/iu,'');
function dialog(title:string){
  const panel=element('dialog','sheet-source-manager');
  panel.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button('关闭窗口',()=>panel.close(),'x'));
  const body=element('div','sheet-source-body'),actions=element('footer');
  const status=element('div','muted');status.setAttribute('role','status');
  panel.append(header,body,status,actions);
  panel.onclose=()=>panel.remove();
  return {panel,body,actions,status,show(){document.body.append(panel);panel.showModal()}};
}

export function localQueries(host:Host){
  const {tools,context,selected,current,book,grid,locked}=host;
  const {app}=tools,{scope}=context;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const sheets=current().sheets;
  const guard=(source:Book)=>{
    const state=context.current();
    if(!state||state.id!==source.id||state.revision!==source.revision)
      throw Error(t('目标工作簿已更改，请重新预览。','Destination changed. Preview again.'));
  };
  const browse=async(path:string)=>app.api('workspace.browse',{workspace:scope.workspace,path,skipSymbolicLinks:true}).then(readPathListing);
  const choose=(caption:string,extensions?:string[],multiple=false)=>new Promise<string[]>(resolve=>{
    let values:string[]=[];
    const shared={title:caption,...optionalField('workspace', scope.workspace),accept:app.tr('confirm'),
      confirm:async(paths:string[])=>{values=paths},accepted:()=>resolve(values),cancelled:()=>resolve([])};
    openPathPicker(app,extensions?{kind:'file',extensions,multiple,...shared}:{kind:'directory',...shared});
  });
  // An open document can still serve a cached grid after its file disappears.
  // Require the current disk version both when listing and after reading a grid.
  async function verifySource(b:Book){
    const state=await app.api('document.status',{
      ...scope,id:b.id,checkSource:true,keepDraft:true}).then(readQueryStatus);
    if(state.sourceState==='missing')throw Error(t('找不到来源文件，请重新选择来源。','Source file not found. Choose the source again.'));
    if(state.dirty||state.sourceState||b.version!==state.version||b.revision!==state.revision)
      throw Error(t('来源存在未保存的编辑或已更改，请先保存并重新预览。','Save changes to the source and preview again.'));
  }
  async function items(paths:string[]){
    const result:SourceItem[]=[];
    for(const path of paths){
      const file=leaf(path);
      if(/\.(csv|tsv|txt)$/iu.test(file)){
        result.push({name:strip(file),file,sheet:strip(file),text:true,path,
          load:async(e,d)=>textMatrix((await context.file(path,texts)).base64,file,e,d)});
      }else{
        const b=await book(path);
        if(b.id===scope.id)throw Error(t('当前工作簿请使用“从表格/区域获取”。','Use From Table/Range in this workbook.'));
        await verifySource(b);
        for(const sheet of b.sheets){
          if(sheet.kind&&sheet.kind!=='worksheet')continue;
          result.push({name:title(sheet),sheet:title(sheet),file,text:false,path,
            load:async()=>{
              const {matrix}=await grid(b,sheet,used(sheet));
              await verifySource(b);
              return matrix;
            }});
        }
      }
    }
    return result;
  }
  async function folderItems(directory:string,metadata=false){
    const listing=await browse(directory);
    const paths=listing.entries.filter(x=>x.kind==='file'&&!x.name.startsWith('~$')&&/\.(?:xlsx|xlsm|xltx|xltm|csv|tsv|txt)$/iu.test(x.name))
      .sort((a,b)=>a.name.localeCompare(b.name,'zh-CN',{numeric:true})).map(f=>f.path);
    if(!paths.length||paths.length>32)throw Error(t('请选择包含 1 至 32 份工作簿或文本文件的目录。','Select a folder with 1–32 workbook or text files.'));
    const entries=await items(paths);
    if(metadata)for(const path of paths){
      const info=object((await invoke(app,'file_inspect',{path},scope.workspace)).value);
      const modified=Date.parse(stringValue(info.modifiedAt));
      for(const entry of entries.filter(item=>item.path===path)){
        if(Number.isFinite(modified))entry.modified=modified;
        if(typeof info.size==='number')entry.size=info.size;
      }
    }
    return entries;
  }

  async function acquire(spec:QuerySource,path:string):Promise<QueryMatrix>{
    if(spec.kind==='range'){
      if(!spec.sheet || !spec.range) throw new Error(t('工作表来源无效。','Invalid sheet source.'));
      const own=current(),sheet=activeTab(own,spec.sheet);
      if(!sheet)throw Error(t('来源工作表已更名或移除。','Source sheet was renamed or removed.'));
      return sourceRows((await grid(own,sheet,spec.range)).matrix,spec);
    }
    if(!path)throw Error(t('请先选择本地来源，原数据未变。','Choose a local source. Existing data retained.'));
    if(spec.kind==='folder'){
      const files=await folderItems(path);
      return folderRows(spec,async(file,sheet)=>{
        const item=files.find(i=>i.file===file&&i.sheet===sheet);
        if(!item)throw Error(t('目录中缺少所选文件或工作表。','A selected file or sheet is missing.'));
        if(spec.sample&&item.text){
          const data=await context.file(item.path,texts);
          return textMatrix(data.base64,file,spec.encoding,spec.delimiter,true);
        }
        return item.load(spec.encoding,spec.delimiter);
      });
    }
    if(spec.textOptions){
      const raw=decodeQueryText((await context.file(path,texts)).base64,spec.encoding);
      const data=connectionMatrix(connectionRows(raw,spec.textOptions,spec.header),spec.textOptions);
      return sourceRows(data,{...spec,header:1,columns:itemAt(data, 0).map((_,i)=>i)});
    }
    const list=await items([path]);
    const selected=list.find(x=>spec.kind==='text'?x.text:!x.text&&x.sheet===spec.sheet);
    if(!selected)throw Error(t('找不到原工作表或来源类型不符。','The worksheet or source type changed.'));
    return sourceRows(await selected.load(spec.encoding,spec.delimiter),spec);
  }

  // Only this session's explicit selections confer local access. The workbook
  // carries a projection, never an authority to open its own source paths.
  const key=(r:RecordRow)=>'query:'+r.connection+':'+(r.localSpec??r.part);
  const pathOf=(r:RecordRow)=>context.authorized.get(key(r))??(!r.localSpec&&context.authorized.get(r.part)||'');
  async function editor(inputs:Input[],initial:Book,focus?:RecordRow){
    const sources=await host.records();
    const bound=new Set(sources.filter(row=>row.kind==='query').map(row=>row.connection));
    const rows=sources.filter(row=>{
      if(row.kind==='query')return true;
      if(row.kind!=='connection'||!row.localSpec||bound.has(row.connection))return false;
      // A folder sample may retain only its recipe. List it once even
      // without a worksheet, but never infer access from the saved name.
      try{
        const source=parseQuerySource(row.localSpec);
        return source.kind==='folder'&&!inputs.some(input=>input.name===row.title&&JSON.stringify(input.spec)===row.localSpec);
      }catch{return false}
    });
    const existing:QueryItem[]=[];
    for(const row of rows){
      const name=row.title||row.sheet||'Query';
      let spec:QuerySource|undefined;
      try{if(row.localSpec)spec=parseQuerySource(row.localSpec)}catch{ /* cached results only */ }
      const path=pathOf(row);
      if(spec&&(path||spec.kind==='range')&&!row.refresh?.disabled&&!locked){
        const source=spec;
        const sheet=activeTab(initial,row.sheet??'');
        const origin=sheet?.id&&row.reference&&row.connection&&!object(sheet.protection).sheet
          ?{sheetId:stringValue(sheet.id),range:row.reference}:undefined;
        existing.push({name,steps:source.steps,matrix:[],...optionalField('origin', origin),connectionOnly:row.kind==='connection',reload:()=>acquire(source,path)});
        continue;
      }
      const sheet=activeTab(initial,row.sheet??'');
      let matrix:QueryMatrix=[];
      try{if(sheet&&row.reference)matrix=(await grid(initial,sheet,row.reference)).matrix}
      catch{ /* A single unavailable table must not hide the other queries. */ }
      const unavailable=row.kind==='connection'
        ?t('此连接没有输出表。请在数据管理中重新选择目录。','No output table. Select the folder again in Data Management.')
        :locked||row.refresh?.disabled||!spec
        ?t('只读预览，保留已保存的结果。','Read-only preview of the saved result.')
        :t('正在预览保存的结果。请在数据管理中重新选择本地来源。','Showing saved results. Choose the local source in Data Management.');
      existing.push({name,matrix,unavailable,connectionOnly:row.kind==='connection',reload:async()=>matrix});
    }
    const selections=await Promise.all(inputs.map(async input=>{
      const reload=()=>acquire(input.spec,input.path);
      return {name:input.name,matrix:await reload(),reload,steps:input.spec.steps};
    }));
    guard(initial);
    async function output(results:QueryResult[],replace?:{row:RecordRow;input:Input;sheetId:string}){
      if(replace&&(results.length!==1||!results[0]?.replacementConfirmed))throw Error('请确认原查询的输出位置。');
      guard(initial);
      const names=new Set(initial.sheets.map(s=>title(s).toLowerCase()));
      const existing=new Set((await host.records()).map(row=>row.connection));
      const commands:SingleEdit[]=[],paths=new Map<string,string[]>();
      let destination:{sheet:string;ref:string}|undefined;
      for(const result of results){
        const input=replace?.input??itemAt(inputs, result.index);
        const spec={...input.spec,steps:result.steps};
        const serialized=JSON.stringify(spec);
        parseQuerySource(serialized);
        const matrix=checkedQuery(await acquire(spec,input.path),result.steps);
        if(!equals(matrix,result.matrix))throw Error(t('来源内容已变化，请在编辑器中立即更新。','Source changed. Refresh the preview.'));
        const name=reserveWorksheetName(result.name, names, 'Query', replace ? 'copy' : 'query');
        const reuse=replace?{connectionId:Number(replace.row.connection)}:{};
        const localQuery={name:replace?replace.row.title:name,spec:serialized,...reuse,...(result.onlyConnection?{onlyConnection:true}:{})};
        if(replace){
          // Release and recreate the output in the same AST transaction. Keep the
          // existing connection ID and do not grant a second source permission.
          commands.push({kind:'sheet.deleteTable',sheetId:replace.sheetId,queryRelease:{
            part:replace.row.part,connectionId:Number(replace.row.connection),range:replace.row.reference??'',confirmed:true,spec:serialized}});
          if(result.onlyConnection)continue;
        }
        if(input.path)paths.set(serialized,[...paths.get(serialized)??[],input.path]);
        if(result.pivot){
          if(result.onlyConnection)throw Error('透视表不能同时仅创建连接。');
          const target=result.destination;
          const present=target&&sheets.find(s=>s.id===target.sheetId);
          if(target&&(!present||object(present.protection).sheet))throw Error('目标区域不可用。');
          if(!replace)commands.push({kind:'workbook.importDelimitedSheet',name,values:matrix,localQuery:{...localQuery,onlyConnection:true}});
          if(!target)commands.push({kind:'workbook.addSheet',name,position:0});
          const {row,column,value,op}=result.pivot;
          const names=itemAt(matrix, 0);
          const cell=target?.startCell??'A1';
          commands.push({kind:'sheet.createPivotTable',name:'',range:'A1:'+sheetColumn(names.length)+matrix.length,
            querySource:{spec:serialized,values:matrix,...reuse,...(replace?{blank:true}:{})},sheetId:target?.sheetId??'@new:'+name,
            destination:cell,rowField:names.indexOf(row),columnField:column?names.indexOf(column):null,
            valueField:names.indexOf(value),subtotal:op});
          destination={sheet:present?title(present):name,ref:cell};
        }else if(result.destination&&!localQuery.onlyConnection){
          const {sheetId,startCell}=result.destination,point=sheetAddress(startCell);
          const target=sheets.find(s=>s.id===sheetId);
          if(!point||!target||object(target.protection).sheet)throw Error('目标区域不可用。');
          const review=(await host.read(scope.id,{view:'delimitedTarget',sheetId,startCell,rowCount:matrix.length,columnCount:itemAt(matrix, 0).length})).content;
          if(review.collisionCount||typeof review.targetDigest!=='string'||!review.targetDigest)throw Error('目标区域含有数据或不可写，请选取空白区域。');
          const end=sheetColumn(point.column+itemAt(matrix, 0).length-1)+(point.row+matrix.length-1);
          commands.push({kind:'sheet.setRange',sheet:sheetId,startCell,values:matrix,delimitedTarget:{targetDigest:review.targetDigest,allowOverwrite:false}},
            {kind:'sheet.addTable',sheetId,range:startCell+':'+end,columns:itemAt(matrix,0),localQuery});
          destination={sheet:title(target),ref:startCell};
        }else{
          commands.push({kind:'workbook.importDelimitedSheet',name,values:matrix,localQuery});
          if(!localQuery.onlyConnection)destination={sheet:name,ref:'A1'};
        }
      }
      if(!commands.length)throw Error('请先选择要输出的查询。');
      guard(initial);
      await tools.dispatch(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands});
      const rows=await host.records();
      if(replace?.input.path){
        const saved=rows.find(r=>r.kind==='connection'&&r.connection===replace.row.connection);
        if(saved?.localSpec)context.authorized.set(key(saved),replace.input.path);
      }
      for(const r of rows){
        if(r.kind!=='connection'||existing.has(r.connection))continue;
        const path=paths.get(r.localSpec??'')?.shift();
        if(path)context.authorized.set(key(r),path);
      }
      if(destination){
        const view=await host.read(scope.id,{view:'workbench'});
        const id=activeTab({...initial,sheets:records(object(view.content.workbook).sheets)},destination.sheet)?.id;
        if(id)context.locate(String(id),destination.ref);
      }
    }
    const changeExisting=async(result:QueryResult)=>{
      guard(initial);
      const row=rows[result.index];
      if(row?.kind!=='query'||!row.localSpec||existing[result.index]?.unavailable)throw Error('此查询只允许预览。');
      const spec=parseQuerySource(row.localSpec);
      if(result.replacementConfirmed){
        const origin=existing[result.index]?.origin;
        if(!origin||!row.connection||origin.range!==row.reference)throw Error('找不到原查询输出，请重新打开编辑器。');
        await output([result],{row,input:{name:row.title,spec,path:pathOf(row)},sheetId:origin.sheetId});
        return;
      }
      const nextSpec=JSON.stringify({...spec,steps:result.steps});
      parseQuerySource(nextSpec);
      const path=pathOf(row);
      const matrix=checkedQuery(await acquire(spec,path),result.steps);
      if(!equals(matrix,result.matrix))throw Error('来源内容已变化，请先更新预览。');
      assertLayout(row,matrix);
      await writeResult(row,initial,matrix,path,spec,nextSpec);
      if(path)context.authorized.set(key({...row,localSpec:nextSpec}),path);
    };
    const selectedIndex=rows.findIndex(row=>focus?row.part===focus.part:inSelection(row));
    guard(initial);
    openQueryEditor(tools,{items:selections,existing,selectedItem:Math.max(0,selections.length-1),
      ...optionalField('selectedExisting', !selections.length&&selectedIndex>=0?selectedIndex:undefined),
      sheets:sheets.filter(s=>s.hidden!==true).map(s=>({id:stringValue(s.id),name:title(s)})),output,
      ...(!locked && {add:async kind=>{guard(initial);return fromFiles(kind==='folder')},
      update:changeExisting})});
  }

  async function fromFiles(folder=false,supplied?:string[]):Promise<boolean>{
    const state=current();
    const pickFiles=()=>choose(t('选择来源文件','Choose source files'),[...books,...texts],true);
    const paths=supplied??(folder?await choose(t('选择数据文件夹','Choose data folder')):await pickFiles());
    if(!paths.length)return false;
    const inputs=folder?await folderItems(itemAt(paths, 0),true):await items(paths);
    if(!inputs.length)throw Error('没有可读取的工作表或本地文件。');
    guard(state);
    const selection=(s:ImportSelection,listing=false):Input=>{
      const selected=s.indexes.map(i=>itemAt(inputs, i));
      const item=itemAt(selected, 0);
      const name=folder?leaf(itemAt(paths, 0)):item.file;
      const spec:QuerySource={version:1,kind:folder?'folder':item.text?'text':'workbook',name,
        header:s.header,columns:s.columns,encoding:s.encoding,delimiter:s.delimiter,steps:[],
        ...(folder?{files:selected.map(i=>({file:i.file,sheet:i.sheet})),skipErrors:s.skipErrors,listFiles:listing}:{sheet:item.sheet})};
      return {spec,name:folder?(listing?'目录-':'合并结果-')+name:item.name,path:folder?itemAt(paths, 0):item.path};
    };
    openQueryImport(tools,{folder,items:inputs.slice(),
      ...optionalField('add', folder?undefined:async()=>{
        const newItems=await items(await pickFiles());
        if(newItems.some(n=>inputs.some(i=>i.file===n.file)))throw Error('已添加同名文件。');
        inputs.push(...newItems);return newItems;
      }),
      submit:async rows=>{
        const selected:Input[]=[];
        for(const s of rows){
          const merged=selection(s);
          if(folder&&s.sampleIndex!==undefined){
            const sample=selection({...s,indexes:[s.sampleIndex]});
            sample.name='转换示例文件-'+sample.spec.name;
            sample.spec.sample=true;
            selected.push(sample);
          }
          selected.push(merged);
        }
        return editor(selected,state);
      },
      custom:async files=>{
        const indexes=files.map(name=>inputs.findIndex(i=>i.file===name)).filter(i=>i>=0);
        if(!indexes.length)throw Error('请选择文件。');
        await editor([selection({header:1,columns:[0,1],indexes,encoding:'auto',delimiter:'auto',skipErrors:false},true)],state);
      }});
    return true;
  }
  function fromRange(){
    const state=current(),selection=selected();
    const sheet=sheets.find(s=>s.id===selection?.sheet);
    if(!selection||!sheet)return;
    const table=records(sheet.tables).find(item=>contains(stringValue(item.range),selection));
    const start=async(range:string)=>{
      const b=sheetRange(range);
      if(!b||b.sheet||b.end.row<=b.start.row)throw Error(t('请选择包含标题及数据的区域。','Include headers and at least one data row.'));
      const spec:QuerySource={version:1,kind:'range',name:stringValue(table?.displayName??table?.name)||title(sheet),
        sheet:title(sheet),range,header:1,columns:Array.from({length:b.end.column-b.start.column+1},(_,i)=>i),
        encoding:'auto',delimiter:'auto',steps:[]};
      await editor([{name:spec.name,spec,path:''}],state);
    };
    if(table){app.act(()=>start(stringValue(table.range)));return}
    const p=dialog(t('从表格/区域获取','From Table/Range'));
    const area=input(t('数据区域','Range'),selection.range);
    p.body.append(element('strong','',title(sheet)),field(area.placeholder,area));
    p.actions.append(button(app.tr('cancel'),()=>p.panel.close()),button(app.tr('confirm'),async()=>{
      try{await start(area.value.trim().replaceAll('$','').toUpperCase());p.panel.close()}
      catch(e){p.status.textContent=errorText(e)}
    },undefined,'primary-button'));
    p.show();area.select();
  }

  const inSelection=(row:RecordRow)=>{
    const s=selected();
    return row.kind==='query'&&s&&sheets.find(i=>i.id===s.sheet)?.name===row.sheet&&row.reference&&contains(row.reference,s);
  };
  async function changeSource(row:RecordRow){
    const state=current();
    const spec=row.localSpec?parseQuerySource(row.localSpec):undefined;
    const isLink=row.kind==='external-book';
    if(spec?.kind==='range')throw Error('此查询来自当前工作簿。');
    const [path]=await choose(t('选择本地来源','Choose local source'),
      isLink||spec?.kind==='workbook'?books:spec?.kind==='folder'?undefined:texts);
    if(!path)return false;
    if(isLink){
      const data=await context.file(path,books);
      guard(state);
      await tools.dispatch({kind:'workbook.replaceLinkedWorkbook',part:row.part,path,base64:data.base64});
      context.authorized.set(row.part,path);
    }else{
      if(spec){
        const preview=checkedQuery(await acquire(spec,path),spec.steps);
        assertLayout(row,preview);
      }
      guard(state);
      context.authorized.set(key(row),path);
    }
    return true;
  }
  function assertLayout(row:RecordRow,matrix:QueryMatrix){
    const range=row.reference&&sheetRange(row.reference);
    if(range&&(matrix.length!==range.end.row-range.start.row+1||matrix[0]?.length!==range.end.column-range.start.column+1))
      throw Error(t('来源大小与查询结果范围不一致，已保留原数据。','Source size changed. Existing data retained.'));
  }
  async function update(row:RecordRow,version:Book){
    if(row.refresh?.disabled)throw Error('此查询已禁用刷新。');
    if(row.kind==='external-book'){
      const path=context.authorized.get(row.part);
      if(!path)throw Error('请先选择本地来源。');
      const data=await context.file(path,books);
      guard(version);
      await tools.dispatch({kind:'workbook.refreshLinkedWorkbook',path,part:row.part,base64:data.base64});
      return;
    }
    const spec=row.localSpec?parseQuerySource(row.localSpec):undefined;
    const path=spec?.kind==='range'?'':pathOf(row);
    if(!path&&spec?.kind!=='range')throw Error('请先在数据管理中选择本地来源。');
    const matrix=spec?checkedQuery(await acquire(spec,path),spec.steps):textMatrix((await context.file(path,texts)).base64,path,'auto','auto');
    await writeResult(row,version,matrix,path,spec);
  }
  async function writeResult(row:RecordRow,version:Book,matrix:QueryMatrix,path:string,spec?:QuerySource,nextSpec?:string){
    if(locked)throw Error('请先启用编辑。');
    const [fields,...values]=matrix;
    if(!fields||!values.length)throw Error('来源缺少字段或数据。');
    const target=sheets.find(s=>s.name===row.sheet),b=sheetRange(row.reference??'');
    if(!target||!b||object(target.protection).sheet)throw Error('目标不可编辑。');
    guard(version);
    await tools.dispatch({kind:'sheet.setRange',sheet:stringValue(target.id),startCell:sheetColumn(b.start.column)+(b.start.row+1),values,
      queryRefresh:{part:row.part,range:row.reference??'',connectionId:Number(row.connection),path,fields:fields.map(stringValue),
        ...(spec?{sourceKind:spec.kind}:{}),...(nextSpec?{nextSpec}:{})}});
  }

  async function refresh(all:boolean,one?:RecordRow){
    const initial=current(),found=await host.records();
    guard(initial);
    const list=one?[one]:found.filter(row=>all?(row.kind==='query'||row.kind==='external-book'):inSelection(row));
    const p=dialog(all?t('全部刷新','Refresh All'):t('刷新数据','Refresh Data'));
    p.panel.classList.add('sheet-refresh-report');
    p.body.append(element('p','',t('只读取已选取的本地来源，刷新会更新下列区域。','Only selected local sources will update these ranges.')));
    const line=(row:RecordRow)=>[row.title,row.sheet,row.reference].filter(Boolean).join(' · ');
    for(const row of list)p.body.append(element('div','',line(row)));
    const close=button(list.length?app.tr('cancel'):t('关闭','Close'),()=>p.panel.close());
    p.actions.append(close);
    if(list.length){
      const submit=button(t('刷新','Refresh'),async()=>{
        submit.disabled=close.disabled=true;
        p.panel.oncancel=e=>e.preventDefault();
        const exit=p.panel.querySelector<HTMLButtonElement>('header button');
        if(exit)exit.disabled=true;
        let successes=0,version=initial;
        p.body.replaceChildren();
        for(const row of list){
          try{
            await update(row,version);successes++;version=current();
            p.body.append(element('div','',line(row)+' · '+t('已刷新','Refreshed')));
          }catch(e){
            p.body.append(element('div','',line(row)+' · '+errorText(e)+' · '+t('保留原数据','Original retained')));
          }
        }
        p.status.textContent=t('刷新完成','Refresh complete')+' '+successes+' / '+list.length;
        p.panel.oncancel=null;submit.remove();if(exit)exit.disabled=false;
        close.replaceWith(button(t('关闭','Close'),()=>p.panel.close()));
      },undefined,'primary-button');
      p.actions.append(submit);
    }else p.status.textContent=t('没有可刷新来源','No refreshable sources');
    p.show();
  }

  async function textSetup(path:string,previous?:QuerySource){
    return openTextConnection(tools,leaf(path),(await context.file(path,texts)).base64,previous);
  }
  async function standalone(path:string,version:Book,rows:RecordRow[]){
    const spec=await textSetup(path);
    if(!spec)return;
    const values=checkedQuery(await acquire(spec,path),[]);
    const name=strip(leaf(path));
    const recipe=JSON.stringify(spec);
    guard(version);
    await tools.dispatch({kind:'workbook.importDelimitedSheet',name,values,
      localQuery:{name,onlyConnection:true,spec:recipe}});
    const saved=(await host.records()).find(r=>r.kind==='connection'&&r.localSpec===recipe&&!rows.some(old=>old.connection===r.connection));
    if(saved)context.authorized.set(key(saved),path);
    return saved;
  }
  function workbookAsText(file:string,adding:boolean):Promise<boolean>{
    return new Promise(resolve=>{
      const message=dialog(t('文件连接失败','Connection failed'));
      message.panel.classList.add('sheet-connection-error');
      message.body.append(element('strong','',leaf(file)),element('p','',adding?
        t('工作簿无法直接建立文本连接。可以从文件获取数据，再选择所需工作表。',
          'A workbook cannot be attached as a text connection. Import the file to choose its worksheets.'):
        t('现有连接只接受 CSV、TSV 或 TXT 文件。已保留原连接和工作表数据。',
          'Choose a CSV, TSV or TXT file for this text connection. The connection and sheet data were retained.')));
      message.actions.append(button(adding?app.tr('cancel'):t('确定','OK'),()=>message.panel.close()));
      if(adding)message.actions.append(button(t('从文件获取','Import from file'),()=>message.panel.close('import'),undefined,'primary-button'));
      message.panel.addEventListener('close',()=>resolve(message.panel.returnValue==='import'),{once:true});
      message.show();
    });
  }
  function properties(row:RecordRow,original:QuerySource|undefined,state:Book,done:()=>Promise<void>){
    const form=dialog(t('连接属性','Connection properties'));
    form.panel.classList.add('sheet-connection-properties');
    const title=input(t('连接名称','Connection name'),row.title);
    const description=input(t('说明','Description'),row.description??'');
    const fileName=element('span','connection-file'),note=element('p','muted');
    const sourceInfo=element('output','connection-source');
    const editable=!!original&&!locked;
    title.readOnly=description.readOnly=!editable;
    const currentPath=pathOf(row);
    let path=currentPath,spec=original;
    const preview=()=>{
      const name=spec?.name||row.textSourceName||'';
      fileName.textContent=name;
      fileName.title=path||name;
      sourceInfo.textContent=path||name;
      note.textContent=!original?t('已保留文件内的外部连接。仅显示来源文件名，不自动访问。',
        'External connection retained. Only the file name is shown. No source is accessed.'):
        path!==currentPath?t('已选择新的数据源，确认后生效。','The new source will be used after confirmation.'):
        !path?t('打开后请重新选择本地源。','Select a local source for this session.'):'';
    };
    const browse=button(t('浏览(B)…','Browse…'),async()=>{
      if(!editable||browse.disabled)return;
      browse.disabled=save.disabled=true;
      form.status.textContent='';
      try{
        const [next]=await choose(t('选择本地来源','Choose local source'),[...texts,...books]);
        if(!next||!form.panel.open)return;
        if(!/\.(?:csv|tsv|txt)$/iu.test(next)){
          await workbookAsText(next,false);
          return;
        }
        const selected=await textSetup(next,spec);
        if(!selected)return;
        guard(state);
        spec=selected;path=next;preview();
      }catch(error){form.status.textContent=errorText(error)}
      finally{browse.disabled=save.disabled=false}
    });
    browse.disabled=!editable;
    const fileRow=element('div','connection-file-row');
    fileRow.append(element('span','',t('连接文件','Connection file')),fileName,browse);
    const details=element('div','connection-file-row');
    details.append(element('span','',t('连接','Connection')),sourceInfo);
    form.body.append(field(title.placeholder,title),field(description.placeholder,description),
      element('div','',t('连接类型　文本文件','Connection type    Text file')),fileRow,details,note);
    const save=button(app.tr('confirm'),async()=>{
      if(save.disabled||!editable||!spec)return;
      save.disabled=browse.disabled=true;
      try{
        guard(state);
        const next=JSON.stringify(spec);
        const changes={...(title.value.trim()!==row.title?{name:title.value.trim()}:{}),
          ...(description.value!==(row.description??'')?{description:description.value}:{}),
          ...(spec!==original&&next!==row.localSpec?{localSpec:next}:{})};
        if(Object.keys(changes).length)await tools.dispatch({kind:'workbook.setConnection',connectionId:Number(row.connection),...changes});
        if(path)context.authorized.set(key({...row,...optionalField('localSpec', changes.localSpec??row.localSpec)}),path);
        form.panel.close();
        await done();
      }catch(error){form.status.textContent=errorText(error)}
      finally{save.disabled=browse.disabled=false}
    },undefined,'primary-button');
    form.actions.append(button(editable?app.tr('cancel'):t('关闭','Close'),()=>form.panel.close()));
    if(editable)form.actions.append(save);
    preview();form.show();
  }

  // Present one row per connection and result, with unbound connections
  // retained. A refresh never executes the provider saved by another app.
  async function manager(mode:'manage'|'connections'|'editor',focus?:string){
    if(mode==='editor')return editor([],current());
    const state=current(),rows=await host.records();
    guard(state);
    const queries=rows.filter(r=>r.kind==='query');
    const visible=rows.filter(r=>mode==='connections'?r.kind==='connection'&&!queries.some(q=>q.connection===r.connection&&(q.dataType==='Power Query'||q.localSpec)):
      r.kind!=='connection'||!queries.some(q=>q.connection===r.connection));
    const p=dialog(mode==='connections'?t('工作簿连接','Workbook Connections'):t('数据管理','Data Management'));
    const list=element('select'),detail=element('section'),actions=element('div','sheet-source-buttons');
    list.setAttribute('aria-label',t('连接与查询','Connections and queries'));list.size=7;
    const rowKey=(r:RecordRow)=>r.part+'|'+r.connection;
    for(const row of visible)list.add(new Option([row.title,row.sheet,row.reference].filter(Boolean).join(' · '),rowKey(row)));
    const index=visible.findIndex(r=>focus?rowKey(r)===focus:inSelection(r));
    list.selectedIndex=index>=0?index:visible.length?0:-1;
    const selected=()=>visible[list.selectedIndex];
    function run(name:string,fn:()=>Promise<unknown>,disabled=false){
      const b=button(name,async()=>{
        if(b.disabled)return;
        b.disabled=true;p.status.textContent='';
        try{guard(state);await fn()}catch(error){p.status.textContent=errorText(error)}
        finally{b.disabled=disabled}
      });
      b.disabled=disabled;actions.append(b);
    }
    const render=()=>{
      const row=selected();
      actions.replaceChildren();detail.replaceChildren();
      const add=async(folder=false)=>{
        if(mode==='connections'){
          const [path]=await choose(t('选择连接文件','Choose connection file'),[...books,...texts]);
          if(!path)return;
          if(/\.(csv|tsv|txt)$/iu.test(path)){
            const saved=await standalone(path,state,rows);
            if(saved){p.panel.close();await manager(mode,rowKey(saved))}
            return;
          }
          if(!await workbookAsText(path,true)||!p.panel.open)return;
          guard(state);
          if(await fromFiles(false,[path]))p.panel.close();
        }else if(await fromFiles(folder))p.panel.close();
      };
      run(mode==='connections'?t('添加(A)…','Add…'):t('从文件获取(F)…','From File…'),()=>add(),locked);
      if(mode!=='connections')run(t('从文件夹获取(J)…','From Folder…'),()=>add(true),locked);
      if(!row){
        detail.append(element('div','muted',t('暂无数据','No data yet')));
        p.status.textContent=t('连接(0)','Connections (0)');
        return;
      }
      const link=row.kind==='external-book';
      let spec:QuerySource|undefined;
      if(row.localSpec){
        try{spec=parseQuerySource(row.localSpec)}
        catch{detail.append(element('div','muted',t('查询设置无效，已保留现有结果。','Invalid query settings. Existing results retained.')))}
      }
      const path=link?context.authorized.get(row.part):pathOf(row);
      detail.append(element('strong','',row.title),
        element('div','',[row.sheet,row.reference,spec?.name,spec?.sheet,spec?.range].filter(Boolean).join(' · ')),
        element('div','',path?t('已选来源','Selected source')+' · '+path:spec?.kind==='range'?t('当前工作簿','This workbook'):t('未选择本地源','No local source selected')));
      if(row.detail)detail.append(element('div','muted',row.detail.slice(0,12).join(' · ')));
      const standaloneText=row.kind==='connection'&&row.dataType==='6'&&(spec?.kind==='text'||!spec&&!!row.textSourceName)&&!queries.some(q=>q.connection===row.connection);
      if(standaloneText){
        run(t('属性(P)…','Properties…'),async()=>properties(row,spec,state,async()=>{
          p.panel.close();await manager(mode,rowKey(row));
        }));
      }
      if((spec||link||row.kind==='query')&&!standaloneText){
        run(t('更改源','Change source'),async()=>{
          if(await changeSource(row)){
            p.panel.close();await manager(mode,rowKey(row));
          }
        },locked||spec?.kind==='range');
        if(spec)run(t('预览','Preview'),async()=>{
          if(row.kind==='query')await editor([],state,row);
          else await editor([{name:row.title,spec,path:path??''}],state);
          p.panel.close();
        });
        if(row.kind!=='connection')run(t('刷新数据','Refresh data'),async()=>{
          p.panel.close();await refresh(false,row);
        },locked||!!row.refresh?.disabled);
      }
      if(row.kind==='connection'&&!queries.some(q=>q.connection===row.connection)){
        run(t('删除(D)','Remove'),async()=>{
          if(!await confirmRemoval(row.title))return;
          guard(state);
          await tools.dispatch({kind:'workbook.removeConnection',connectionId:Number(row.connection)});
          context.authorized.delete(key(row));
          p.panel.close();await manager(mode);
        },locked);
      }
      p.status.textContent=t('连接','Connections')+' ('+visible.length+')';
    };
    function confirmRemoval(name:string){
      return new Promise<boolean>(resolve=>{
        const confirm=dialog(t('删除连接','Remove connection'));
        confirm.body.append(element('p','',t('确认删除连接 ','Remove connection ')+name+'?'));
        confirm.actions.append(button(app.tr('cancel'),()=>confirm.panel.close()),
          button(app.tr('confirm'),()=>confirm.panel.close('remove'),undefined,'primary-button'));
        confirm.panel.addEventListener('close',()=>resolve(confirm.panel.returnValue==='remove'),{once:true});
        confirm.show();
      });
    }
    list.onchange=render;render();
    p.body.classList.add('sheet-source-list');p.body.append(list,actions,detail);
    p.actions.append(button(t('关闭','Close'),()=>p.panel.close()));
    p.show();
  }
  return {fromFiles,fromRange,manager,refresh,changeSource,pathOf};
}
