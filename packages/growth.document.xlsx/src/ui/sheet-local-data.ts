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
import type { SingleEdit, SpreadsheetEdit, SheetTools, WorkbookContext, SheetSelection } from './sheet-workbench.js';
import { readPathListing } from '@mokrew/contracts/action-results';
import { finite, isObject, reader, shape, text } from '@mokrew/contracts/response-checks';
import { readOpened, readRevision } from './sheet-action-results.js';
import { readDataSources } from './workbook-package-results.js';
import { readSheetSettings } from './sheet-inputs.js';
import { reserveWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import {openEditLinks} from './sheet-edit-links.js';
import {bookOutputMenu} from './sheet-book-output.js';
import type {PathListing} from '@mokrew/contracts/paths';
import type {WorkbookDataSourceRecord} from '@mokrew/contracts/spreadsheet-package';
import {sheetColumn,sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import {gridValue,localPanel,selectField} from './sheet-local-panels.js';
import {localQueries} from './sheet-local-queries.js';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { createDocumentFile } from '@mokrew/workbench/ui/panel-tools';

type Scalar=string|number|boolean|null;
type Matrix=Scalar[][];
type Source={id:string;revision:number;name:string;sheets:Fields[]};
export type DataContext={counts:()=>Fields;scope:WorkbookContext['scope'];file:(path:string,extensions:readonly string[])=>Promise<OfficeFile>;
  current:()=>{id:string;revision:number;name:string;path?:string;shared?:boolean}|undefined;locate:(sheet:string,ref:string)=>void;
  authorized:Map<string,string>};
type State={id:string;revision:number;name:string};
const readPreview = reader(shape({
  document: shape<State>({id:text, revision:finite, name:text}), content:isObject,
}), 'workbook preview');
const pathName=(path:string)=>path.split(/[\\/]/u).at(-1)??path;
const tableExt=['xlsx','xlsm','xltx','xltm'];
const title=(s:Fields)=>stringValue(s.name);
const used=(s:Fields)=>{
  const end=object(s.usedCell);
  return 'A1:'+sheetColumn(Number(end.column)||1)+(Number(end.row)||1);
};
function preview(matrix:Matrix){
  const table=element('table','sheet-table-style-preview');
  for(const line of matrix.slice(0,6)){
    const row=table.insertRow();for(const v of line.slice(0,6)){const c=row.insertCell();c.textContent=c.title=stringValue(v)}
  }
  return table;
}
function joinRows(matrices:Matrix[],byKey:boolean){
  const base=itemAt(matrices, 0);
  if(!byKey){
    const labels=[...new Set(matrices.flatMap(m=>itemAt(m, 0).map(String)))];
    const rows:Matrix=[labels];
    for(const m of matrices){
      const names=itemAt(m, 0).map(String);
      if(names.some(k=>!k||k==='null')||new Set(names).size!==names.length)throw Error('合并时首行应为不重复的字段名。');
      const indexes=labels.map(n=>names.indexOf(n));
      for(const row of m.slice(1))rows.push(indexes.map(i=>row[i]??null));
    }
    return rows;
  }
  const result=base.map(row=>[...row]);
  for(const m of matrices.slice(1)){
    const other=new Map<Scalar,Scalar[]>();
    for(const row of m.slice(1)){
      const key=row[0]??null;
      if(key===null||key==='')continue;
      if(other.has(key))throw Error('匹配列包含重复值，请先去重。');
      other.set(key,row.slice(1));
    }
    itemAt(result, 0).push(...itemAt(m, 0).slice(1));
    for(const row of result.slice(1))row.push(...(other.get(row[0]??null)??Array<null>(itemAt(m, 0).length-1).fill(null)));
  }
  return result;
}

export function workbookTools(tools:SheetTools,context:DataContext,sheets:Fields[],selected:()=>SheetSelection|undefined,locked:boolean){
  const {app}=tools,{scope,file}=context;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const guard=(state:State)=>{
    const cur=context.current();
    if(!cur||state.id!==cur.id||state.revision!==cur.revision)throw Error(t('工作簿已更改，请重新预览。','Workbook changed. Preview again.'));
  };
  const read=async(id:string,fields:Fields)=>app.api('document.preview',{...scope,id,...fields}).then(readPreview);
  const current=()=>{
    const target=context.current();
    if (!target) throw new Error('No workbook is open');
    return {...target,sheets};
  };
  async function book(path:string){
    const state=await app.api('document.open',{...scope,path,editor:context.current()?.shared===true}).then(readOpened);
    const result=await read(state.id,{view:'workbench'});
    return {...result.document,sheets:records(object(result.content.workbook).sheets)};
  }
  const titles=()=>new Set(sheets.map(s=>title(s).toLowerCase()));
  const pick=(caption:string,extensions:string[],multiple:boolean,next:(paths:string[])=>Promise<void>)=>{
    let selected:string[]=[];
    openPathPicker(app,{kind:'file',title:caption,...optionalField('workspace', scope.workspace),accept:app.tr('confirm'),extensions,multiple,
      confirm:async paths=>{selected=paths},accepted:()=>app.act(()=>next(selected))});
  };
  const folder=(name:string,next:(dir:PathListing)=>Promise<void>)=>{
    let directory:PathListing;
    openPathPicker(app,{kind:'directory',title:name,...optionalField('workspace', scope.workspace),accept:app.tr('confirm'),
      confirm:async([path])=>{directory=await app.api('workspace.browse',{path,workspace:scope.workspace}).then(readPathListing)},
      accepted:()=>app.act(()=>next(directory))});
  };
  async function grid(source:Source,sheet:Fields,range:string,find?:RegExp){
    const b=sheetRange(range.trim());
    if(!b||b.sheet)throw Error(t('请检查区域。','Check the range.'));
    const width=b.end.column-b.start.column+1,height=b.end.row-b.start.row+1;
    if(width>128||width*height>50000)throw Error('请选择不超过 128 列、50000 个单元格的区域。');
    const matrix:Matrix=Array.from({length:height},()=>Array<null>(width).fill(null));
    for(let start=b.start.row;start<=b.end.row;start+=64){
      const response=await read(source.id,{view:'grid',sheet:sheet.id,rowStart:start,rowCount:Math.min(64,b.end.row-start+1),
        columnStart:b.start.column,columnCount:width});
      if(response.document.revision!==source.revision)throw Error('源工作簿发生变更，请重新预览。');
      for(const r of records(response.content.rows))for(const c of records(r.cells)){
        if(find&&find.test(stringValue(c.formulaBarValue)))return {matrix,ref:stringValue(c.ref)};
        const line=matrix[Number(c.row)-b.start.row],i=Number(c.column)-b.start.column;
        if(line&&i>=0&&i<width)line[i]=gridValue(c);
      }
    }
    return {matrix,ref:''};
  }
  function showData(anchor:HTMLElement,caption:string,items:{name:string;range:string;load:(range:string)=>Promise<Matrix>}[]){
    if(!items.length)throw Error(t('没有可用的本地数据。','No available local data.'));
    const source=current();
    const which=selectField(t('数据来源','Source'),items.map((v,i)=>[String(i),v.name]));
    const area=input(t('读取范围','Range'),itemAt(items, 0).range);
    const name=input(t('新工作表名称','New worksheet'),reserveWorksheetName(itemAt(items, 0).name,titles(),'Sheet','query'));
    const sample=element('div');
    let data:Matrix|undefined,seq=0;
    const p=localPanel(tools,anchor,caption,t('输出到新工作表','Load to new sheet'),async()=>{
      guard(source);if(!data)return;
      await tools.dispatch({kind:'workbook.importDelimitedSheet',name:name.value.trim(),values:data});p.close();
    });
    const render=async()=>{
      data=undefined;p.action.disabled=true;sample.replaceChildren();
      const request=++seq;
      try{
        const matrix=await itemAt(items, which.selectedIndex).load(area.value);
        if(seq!==request)return;
        if(!matrix.length||!matrix[0]?.length)throw Error('没有可输出的数据。');
        data=matrix;sample.append(preview(matrix));p.status.textContent=matrix.length+' × '+matrix[0].length+' · '+t('只载入值','Values only');
        p.action.disabled=locked;
      }catch(e){if(seq===request)p.status.textContent=String(e)}
    };
    which.onchange=()=>{
      const item=itemAt(items, which.selectedIndex);
      area.value=item.range;area.disabled=!item.range;name.value=reserveWorksheetName(item.name,titles(),'Sheet','query');void render();
    };
    area.oninput=()=>{seq++;p.action.disabled=true;sample.replaceChildren()};
    area.onchange=()=>void render();
    area.disabled=!area.value;
    p.body.append(field(which.ariaLabel??'',which),field(area.placeholder,area),field(name.placeholder,name),sample);
    p.open();void render();
  }
  async function sourceRecords(){
    const found:WorkbookDataSourceRecord[]=[];
    for(let offset=0;;){
      const result=(await read(scope.id,{view:'workbook-package',section:'data-sources',offset,query:''})).content;
      const { rows:list, total } = readDataSources(result);
      found.push(...list.filter(r=>['external-book','query','connection'].includes(r.kind)));
      offset+=list.length;
      if(!list.length||offset>=(total??offset))break;
    }
    return found;
  }
  const editLinks=()=>tools.action(['编辑链接','Edit links'],'link',()=>app.act(async()=>{
    const state=current();
    const rows=async()=>{
      const version=current();
      const result=(await sourceRecords()).filter(r=>r.kind==='external-book');
      guard(version);
      return result;
    };
    const initial=await rows();
    guard(state);
    openEditLinks(tools,context,initial,rows,tableExt,async query=>(await read(scope.id,{view:'search',queryMode:'formula',query})).content);
  }),{disabled:!context.counts().links});
  const queries=localQueries({tools,context,selected,locked,current,book,grid,read,records:sourceRecords});
  async function sources(anchor:HTMLElement,mode:'connection'|'query'){
    const found=await sourceRecords();
    const links=found.filter(x=>x.kind==='external-book'),results=found.filter(x=>x.kind==='query');
    const label=mode==='query'?t('数据区域属性','Data range properties'):t('工作簿连接','Workbook connections');
    const p=localPanel(tools,anchor,label,t('关闭','Close'),async()=>p.close());
    const info=(s:string)=>element('div','muted',s);
    p.panel.classList.add('sheet-data-sources');
    p.actions.firstElementChild?.remove();
    const change=(row:WorkbookDataSourceRecord,replace:boolean)=>{
      p.close();
      pick(t('选择本地来源','Choose local source'),tableExt,false,async paths=>{
        const path=itemAt(paths, 0),data=await file(path,tableExt);
        if(replace)await tools.dispatch({kind:'workbook.replaceLinkedWorkbook',part:row.part,path,base64:data.base64});
        context.authorized.set(row.part,path);
        if(anchor.isConnected)await sources(anchor,mode);
      });
    };
    const include=mode==='query'?results:found;
    for(const row of include){
      const block=element('section','sheet-local-source');
      block.dataset.sourceType=row.kind;
      block.append(element('strong','',row.title),info([row.sheet,row.reference,row.target,row.connection,...(row.detail??[]).slice(0,3)].filter(Boolean).join(' · ')));
      const path=row.kind==='query'?queries.pathOf(row):context.authorized.get(row.part);
      if(path)block.append(info(t('已选来源','Authorized source')+' · '+pathName(path)));
      const save=(command:SpreadsheetEdit)=>app.act(async()=>{await tools.dispatch(command);p.close()});
      if(row.kind==='connection'&&row.refresh){
        const flags=row.refresh;
        const refresh=input(t('打开时刷新','Refresh on open'),'','checkbox');refresh.checked=flags.onLoad;
        const bg=input(t('后台刷新','Background refresh'),'','checkbox');bg.checked=flags.background;
        const update=button(t('保存连接属性','Save connection properties'),()=>save({kind:'workbook.setConnection',connectionId:Number(row.connection),
          background:bg.checked,refreshOnLoad:refresh.checked}));
        update.disabled=refresh.disabled=bg.disabled=flags.disabled||!Number.isInteger(Number(row.connection));
        block.append(field(refresh.placeholder,refresh),field(bg.placeholder,bg),update);
      }else if(row.kind==='query'&&row.reference){
        const target=sheets.find(s=>s.name===row.sheet);
        const address=input(t('查询结果范围','Query result range'),row.reference);
        const set=button(t('更新查询范围','Update query range'),()=>save({kind:'sheet.setQueryTableRange',sheetId:stringValue(target?.id),part:row.part,range:address.value.trim()}));
        set.disabled=address.disabled=!target||!!object(target.protection).sheet;
        const open=button(t('预览查询结果','Preview query results'),()=>{
          if(!target)return;
          p.close();showData(anchor,row.title,[{name:row.title,range:row.reference??'',load:async range=>(await grid(current(),target,range)).matrix}]);
        });
        const bind=button(row.localSpec?t('更改源','Change source'):t('选择本地文本源','Select local text source'),()=>{
          p.close();
          app.act(async()=>{
            await queries.changeSource(row);
            if(anchor.isConnected)await sources(anchor,mode);
          });
        });
        bind.disabled=locked||!target||!!row.refresh?.disabled||set.disabled||!!row.localSpec&&readSheetSettings(row.localSpec).kind==='range';
        block.append(field(address.placeholder,address),set,open,bind);
      }else if(row.kind==='external-book'){
        const locate=button(t('定位引用','Find references'),()=>app.act(async()=>{
          const n=links.indexOf(row)+1;
          for(const sheet of sheets){
            const result=await grid(current(),sheet,used(sheet),new RegExp('\\['+n+'\\]','u'));
            if(result.ref){p.close();context.locate(stringValue(sheet.id),result.ref);return}
          }
          p.status.textContent=t('未找到直接引用此链接的公式。','No direct formula reference found.');
        }));
        block.append(info(row.cacheState==='saved'?t('已保存缓存','Saved cache'):t('缺失来源或缓存','Missing source or cache')),locate,
          button(t('更改源','Change source'),()=>change(row,true)),button(t('选择刷新文件','Choose refresh file'),()=>change(row,false)));
      }
      p.body.append(block);
    }
    if(!include.length)p.status.textContent=t('当前工作簿没有相应连接或查询区域。','No matching connections or query ranges.');
    p.open();
  }
  const sourceTools=(csv:(anchor:HTMLElement)=>void,pictures:MenuAction[])=>{
    const counts=context.counts();
    const selection=selected();
    const active=!!counts.queries&&!!selection&&records(sheets.find(s=>s.id===selection.sheet)?.tables).some(row=>{
      const b=sheetRange(stringValue(row.range));
      return b&&selection.row>=b.start.row&&selection.row<=b.end.row&&selection.column>=b.start.column&&selection.column<=b.end.column;
    });
    const menu=tools.menu(['获取数据','Get data'],'database',[
      {label:t('从文件获取(F)…','From file…'),icon:'file',disabled:locked,run:()=>app.act(async()=>{await queries.fromFiles()})},
      {label:t('从表格/区域获取(T)…','From table/range…'),icon:'table',disabled:locked||!selection,run:queries.fromRange},
      {label:t('从文件夹获取(J)…','From folder…'),icon:'folder',disabled:locked,run:()=>app.act(async()=>{await queries.fromFiles(true)})},
      {label:t('从其他数据源获取(M)','From other sources'),icon:'archive',children:[
        {label:t('导入数据(D)…','Import data…'),icon:'file-input',disabled:!selection,run:()=>csv(menu)},
        {label:t('从图片导入','From pictures'),icon:'scan-text',children:pictures,run:()=>{}},
      ],run:()=>{}},
      {label:t('查询编辑器(Y)…','Query editor…'),icon:'table-properties',separated:true,run:()=>app.act(()=>queries.manager('editor'))},
      {label:t('跨工作簿连接(O)…','Workbook connections…'),icon:'link',separated:true,run:()=>app.act(()=>queries.manager('connections'))},
      {label:t('编辑连接属性(E)…','Connection properties…'),icon:'settings',separated:true,disabled:!counts.connections,run:()=>app.act(()=>sources(menu,'connection'))},
      {label:t('数据区域属性(A)…','Data range properties…'),icon:'table-properties',disabled:!active,run:()=>app.act(()=>sources(menu,'query'))},
    ]);
    const manage=tools.action(['数据管理','Data management'],'table-properties',()=>app.act(()=>queries.manager('manage')));
    const refresh=tools.menu(['全部刷新','Refresh all'],'refresh-cw',[
      {label:t('刷新数据(R)','Refresh data'),icon:'refresh-cw',disabled:!active,run:()=>app.act(()=>queries.refresh(false))},
      {label:t('全部刷新(A)','Refresh all'),icon:'refresh-cw',run:()=>app.act(()=>queries.refresh(true))},
    ]);
    return [tools.primary(menu),tools.rows([manage],[refresh])];
  };

  const split=()=>tools.action(['按工作表拆分','Split by worksheet'],'files',anchor=>{
    itemAt(outputs(anchor), 0).run();
  },{disabled:!sheets.length});
  const merge=()=>tools.action(['合并工作簿','Combine workbooks'],'combine',anchor=>{
    const source=current();
    const mode=selectField(t('合并方式','Merge mode'),[['same',t('合并同名工作表','Append sheets with matching names')],
      ['match',t('按首列匹配','Match on first column')],['rows',t('按列名追加','Append by column name')],
      ['allValues',t('整合工作簿（结果值）','Copy sheets as values')],['all',t('整合工作簿（保留公式）','Copy sheets with formulas')]]);
    const list=element('div','sheet-local-body'),sample=element('div');
    const flags:{book:Source;sheet:Fields;box:HTMLInputElement}[]=[];
    const add=(book:Source)=>{
      if(flags.some(item=>item.book.id===book.id))return;
      list.append(element('strong','',book.name));
      for(const sheet of book.sheets){
        const box=input(title(sheet),'','checkbox');
        box.checked=book.id!==source.id||selected()?.sheet===sheet.id;
        box.onchange=reset;
        list.append(field(title(sheet),box));flags.push({book,sheet,box});
      }
    };
    const name=input(t('输出表名或前缀','Name or prefix'),t('合并','Combined'));
    let plan:SingleEdit[]=[],generation=0;
    const p=localPanel(tools,anchor,t('合并工作簿','Combine workbooks'),t('合并','Merge'),async()=>{
      guard(source);
      if(!plan.length)throw Error(t('请先预览。','Preview first.'));
      const ops=plan;
      await tools.dispatch(ops.length===1?itemAt(ops, 0):{kind:'document.batch',commands:ops});
      p.close();
    });
    function reset(){generation++;plan=[];sample.replaceChildren();p.action.disabled=true;
      p.status.textContent=mode.value==='all'?t('从其他工作簿逐表复制，保留支持的公式及格式。一次撤销。','Copies external sheets and supported formulas together. Undo once.'):
        t('首行为字段名，只合并结果值，不修改源表。','First row contains headers. Combines values and leaves sources unchanged.')}
    const files=button(t('添加工作簿','Add workbooks'),()=>pick(t('选择工作簿','Choose workbooks'),tableExt,true,async paths=>{
      for(const path of paths)add(await book(path));
      reset();if(!p.panel.isConnected)p.open();
    }));
    const prepare=button(t('预览结果','Preview'),()=>app.act(async()=>{
      reset();const request=generation,uniqueNames=titles();
      const active=flags.filter(f=>f.box.checked);
      const groups=new Map<string,Matrix[]>();
      const commands:SingleEdit[]=[];
      for(const {sheet,book:b} of active){
        if(mode.value==='allValues'){
          if(b.id===source.id)continue;
          const matrix=(await grid(b,sheet,used(sheet))).matrix;
          commands.push({kind:'workbook.importDelimitedSheet',name:reserveWorksheetName(title(sheet),uniqueNames,'Sheet','query'),values:matrix});
          sample.append(element('strong','',title(sheet)),preview(matrix));
        }else if(mode.value==='all'){
          if(b.id===source.id)continue;
          const status=await app.api('document.status',{...scope,id:b.id}).then(readRevision);
          if(status.revision!==b.revision)throw Error('来源工作簿已更改，请重新打开。');
          commands.push({kind:'workbook.copyWorksheetFrom',sourceId:b.id,sourceRevision:b.revision,sheetId:stringValue(sheet.id),
            name:reserveWorksheetName(title(sheet),uniqueNames,'Sheet','query'),position:sheets.length+commands.length});
        }else{
          const group=mode.value==='same'?title(sheet).toLowerCase():'';
          const value=(await grid(b,sheet,used(sheet))).matrix;
          const first=value.findIndex(row=>row.filter(v=>v!==null&&v!=='').length>=2);
          if(first<0)throw Error('找不到多列标题，请选择有数据的工作表。');
          const filled=itemAt(value, first).map((v,i)=>v===null||v===''?-1:i).filter(i=>i>=0);
          const matrix=value.slice(first).map(row=>filled.map(i=>row[i]??null)).filter(row=>row.some(v=>v!==null&&v!==''));
          if(!groups.has(group))groups.set(group,[]);
          groups.get(group)?.push(matrix);
        }
        if(request!==generation)return;
      }
      for(const [group,values] of groups){
        if(values.length<2)continue;
        const merged=joinRows(values,mode.value==='match');
        const first=group && active.find(i=>title(i.sheet).toLowerCase()===group);
        const label=reserveWorksheetName(name.value+(first?'-'+title(first.sheet):''),uniqueNames,'Sheet','query');
        commands.push({kind:'workbook.importDelimitedSheet',name:label,values:merged});
        sample.append(element('strong','',label+' · '+merged.length+' × '+itemAt(merged, 0).length),preview(merged));
      }
      if(!commands.length)throw Error(t('请选择可合并的工作表。','Choose sheets to combine.'));
      if(mode.value==='all')sample.append(element('div','',commands.flatMap(c=>c.kind==='workbook.copyWorksheetFrom'?[c.name]:[]).join(' · ')));
      plan=commands;p.action.disabled=false;
    }));
    add(source);mode.onchange=reset;name.oninput=reset;reset();
    p.body.append(field(mode.ariaLabel??'',mode),list,files,field(name.placeholder,name),prepare,sample);p.open();
  },{disabled:locked});
  const outputs=bookOutputMenu(tools,{
    current,active:()=>selected()?.sheet,
    read:async(id,fields)=>(await read(id,fields)).content,
    check:async source=>{
      const status=await app.api('document.status',{...scope,id:source.id}).then(readRevision);
      if(status.revision!==source.revision)throw Error(t('来源已更改，请重新预览','Source changed. Preview again.'));
    },
    add:next=>pick(t('选择工作簿','Choose workbooks'),tableExt,true,async paths=>next(await Promise.all(paths.map(book)))),
    folder:next=>folder(t('选择目录','Choose folder'),async dir=>next(dir)),
    native:async(sheets,path)=>{
      const args={...scope,id:itemAt(sheets, 0).sourceId,revision:itemAt(sheets, 0).sourceRevision,sheets};
      if(path===undefined)await app.api('document.preview',{...args,view:'worksheet-output'});
      else await app.api('document.save',{...args,path,copy:'xlsx-worksheets'});
    },
    create:async path=>{
      const target = await book(await createDocumentFile(app, { path }, scope.workspace));
      const id=target.id;
      let revision=(await app.api('document.mode',{...scope,id,edit:true}).then(readRevision)).revision;
      return {id,first:stringValue(itemAt(target.sheets, 0).id),
        send:async commands=>{
          const command=commands.length===1?commands[0]:{kind:'document.batch',commands};
          revision=(await app.api('document.command',{...scope,id,revision,editOnApply:true,command}).then(readRevision)).revision;
        },
        sheets:async()=>records(object((await read(id,{view:'workbench'})).content.workbook).sheets),
        save:async()=>{await app.api('document.save',{...scope,id,revision})},
        close:async()=>{await app.api('document.discard',{...scope,id})},
      };
    },
  });
  const queryEditor=()=>app.act(()=>queries.manager('editor'));
  return {sourceTools,editLinks,split,merge,outputs,queryEditor};
}
