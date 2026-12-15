import {bookOutputMenu} from './sheet-book-output.js';
import type {PathListing} from '@mokrew/contracts/paths';
import type {WorkbookDataSourceRecord} from '@mokrew/contracts/spreadsheet-package';
import {sheetColumn,sheetRange} from '@mokrew/document/sheet-layout';
import {button,element,field,input} from './dom.js';
import {object,records,stringValue,type Fields,type OfficeTools} from './office-ribbon.js';
import type {OfficeFile,SheetSelection} from './office-workbench.js';
import {gridValue,localPanel,selectField} from './sheet-local-panels.js';
import {readDelimited} from './sheet-csv-import.js';
import {openPathPicker} from './path-picker.js';
import {invoke,output} from './panels.js';

type Scalar=string|number|boolean|null;
type Matrix=Scalar[][];
type Source={id:string;revision:number;name:string;sheets:Fields[]};
export type DataContext={counts:()=>Fields;scope:{workspace?:string;id:string};file:(path:string,extensions:readonly string[])=>Promise<OfficeFile>;
  current:()=>{id:string;revision:number;name:string;shared?:boolean}|undefined;locate:(sheet:string,ref:string)=>void;
  authorized:Map<string,string>};
type State={id:string;revision:number;name:string};
const pathName=(path:string)=>path.split(/[\\/]/u).at(-1)??path;
const tableExt=['xlsx','xlsm','xltx','xltm'];
const textExt=['csv','tsv','txt'];
const title=(s:Fields)=>stringValue(s.name);
const used=(s:Fields)=>{
  const end=object(s.usedCell);
  return 'A1:'+sheetColumn(Number(end.column)||1)+(Number(end.row)||1);
};
function unique(title:string,names:Set<string>){
  let name=title.replace(/[\\/:?*\[\]]/gu,'_').slice(0,31)||'Sheet';
  for(let i=2;names.has(name.toLowerCase());i++)name=title.slice(0,25)+'_'+i;
  names.add(name.toLowerCase());return name;
}
function preview(matrix:Matrix){
  const table=element('table','sheet-table-style-preview');
  for(const line of matrix.slice(0,6)){
    const row=table.insertRow();for(const v of line.slice(0,6)){const c=row.insertCell();c.textContent=c.title=stringValue(v)}
  }
  return table;
}
function joinRows(matrices:Matrix[],byKey:boolean){
  const base=matrices[0]!;
  if(!byKey){
    const labels=[...new Set(matrices.flatMap(m=>m[0]!.map(String)))];
    const rows:Matrix=[labels];
    for(const m of matrices){
      const names=m[0]!.map(String);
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
    result[0]!.push(...m[0]!.slice(1));
    for(const row of result.slice(1))row.push(...(other.get(row[0]??null)??Array(m[0]!.length-1).fill(null)));
  }
  return result;
}

export function workbookTools(tools:OfficeTools,context:DataContext,sheets:Fields[],selected:()=>SheetSelection|undefined,locked:boolean){
  const {app}=tools,{scope,file}=context;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const guard=(state:State)=>{
    const cur=context.current();
    if(!cur||state.id!==cur.id||state.revision!==cur.revision)throw Error(t('工作簿已更改，请重新预览。','Workbook changed. Preview again.'));
  };
  const read=async(id:string,fields:Fields)=>app.api<{document:State;content:Fields}>('document.preview',{...scope,id,...fields});
  const current=()=>({...context.current()!,sheets});
  async function book(path:string){
    const state=await app.api<State>('document.open',{...scope,path,editor:context.current()?.shared===true});
    const result=await read(state.id,{view:'workbench'});
    return {...result.document,sheets:records(object(result.content.workbook).sheets)};
  }
  const titles=()=>new Set(sheets.map(s=>title(s).toLowerCase()));
  const pick=(caption:string,extensions:string[],multiple:boolean,next:(paths:string[])=>Promise<void>)=>{
    let selected:string[]=[];
    openPathPicker(app,{kind:'file',title:caption,workspace:scope.workspace,accept:app.tr('confirm'),extensions,multiple,
      confirm:async paths=>{selected=paths},accepted:()=>app.act(()=>next(selected))});
  };
  const folder=(name:string,next:(dir:PathListing)=>Promise<void>)=>{
    let directory:PathListing;
    openPathPicker(app,{kind:'directory',title:name,workspace:scope.workspace,accept:app.tr('confirm'),
      confirm:async([path])=>{directory=await app.api<PathListing>('workspace.browse',{path,workspace:scope.workspace})},
      accepted:()=>app.act(()=>next(directory))});
  };
  async function grid(source:Source,sheet:Fields,range:string,find?:RegExp){
    const b=sheetRange(range.trim());
    if(!b||b.sheet)throw Error(t('请检查区域。','Check the range.'));
    const width=b.end.column-b.start.column+1,height=b.end.row-b.start.row+1;
    if(width>128||width*height>50000)throw Error('请选择不超过 128 列、50000 个单元格的区域。');
    const matrix:Matrix=Array.from({length:height},()=>Array(width).fill(null));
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
  async function csv(path:string){
    const data=await file(path,textExt);
    const value=new TextDecoder('utf-8',{fatal:true}).decode(Uint8Array.from(atob(data.base64),c=>c.charCodeAt(0)));
    const rows=readDelimited(value,/\.csv$/iu.test(path)?',':'\t','"');
    const width=rows[0]?.length;
    if(!width||rows.some(r=>r.length!==width))throw Error('请确认文本数据各行列数一致。');
    return rows.map(row=>row.map(v=>/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/u.test(v)&&v.length<=15?Number(v):v));
  }
  function showData(anchor:HTMLElement,caption:string,items:{name:string;range:string;load:(range:string)=>Promise<Matrix>}[]){
    if(!items.length)throw Error(t('没有可用的本地数据。','No available local data.'));
    const source=current();
    const which=selectField(t('数据来源','Source'),items.map((v,i)=>[String(i),v.name]));
    const area=input(t('读取范围','Range'),items[0]!.range);
    const name=input(t('新工作表名称','New worksheet'),unique(items[0]!.name,titles()));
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
        const matrix=await items[which.selectedIndex]!.load(area.value);
        if(seq!==request)return;
        if(!matrix.length||!matrix[0]?.length)throw Error('没有可输出的数据。');
        data=matrix;sample.append(preview(matrix));p.status.textContent=matrix.length+' × '+matrix[0].length+' · '+t('只载入值','Values only');
        p.action.disabled=locked;
      }catch(e){if(seq===request)p.status.textContent=String(e)}
    };
    which.onchange=()=>{
      const item=items[which.selectedIndex]!;
      area.value=item.range;area.disabled=!item.range;name.value=unique(item.name,titles());void render();
    };
    area.oninput=()=>{seq++;p.action.disabled=true;sample.replaceChildren()};
    area.onchange=()=>void render();
    area.disabled=!area.value;
    p.body.append(field(which.ariaLabel!,which),field(area.placeholder,area),field(name.placeholder,name),sample);
    p.open();void render();
  }
  const importBook=(a:HTMLElement,b:Source)=>{
    const items=b.sheets.map(s=>({name:title(s),range:b.id===scope.id&&s.id===selected()?.sheet?selected()!.range:used(s),
      load:async(ref:string)=>(await grid(b,s,ref)).matrix}));
    for(const s of b.sheets)for(const table of records(s.tables))items.unshift({name:stringValue(table.displayName??table.name),range:stringValue(table.range),
      load:async(ref:string)=>(await grid(b,s,ref)).matrix});
    showData(a,b.name,items);
  };
  const getData=()=>{
    let menu:HTMLButtonElement;
    menu=tools.menu(['获取数据','Get data'],'database',[
      {label:t('从表格或区域','From table or range'),disabled:locked,run:()=>importBook(menu,current())},
      {label:t('从工作簿','From workbook'),disabled:locked,run:()=>pick(t('选择工作簿','Select workbook'),tableExt,false,async paths=>importBook(menu,await book(paths[0]!)))},
      {label:t('从文本文件','From text file'),disabled:locked,run:()=>pick(t('选择文本文件','Select text'),textExt,false,async paths=>
        showData(menu,pathName(paths[0]!),[{name:pathName(paths[0]!),range:'',load:()=>csv(paths[0]!)}]))},
      {label:t('从文件夹','From folder'),disabled:locked,run:()=>folder(t('选择数据文件夹','Select data folder'),async d=>{
        const files=d.entries.filter(e=>e.kind==='file'&&/\.(csv|txt|tsv)$/iu.test(e.name));
        if(!files.length||files.length>32)throw Error('请选择含 1 至 32 个文本或 CSV 文件的文件夹。');
        const items=files.map(f=>({name:f.name,range:'',load:()=>csv(f.path)}));
        showData(menu,t('文件夹中的文本和 CSV','Text and CSV from folder'),[
          {name:t('合并所有文件','Combine files'),range:'',load:async()=>joinRows(await Promise.all(items.map(f=>f.load())),false)},...items]);
      })},
      {label:t('现有连接','Existing connections'),run:()=>app.act(()=>sources(menu,'connection'))},
    ]);return menu;
  };

  async function sources(anchor:HTMLElement,mode:'all'|'links'|'connection'|'query'|'refresh'){
    const found:WorkbookDataSourceRecord[]=[];
    for(let offset=0;;){
      const result=(await read(scope.id,{view:'workbook-package',section:'data-sources',offset,query:''})).content;
      const list=result.rows as WorkbookDataSourceRecord[];
      found.push(...list.filter(r=>['external-book','query','connection'].includes(r.kind)));
      offset+=list.length;
      if(!list.length||offset>=Number(result.total??offset))break;
    }
    const links=found.filter(x=>x.kind==='external-book'),queries=found.filter(x=>x.kind==='query');
    async function refresh(){
      const report:string[]=[];
      for(const row of [...links,...queries]){
        const path=context.authorized.get(row.part);
        if(!path||row.refresh?.disabled){report.push(row.title+' · '+t('缺少授权或已禁用，保留缓存','Not authorized or disabled. Cache retained.'));continue}
        try{
          if(row.kind==='external-book'){
            const data=await file(path,tableExt);
            await tools.dispatch({kind:'workbook.refreshLinkedWorkbook',path,part:row.part,base64:data.base64});
          }else{
            const target=sheets.find(s=>s.name===row.sheet),b=sheetRange(row.reference??'');
            if(!target||!b||object(target.protection).sheet)throw Error(t('目标不可编辑','Target is read-only'));
            const rows=await csv(path);
            if(rows.length!==b.end.row-b.start.row+1||rows[0]?.length!==b.end.column-b.start.column+1)
              throw Error(t('来源大小与查询区域不一致','Source dimensions differ from query range'));
            await tools.dispatch({kind:'sheet.setRange',sheet:target.id,startCell:sheetColumn(b.start.column)+b.start.row,values:rows});
          }
          report.push(row.title+' · '+t('已刷新','Refreshed'));
        }catch(e){report.push(row.title+' · '+String(e))}
      }
      for(const r of found.filter(c=>c.kind==='connection'&&!queries.some(q=>q.connection===c.connection)))
        report.push(r.title+' · '+t('仅保留连接，没有本地结果范围','Connection retained, no local output range'));
      return report;
    }
    const label=mode==='links'?t('编辑链接','Edit links'):mode==='query'?t('数据区域属性','Data range properties'):
      mode==='refresh'?t('全部刷新','Refresh all'):t('工作簿连接','Workbook connections');
    const p=localPanel(tools,anchor,label,t('关闭','Close'),async()=>p.close());
    const info=(s:string)=>element('div','muted',s);
    p.panel.classList.add('sheet-data-sources');
    p.actions.firstElementChild?.remove();
    if(mode==='refresh'){
      p.body.append(info(t('只刷新本次会话已选取的本地文件，不访问网络。','Only selected local files are refreshed.')));
      const dialog=element('dialog','sheet-refresh-report');
      dialog.append(p.panel);
      p.panel.classList.remove('menu','form-popover');
      p.action.addEventListener('click',()=>dialog.close());
      dialog.onclose=()=>dialog.remove();
      document.body.append(dialog);dialog.showModal();p.action.disabled=true;
      try{const result=await refresh();p.body.append(...result.map(info));p.status.textContent=result.length?t('刷新完成','Complete'):t('没有可刷新来源','No refreshable sources')}
      finally{p.action.disabled=false}
      return;
    }
    const change=(row:WorkbookDataSourceRecord,replace:boolean)=>{
      p.close();
      const link=row.kind==='external-book';
      pick(t('选择本地来源','Choose local source'),link?tableExt:textExt,false,async paths=>{
        const path=paths[0]!,data=await file(path,link?tableExt:textExt);
        if(link&&replace)await tools.dispatch({kind:'workbook.replaceLinkedWorkbook',part:row.part,path,base64:data.base64});
        context.authorized.set(row.part,path);
        if(anchor.isConnected)await sources(anchor,mode);
      });
    };
    const include=found.filter(r=>mode==='links'?links.includes(r):mode==='query'?queries.includes(r):true);
    for(const row of include){
      const block=element('section','sheet-local-source');
      block.dataset.sourceType=row.kind;
      block.append(element('strong','',row.title),info([row.sheet,row.reference,row.target,row.connection,...(row.detail??[]).slice(0,3)].filter(Boolean).join(' · ')));
      const path=context.authorized.get(row.part);
      if(path)block.append(info(t('已选来源','Authorized source')+' · '+pathName(path)));
      const save=(command:Fields)=>app.act(async()=>{await tools.dispatch(command);p.close()});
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
        const set=button(t('更新查询范围','Update query range'),()=>save({kind:'sheet.setQueryTableRange',sheetId:target?.id,part:row.part,range:address.value.trim()}));
        set.disabled=address.disabled=!target||!!object(target.protection).sheet;
        const open=button(t('预览查询结果','Preview query results'),()=>{
          if(!target)return;
          p.close();showData(anchor,row.title,[{name:row.title,range:row.reference!,load:async range=>(await grid(current(),target,range)).matrix}]);
        });
        const bind=button(t('选择本地文本源','Select local text source'),()=>change(row,false));
        bind.disabled=!target||!!row.refresh?.disabled||set.disabled;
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
  const sourceTools=()=>[
    getData(),
    ...([['connection','连接属性','Connection properties','database'],['query','数据区域属性','Data range properties','table-properties'],
      ['links','编辑链接','Edit links','link'],['refresh','全部刷新','Refresh all','refresh-cw']] as const).map(([mode,zh,en,glyph])=>
        tools.action([zh,en],glyph,anchor=>app.act(()=>sources(anchor,mode)),{
          disabled:mode==='query'?!context.counts().queries:mode==='connection'?!(context.counts().connections||context.counts().links):
            mode==='links'?!context.counts().links:!Object.values(context.counts()).some(Boolean)})),
  ];

  const split=()=>tools.action(['按工作表拆分','Split by worksheet'],'files',anchor=>{
    const source=current(),s=selected();
    const list=element('div','sheet-local-body');
    const target=input(t('保存文件夹','Destination folder'));target.readOnly=true;
    const prefix=input(t('文件名前缀','File name prefix'),source.name.replace(/\.[^.]+$/u,'')+'-');
    const mode=selectField(t('输出内容','Output'),[['values',t('结果值','Values')],['native',t('原生工作表（含公式）','Worksheet with formulas')]]);
    let directory:PathListing|undefined;
    const choose=button(t('选择目录','Choose folder'),()=>folder(t('选择目录','Choose folder'),async dir=>{
      directory=dir;target.value=dir.path;
      if(!p.panel.isConnected)p.open();
    }));
    const flags=sheets.map(sheet=>{
      const box=input(title(sheet),'','checkbox');box.checked=sheet.id===s?.sheet;
      list.append(field(title(sheet),box));return {sheet,box};
    });
    const p=localPanel(tools,anchor,t('按工作表拆分','Split by worksheet'),t('导出副本','Export copies'),async()=>{
      guard(source);
      const active=flags.filter(i=>i.box.checked);
      if(!directory||!active.length)throw Error(t('请选择文件夹和要拆分的工作表。','Select a folder and at least one sheet.'));
      const dir=directory;
      const existing=new Set(dir.entries.map(entry=>entry.name.toLowerCase()));
      const jobs=active.map(({sheet,box})=>{
        const name=prefix.value+title(sheet)+'.xlsx';
        if(/[\\/:*?"<>|\x00-\x1f]/u.test(name)||existing.has(name.toLowerCase()))throw Error(t('文件名无效或文件已存在','Invalid name or existing file')+' · '+name);
        existing.add(name.toLowerCase());
        return {sheet,box,path:dir.path+dir.separator+name};
      });
      const native=mode.value==='native';
      for(const job of jobs){
        if(!p.panel.isConnected)break;
        guard(source);
        const name=title(job.sheet);
        const matrix=native?undefined:(await grid(source,job.sheet,used(job.sheet))).matrix;
        const created=await invoke(app,'document_create',{path:job.path},scope.workspace);
        const target=await book(output<{path:string}>(created).path);
        let revision=(await app.api<State>('document.mode',{...scope,id:target.id,edit:true})).revision;
        const send=async(command:Fields)=>{
          const receipt=await app.api<State>('document.command',{...scope,id:target.id,revision,editOnApply:true,command});
          revision=receipt.revision;
        };
        const first=target.sheets[0]!;
        if(native){
          const temporary=unique('Copy',[name,title(first)].reduce((m,key)=>m.add(key.toLowerCase()),new Set<string>()));
          await send({kind:'workbook.copyWorksheetFrom',sourceId:source.id,sourceRevision:source.revision,sheetId:job.sheet.id,name:temporary,position:1});
          await send({kind:'workbook.deleteSheet',sheetId:first.id});
          const targetSheet=records(object((await read(target.id,{view:'workbench'})).content.workbook).sheets)[0]!;
          await send({kind:'workbook.renameSheet',sheetId:targetSheet.id,name});
        }else{
          if(name!==first.name)await send({kind:'workbook.renameSheet',sheetId:first.id,name});
          await send({kind:'sheet.setRange',sheet:first.id,startCell:'A1',values:matrix});
        }
        await app.api('document.save',{...scope,id:target.id});
        job.box.checked=false;job.box.disabled=true;dir.entries.push({name:pathName(job.path),path:job.path,kind:'file'});
      }
      p.status.textContent=t('已导出','Exported')+' '+jobs.length+' · '+dir.path;
    });
    p.body.append(list,field(mode.ariaLabel!,mode),field(prefix.placeholder,prefix),field(target.placeholder,target),choose);
    p.status.textContent=t('仅新建文件。原生复制不支持的依赖请改用结果值。','Creates new files. Choose values for unsupported dependencies.');p.open();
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
    let plan:Fields[]=[],generation=0;
    const p=localPanel(tools,anchor,t('合并工作簿','Combine workbooks'),t('合并','Merge'),async()=>{
      guard(source);
      if(!plan.length)throw Error(t('请先预览。','Preview first.'));
      const ops=plan;
      await tools.dispatch(ops.length===1?ops[0]!:{kind:'document.batch',commands:ops});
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
      const commands:Fields[]=[];
      for(const {sheet,book:b} of active){
        if(mode.value==='allValues'){
          if(b.id===source.id)continue;
          const matrix=(await grid(b,sheet,used(sheet))).matrix;
          commands.push({kind:'workbook.importDelimitedSheet',name:unique(title(sheet),uniqueNames),values:matrix});
          sample.append(element('strong','',title(sheet)),preview(matrix));
        }else if(mode.value==='all'){
          if(b.id===source.id)continue;
          const status=await app.api<State>('document.status',{...scope,id:b.id});
          if(status.revision!==b.revision)throw Error('来源工作簿已更改，请重新打开。');
          commands.push({kind:'workbook.copyWorksheetFrom',sourceId:b.id,sourceRevision:b.revision,sheetId:sheet.id,
            name:unique(title(sheet),uniqueNames),position:sheets.length+commands.length});
        }else{
          const group=mode.value==='same'?title(sheet).toLowerCase():'';
          const value=(await grid(b,sheet,used(sheet))).matrix;
          const first=value.findIndex(row=>row.filter(v=>v!==null&&v!=='').length>=2);
          if(first<0)throw Error('找不到多列标题，请选择有数据的工作表。');
          const filled=value[first]!.map((v,i)=>v===null||v===''?-1:i).filter(i=>i>=0);
          const matrix=value.slice(first).map(row=>filled.map(i=>row[i]??null)).filter(row=>row.some(v=>v!==null&&v!==''));
          if(!groups.has(group))groups.set(group,[]);
          groups.get(group)!.push(matrix);
        }
        if(request!==generation)return;
      }
      for(const [group,values] of groups){
        if(values.length<2)continue;
        const merged=joinRows(values,mode.value==='match');
        const label=unique(name.value+(group?'-'+title(active.find(i=>title(i.sheet).toLowerCase()===group)!.sheet):''),uniqueNames);
        commands.push({kind:'workbook.importDelimitedSheet',name:label,values:merged});
        sample.append(element('strong','',label+' · '+merged.length+' × '+merged[0]!.length),preview(merged));
      }
      if(!commands.length)throw Error(t('请选择可合并的工作表。','Choose sheets to combine.'));
      if(mode.value==='all')sample.append(element('div','',commands.map(c=>c.name).join(' · ')));
      plan=commands;p.action.disabled=false;
    }));
    add(source);mode.onchange=reset;name.oninput=reset;reset();
    p.body.append(field(mode.ariaLabel!,mode),list,files,field(name.placeholder,name),prepare,sample);p.open();
  },{disabled:locked});
  const outputs=bookOutputMenu(tools,{
    current,active:()=>selected()?.sheet,
    read:async(id,fields)=>(await read(id,fields)).content,
    check:async source=>{
      const status=await app.api<State>('document.status',{...scope,id:source.id});
      if(status.revision!==source.revision)throw Error(t('来源已更改，请重新预览','Source changed. Preview again.'));
    },
    add:next=>pick(t('选择工作簿','Choose workbooks'),tableExt,true,async paths=>next(await Promise.all(paths.map(book)))),
    folder:next=>folder(t('选择目录','Choose folder'),async dir=>next(dir)),
    create:async path=>{
      const created=await invoke(app,'document_create',{path},scope.workspace);
      const target=await book(output<{path:string}>(created).path);
      const id=target.id;
      let revision=(await app.api<State>('document.mode',{...scope,id,edit:true})).revision;
      return {id,first:stringValue(target.sheets[0]!.id),
        send:async commands=>{
          const command=commands.length===1?commands[0]:{kind:'document.batch',commands};
          revision=(await app.api<State>('document.command',{...scope,id,revision,editOnApply:true,command})).revision;
        },
        sheets:async()=>records(object((await read(id,{view:'workbench'})).content.workbook).sheets),
        save:async()=>{await app.api('document.save',{...scope,id,revision})},
        close:async()=>{await app.api('document.discard',{...scope,id})},
      };
    },
  });
  return {sourceTools,split,merge,outputs};
}
