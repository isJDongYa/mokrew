import type {PathListing} from '@mokrew/contracts/paths';
import {sheetColumn,sheetLimits} from '@mokrew/document/sheet-layout';
import {button,element,field,input} from './dom.js';
import {object,records,type Fields,type OfficeTools} from './office-ribbon.js';
import {localPanel,selectField} from './sheet-local-panels.js';

type Mode='split'|'append'|'same'|'combine'|'regroup';
type Label=(zh:string,en:string)=>string;
type Source={id:string;revision:number;name:string;sheets:Fields[]};
type Selection={book:Source;sheet:Fields};
type Part=Selection&{axes?:Axes;name:string;start:number;height:number;width:number;output:number;range:string};
type Job={file:string;parts:Part[];report?:string;native:boolean};
type Read=(id:string,request:Fields)=>Promise<Fields>;
export type OutputTarget={id:string;first:string;send:(commands:Fields[])=>Promise<void>;
  sheets:()=>Promise<Fields[]>;save:()=>Promise<void>;close?:()=>Promise<void>};
type Services={current:()=>Source;active:()=>string|undefined;read:Read;check:(book:Source)=>Promise<void>;
  add:(next:(books:Source[])=>void)=>void;folder:(next:(dir:PathListing)=>void)=>void;
  create:(path:string)=>Promise<OutputTarget>};

function uniqueTab(value:string,names:Set<string>){
  const root=value.replace(/[\\/:?*\[\]]/gu,'_').replace(/^'+|'+$/gu,'').trim()||'Sheet';
  for(let i=1;;i++){
    const suffix=i===1?'':' ('+i+')';
    const name=root.slice(0,31-suffix.length).replace(/[\uD800-\uDBFF']$/u,'')+suffix;
    if(!names.has(name.toLowerCase())){names.add(name.toLowerCase());return name}
  }
}
const stem=(file:string)=>file.replace(/\.[^.]+$/u,'');
const sourceName=({sheet}:Selection)=>String(sheet.name);
export function outputPlan(mode:Mode,active:Selection[],start:number,prefix:string,t:Label):Job[]{
  const native=mode!=='append'&&mode!=='same';
  if(!active.length)throw Error(t('请勾选工作表','Select worksheets'));
  if(!native&&(!Number.isInteger(start)||start<1||start>sheetLimits.rows))throw Error(t('请检查起始行','Check starting row'));
  const groups=new Map<string,Selection[]>(),files=new Set<string>();
  for(const row of active){
    const key=mode==='split'?row.book.id+'/'+String(row.sheet.id):mode==='regroup'?sourceName(row).toLowerCase():'';
    if(!groups.has(key))groups.set(key,[]);
    groups.get(key)!.push(row);
  }
  return [...groups.values()].map(rows=>{
    const file=prefix+(['split','regroup'].includes(mode)?sourceName(rows[0]!):'')+'.xlsx';
    if(!stem(file).trim()||/[\\/:*?"<>|\x00-\x1f]/u.test(file)||files.has(file.toLowerCase()))
      throw Error(t('文件名无效或重复','Invalid or duplicate file name')+' · '+file);
    files.add(file.toLowerCase());
    const names=new Set<string>(),targets=new Map<string,{name:string;row:number}>();
    const parts=rows.map(row=>{
      const key=mode==='append'?'':sourceName(row).toLowerCase();
      let target=native?undefined:targets.get(key);
      if(!target){
        const preferred=mode==='append'?t('总表','Combined'):mode==='regroup'?stem(row.book.name):sourceName(row);
        target={name:uniqueTab(preferred,names),row:1};
        targets.set(key,target);
      }
      const end=object(row.sheet.usedCell);
      const height=native?0:(Number(end.row)||1)-start+1,width=Number(end.column)||1;
      if(!native&&(height<=0||width<1||width>sheetLimits.columns||height+target.row-1>sheetLimits.rows))
        throw Error(t('请检查来源范围和起始行','Check source bounds and starting row')+' · '+sourceName(row));
      const output=target.row;
      target.row+=height;
      if(!native&&width+1>sheetLimits.columns)throw Error(t('结果超出末列','Last column exceeded'));
      const range=native?'A1':'B'+output+':'+sheetColumn(width+1)+(target.row-1);
      return {...row,name:target.name,output,range,height,width,start};
    });
    const report=mode==='combine'||!native?uniqueTab(t('合并报告','Merge report'),names):undefined;
    return {file,parts,report,native};
  });
}

export function outputPaths(jobs:Job[],directory:PathListing,t:Label){
  const taken=new Set(directory.entries.map(e=>e.name.normalize('NFC').toLowerCase()));
  return jobs.map(job=>{
    const name=job.file.normalize('NFC').toLowerCase();
    if(taken.has(name))throw Error(t('文件已存在','File already exists')+' · '+job.file);
    taken.add(name);
    return directory.path+(directory.path.endsWith(directory.separator)?'':directory.separator)+job.file;
  });
}

async function appendParts(part:Part,id:string,target:OutputTarget,read:Read,t:Label,sourceColumn=1,destColumn=2){
  const {width,height,start,output}=part;
  const rowsPerPage=Math.max(1,Math.floor(500/width));
  for(let y=0;y<height;y+=rowsPerPage)for(let x=0;x<width;x+=500){
    const range=sheetColumn(sourceColumn+x)+(start+y)+':'+sheetColumn(sourceColumn-1+Math.min(width,x+500))+(start+Math.min(height,y+rowsPerPage)-1);
    const source=(await read(part.book.id,{view:'foreign-clipboard',sheet:part.sheet.id,range})).content;
    if(!source)throw Error(t('无法读取来源区域','Source range unavailable')+' · '+range);
    const commands:Fields[]=[];
    for(const mode of ['values','formats']){
      const plan=await read(target.id,{view:'foreign-paste',mode,sheet:id,cell:sheetColumn(destColumn+x)+(output+y),source});
      const edits=records(plan.commands);
      // Blank output sheets have no pre-existing validation or objects. Keep rich
      // and error cells typed, but send ordinary numeric rectangles in one edit.
      const pageHeight=Math.min(rowsPerPage,part.height-y),columns=Math.min(500,width-x);
      if(edits.length===pageHeight*columns&&edits.length){
        const contents=edits.map(c=>object(c.content));
        if(mode==='values'&&contents.every(c=>['number','boolean','blank'].includes(String(c.kind)))){
          const values=Array.from({length:pageHeight},(_,i)=>contents.slice(i*columns,(i+1)*columns).map(c=>c.value??null));
          commands.push({kind:'sheet.setRange',sheet:id,startCell:edits[0]!.cell,values});continue;
        }
        if(mode==='formats'){
          let first=0;
          while(first<edits.length){
            let last=first;
            const key=JSON.stringify(edits[first]!.style);
            const edge=first%columns===0?edits.length:first+columns-first%columns;
            while(last+1<edge&&JSON.stringify(edits[last+1]!.style)===key)last++;
            if(first%columns===0&&last-first+1>columns)last-=((last-first+1)%columns);
            const start=String(edits[first]!.range);
            commands.push({...edits[first],range:first===last?start:start+':'+edits[last]!.range});
            first=last+1;
          }
          continue;
        }
      }
      commands.push(...edits);
    }
    if(!commands.length)throw Error(t('没有读取到来源内容','Source data missing'));
    await target.send(commands);
  }
}
export async function writeOutput(job:Job,target:OutputTarget,read:Read,check:Services['check'],t:Label){
  const names=[...new Set(job.parts.map(p=>p.name))];
  const temp=job.report??uniqueTab('_Blank',new Set(names.map(n=>n.toLowerCase())));
  const commands:Fields[]=[{kind:'workbook.renameSheet',sheetId:target.first,name:temp}];
  if(job.native){
    for(const [i,p] of job.parts.entries()){
      if(p.axes){commands.push({kind:'workbook.addSheet',name:p.name});continue}
      commands.push({kind:'workbook.copyWorksheetFrom',sourceId:p.book.id,sourceRevision:p.book.revision,
        sheetId:p.sheet.id,name:p.name,state:'visible',position:i+1});
    }
  }else for(const name of names)commands.push({kind:'workbook.addSheet',name});
  if(!job.report)commands.push({kind:'workbook.deleteSheet',sheetId:target.first});
  await target.send(commands);
  const sheets=await target.sheets();
  for(const part of job.parts){
    const tab=sheets.find(s=>s.name===part.name);
    if(!tab)throw Error(t('未找到输出工作表','Missing output sheet')+' · '+part.name);
    if(!job.native||part.axes){
      await check(part.book);
      if(part.axes){
        for(const row of bands(part.axes.rows))for(const col of bands(part.axes.columns)){
          await appendParts({...part,start:row.start,output:row.offset+1,width:col.length,height:row.length},
            String(tab.id),target,read,t,col.start,col.offset+1);
        }
      }else await appendParts(part,String(tab.id),target,read,t);
      await check(part.book);
    }
  }
  if(job.report){
    const values=[[t('来源文件','Workbook'),t('工作表','Sheet'),t('行数','Rows'),t('结果位置','Result')],
      ...job.parts.map(p=>[p.book.name,sourceName(p),job.native?'':p.height,p.name+'!'+p.range])];
    await target.send([{kind:'sheet.setRange',sheet:target.first,startCell:'A1',values},
      ...job.parts.map((p,i)=>({kind:'sheet.setHyperlink',sheetId:target.first,range:'D'+(2+i),
        location:"'"+p.name.replaceAll("'","''")+"'!"+p.range,display:p.name+'!'+p.range}))]);
  }
  await target.save();
}

async function exportJobs(panel:ReturnType<typeof localPanel>,services:Services,directory:PathListing|undefined,jobs:Job[],t:Label){
  if(!directory||!jobs.length)throw Error(t('请先预览并选择目录','Preview and select a folder'));
  const paths=outputPaths(jobs,directory,t);
  panel.body.inert=true;
  let done=0;
  try{
    for(const book of new Set(jobs.flatMap(j=>j.parts.map(p=>p.book))))await services.check(book);
    for(const [i,job] of jobs.entries()){
      if(!panel.panel.isConnected)break;
      panel.status.textContent=job.file+' · '+(i+1)+' / '+jobs.length;
      const target=await services.create(paths[i]!);
      directory.entries.push({kind:'file',name:job.file,path:paths[i]!});
      try{await writeOutput(job,target,services.read,services.check,t)}
      finally{await target.close?.()}
      done++;
    }
    panel.status.textContent=t('已导出 ','Exported ')+done+' / '+jobs.length+' · '+directory.path;
  }catch(e){
    throw Error(t('已完成 ','Completed ')+done+' / '+jobs.length+' · '+jobs[done]?.file+' · '+String(e));
  }finally{panel.body.inert=false}
}

export function bookOutputMenu(tools:OfficeTools,services:Services){
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const modes:[Mode,string][]=[['split',t('工作簿按工作表拆分','Split by worksheet')],['append',t('合并成一个工作表','Append to one sheet')],
    ['same',t('按相同表名合并工作表','Append by sheet name')],['combine',t('整合成一个工作簿','Combine in one workbook')],
    ['regroup',t('按相同表名整合工作簿','Group workbooks by sheet name')]];
  return (anchor:HTMLElement)=>[...modes.map(([initial,label])=>({label,run:()=>{
    const source=services.current();
    const mode=selectField(t('处理方式','Operation'),modes,initial);
    const first=input(t('起始行','Starting row'),'1','number');first.min='1';first.max=String(sheetLimits.rows);
    const rowField=field(first.placeholder,first);
    const include=input(t('包含隐藏工作表','Include hidden sheets'),'','checkbox');
    const list=element('div','sheet-local-body'),sample=element('div','sheet-local-body');
    const prefix=input(t('文件名','File name'));
    const fileField=field(prefix.placeholder,prefix);
    const entries:(Selection&{box:HTMLInputElement;wrap:HTMLLabelElement;hidden:boolean})[]=[];
    let jobs:Job[]=[],directory:PathListing|undefined;
    const panel=localPanel(tools,anchor,label,t('导出副本','Export copies'),async()=>{
      try{await exportJobs(panel,services,directory,jobs,t)}
      finally{jobs=[]}
    },()=>!!directory&&!!jobs.length);
    const reset=()=>{
      jobs=[];panel.action.disabled=true;sample.replaceChildren();
      const values=['append','same'].includes(mode.value);
      rowField.hidden=!values;
      panel.status.textContent=values?t('从起始行逐段追加，保留值和格式，含该行的表头。','Append from the starting row, including headers. Values and formatting only.'):
        t('原生复制，保留支持的公式和格式。无法单独复制的依赖会报告错误。','Copy supported formulas and formats. Unsupported dependencies will be reported.');
      for(const entry of entries){
        entry.wrap.hidden=entry.hidden&&!include.checked||mode.value==='split'&&entry.book.id!==source.id;
        if(entry.wrap.hidden)entry.box.checked=false;
      }
    };
    const add=(book:Source)=>{
      if(entries.some(row=>row.book.id===book.id))return;
      const all=input(book.name,'','checkbox');
      const group=element('div','sheet-local-body');
      group.append(field(book.name,all));
      for(const sheet of book.sheets){
        const text=String(sheet.name),box=input(text,'','checkbox'),wrap=field(text,box);
        box.checked=book.id!==source.id||sheet.id===services.active();
        const hidden=sheet.hidden===true||['hidden','veryHidden'].includes(String(sheet.state));
        entries.push({book,sheet,box,wrap,hidden});
        box.onchange=()=>{all.checked=false;all.indeterminate=true;reset()};
        group.append(wrap);
      }
      all.onchange=()=>{for(const row of entries)if(row.book===book&&!row.wrap.hidden)row.box.checked=all.checked;reset()};
      list.append(group);
    };
    const books=button(t('添加文件','Add files'),()=>services.add(added=>{
      added.forEach(add);reset();if(!panel.panel.isConnected)panel.open();
    }));
    const change=()=>{
      const multiple=['split','regroup'].includes(mode.value);
      prefix.value=mode.value==='split'?stem(source.name)+'-':multiple?'':t('合并结果','Combined');
      fileField.firstElementChild!.textContent=multiple?t('文件名前缀','File prefix'):prefix.placeholder;
      books.hidden=mode.value==='split';reset();
    };
    const show=button(t('预览结果','Preview'),()=>{
      reset();
      try{
        const active=entries.filter(e=>e.box.checked&&!e.wrap.hidden);
        jobs=outputPlan(mode.value as Mode,active,Number(first.value),prefix.value,t);
        for(const job of jobs){
          sample.append(element('strong','',job.file));
          for(const p of job.parts){
            const text=p.book.name+' / '+sourceName(p)+' → '+p.name+'!'+p.range;
            const row=element('div','',text);row.style.overflowWrap='anywhere';sample.append(row);
          }
        }
        panel.status.textContent=active.length+t(' 张工作表，',' sheets, ')+jobs.length+t(' 个输出文件',' output files');
        panel.action.disabled=!directory;
      }catch(error){panel.status.textContent=String(error)}
    });
    const target=input(t('保存文件夹','Destination folder'));target.readOnly=true;
    const choose=button(t('选择目录','Choose folder'),()=>services.folder(dir=>{
      directory=dir;target.value=dir.path;panel.action.disabled=!jobs.length;if(!panel.panel.isConnected)panel.open();
    }));
    add(source);mode.onchange=change;include.onchange=reset;first.oninput=reset;prefix.oninput=reset;
    panel.body.append(field(mode.ariaLabel!,mode),field(include.placeholder,include),list,books,rowField,fileField,
      show,sample,field(target.placeholder,target),choose);
    change();panel.open();
  }})),...pageActions(tools,services,anchor,t)];
}

type PageSource={book:Source;tabs:{sheet:Fields;first:number;last:number}[];count:number};
type PageRange=PageSource&{from:number;to:number};
type Axes={rows:number[];columns:number[]};
export async function inspectPages(book:Source,read:Read,t:Label):Promise<PageSource>{
  const tabs:PageSource['tabs']=[];
  let count=0;
  for(const sheet of book.sheets){
    if(sheet.hidden===true||['hidden','veryHidden'].includes(String(sheet.state)))continue;
    const page=await read(book.id,{view:'print',sheet:sheet.id,page:1});
    const n=Number(page.count);
    if(!Number.isSafeInteger(n)||n<1)throw Error(t('无法取得页数','Page count unavailable')+' · '+sheet.name);
    tabs.push({sheet,first:count+1,last:count+n});
    count+=n;
  }
  if(!count)throw Error(t('没有可见页','No visible pages'));
  return {book,tabs,count};
}
export async function pagePlan(inputs:PageRange[],split:number|undefined,prefix:string,read:Read,t:Label){
  if(split===undefined&&new Set(inputs.map(i=>i.book.id)).size<2)throw Error(t('请至少选择两个文件','Select at least two files'));
  if(split!==undefined&&(!Number.isSafeInteger(split)||split<1||inputs.length!==1))throw Error(t('请检查固定页数','Check pages per file'));
  const jobs:Job[]=[];
  const filenames=new Set<string>();
  let names=new Set<string>(),size=0;
  for(const {book,tabs,count,from,to} of inputs){
    if(!Number.isSafeInteger(from)||!Number.isSafeInteger(to)||from<1||from>to||to>count)
      throw Error(t('请检查页码范围','Check page range')+' · '+book.name);
    for(const {sheet,first,last} of tabs){
      let start=Math.max(from,first);
      while(start<=Math.min(last,to)){
        if(!size){
          jobs.push({file:'',parts:[],native:true});
          names=new Set();
        }
        const job=jobs.at(-1)!;
        const end=Math.min(last,to,split?start+split-size-1:Infinity);
        const whole=start===first&&end===last;
        for(let n=start;n<=end;n+=whole?last-first+1:1){
          const page=n-first+1;
          const name=uniqueTab(String(sheet.name)+(whole?'':' p'+page),names);
          let axes:Axes|undefined;
          if(!whole){
            const data=await read(book.id,{view:'print',sheet:sheet.id,page});
            const rows=records(data.rows).map(r=>Number(r.index)),columns=records(data.columns).map(r=>Number(r.index));
            if(!rows.length||!columns.length||data.endNotes||[...rows,...columns].some(i=>!Number.isSafeInteger(i)||i<1))
              throw Error(t('此页没有可复制的单元格','No cells to copy on page')+' · '+name);
            axes={rows,columns};
          }
          job.parts.push({book,sheet,name,axes,start:1,output:1,height:0,width:0,range:String(n)+(whole&&end>n?'–'+end:'')});
        }
        size+=end-start+1;
        if(size===split)size=0;
        start=end+1;
      }
    }
  }
  for(const job of jobs){
    const base=split?prefix+job.parts[0]!.name:prefix.replace(/\.xlsx$/iu,'');
    if(!base.trim()||/[\\/:*?"<>|\x00-\x1f]/u.test(base))throw Error(t('请检查文件名','Check file name'));
    let name=base;
    for(let i=2;filenames.has(name.toLowerCase());i++)name=base+' ('+i+')';
    filenames.add(name.toLowerCase());
    job.file=name+'.xlsx';
  }
  return jobs;
}

// Print titles can be disjoint from the body. Copy each contiguous run once.
function bands(axis:number[]){
  const runs:{start:number;offset:number;length:number}[]=[];
  for(const [i,n] of axis.entries()){
    const prev=runs.at(-1);
    if(prev&&prev.start+prev.length===n)prev.length++;
    else runs.push({start:n,offset:i,length:1});
  }
  return runs;
}
function pageActions(tools:OfficeTools,services:Services,anchor:HTMLElement,t:Label){
  return [true,false].map(split=>{
    const label=split?t('按页拆分文档','Split by page'):t('按页合并文档','Merge by page');
    return {label,run:()=>{
      const source=services.current();
      const items:PageRange[]=[];
      const list=element('div','sheet-local-body'),preview=element('div','sheet-local-body');
      const group=input(t('固定页数','Pages per file'),'1','number');group.min='1';
      const filename=input(split?t('文件名前缀','File prefix'):t('输出名称','Output name'),split?'':stem(source.name)+'(1).xlsx');
      const dest=input(t('保存文件夹','Destination folder'));dest.readOnly=true;
      let directory:PathListing|undefined,jobs:Job[]=[],version=0;
      const panel=localPanel(tools,anchor,label,split?t('开始拆分','Split'):t('开始合并','Merge'),async()=>{
        try{await exportJobs(panel,services,directory,jobs,t)}
        finally{jobs=[]}
      },()=>!!directory&&!!jobs.length);
      const invalidate=()=>{
        version++;jobs=[];panel.action.disabled=true;preview.replaceChildren();
        const count=items.reduce((sum,i)=>sum+Math.max(0,i.to-i.from+1),0);
        panel.status.textContent=!split&&items.length<2?t('请至少选择两个文件','Select at least two files'):
          t('可见工作表共选中 ','Selected pages in visible sheets: ')+count+t(' 页','');
      };
      const paint=()=>{
        invalidate();list.replaceChildren();
        for(const [i,item] of items.entries()){
          const title=element('strong','',item.book.name+' · '+item.count+t(' 页',' pages'));
          title.style.overflowWrap='anywhere';list.append(title);
          for(const key of ['from','to'] as const){
            const ctrl=input(key==='from'?t('从第几页','From page'):t('到第几页','To page'),String(item[key]),'number');
            ctrl.min='1';ctrl.max=String(item.count);ctrl.oninput=()=>{item[key]=Number(ctrl.value);invalidate()};
            list.append(field(ctrl.placeholder,ctrl));
          }
          if(!split){
            const move=(by:number)=>{items.splice(i,1);if(by)items.splice(i+by,0,item);paint()};
            const up=button(t('上移','Up'),()=>move(-1)),down=button(t('下移','Down'),()=>move(1));
            up.disabled=!i;down.disabled=i===items.length-1;
            const bar=element('div','sheet-settings-actions');
            bar.append(up,down,button(t('移除','Remove'),()=>move(0)));list.append(bar);
          }
        }
      };
      const add=async(books:Source[])=>{
        if(!panel.panel.isConnected)panel.open();
        invalidate();panel.body.inert=true;
        try{
          for(const book of books)if(!items.some(i=>i.book.id===book.id)){
            const result=await inspectPages(book,services.read,t);
            items.push({...result,from:1,to:result.count});
          }
          paint();
        }catch(e){paint();panel.status.textContent=String(e)}
        finally{panel.body.inert=false}
      };
      const show=button(t('预览结果','Preview'),()=>{
        invalidate();
        const token=version;
        void pagePlan(items,split?Number(group.value):undefined,filename.value,services.read,t).then(plan=>{
          if(token!==version)return;
          if(directory)outputPaths(plan,directory,t);
          for(const job of plan){
            preview.append(element('strong','',job.file));
            for(const p of job.parts){
              const row=element('div','',p.book.name+' · '+p.range+' → '+p.name);
              row.style.overflowWrap='anywhere';preview.append(row);
            }
          }
          if(plan.some(j=>j.parts.some(p=>p.axes)))preview.append(element('div','muted',
            t('部分工作表按页分别导出可见值和格式。公式转为结果，图形等对象不随页复制。','Partial sheets export visible values and formats per page, without live formulas or objects.')));
          jobs=plan;panel.action.disabled=!directory||!jobs.length;
        }).catch(e=>{if(token===version)panel.status.textContent=String(e)});
      });
      const choose=button(t('选择目录','Choose folder'),()=>services.folder(dir=>{
        directory=dir;dest.value=dir.path;
        if(!panel.panel.isConnected)panel.open();
        try{outputPaths(jobs,dir,t);panel.action.disabled=!jobs.length}
        catch(e){invalidate();panel.status.textContent=String(e)}
      }));
      group.oninput=filename.oninput=invalidate;
      panel.body.append(list,split?field(group.placeholder,group):button(t('添加文件','Add files'),()=>services.add(items=>void add(items))),
        field(filename.placeholder,filename),show,preview,field(dest.placeholder,dest),choose);
      panel.open();void add([source]);
    }};
  });
}
