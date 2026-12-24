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
import type { SheetSelection } from './sheet-workbench.js';
import type {PathEntry,PathListing} from '@mokrew/contracts/paths';
import {sheetAddress,sheetColumn,sheetLimits,sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { object, records, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {annotationObjects} from './sheet-annotation-tools.js';

type Read=(request:Fields)=>Promise<Fields>;
type Label=(zh:string,en:string)=>string;
type List=(path:string)=>Promise<PathListing>;

function fileUri(file:string,separator:string){
  const path=separator==='\\'?file.replaceAll('\\','/'):file;
  if(!path.startsWith('/')&&!/^[A-Za-z]:\//u.test(path))throw Error('Invalid file path');
  if(path.startsWith('//'))throw Error('Only local paths are supported');
  const escaped=path.split('/').map((part,i)=>i===0&&/^[A-Za-z]:$/u.test(part)?part:encodeURIComponent(part)).join('/');
  return (escaped.startsWith('/')?'file://':'file:///')+escaped;
}

export async function fileLinksPlan(list:List,path:string,recursive:boolean,full:boolean,sheet:string,
  cell:string,read:Read,t:Label,active:()=>boolean=()=>true){
  const start=sheetAddress(cell);
  if(!start)throw Error(t('请选择起始单元格','Choose a starting cell'));
  const entries:PathEntry[]=[],dirs=[path],seen=new Set<string>();
  let separator='/';
  for(const folder of dirs){
    if(!active())return;
    const dir=await list(folder);
    separator=dir.separator;
    if(dir.file||dir.path!==folder||seen.has(dir.path))throw Error(t('目录已改变，请重新选择','Directory changed. Select it again.'));
    seen.add(dir.path);
    const prefix=folder.endsWith(separator)?folder:folder+separator;
    for(const item of dir.entries){
      if(item.path!==prefix+item.name||item.name==='..'||item.name==='.'||item.name.includes(separator))continue;
      if(item.kind==='file')entries.push(item);
      else if(recursive)dirs.push(item.path);
      if(dirs.length>1000||entries.length>1000)throw Error(t('请缩小选择范围，每次最多处理 1000 个文件和 1000 个目录','Select up to 1,000 files and 1,000 folders'));
    }
  }
  if(start.row+entries.length-1>sheetLimits.rows)throw Error(t('输出超过工作表末行','Output exceeds the last row'));
  const col=sheetColumn(start.column),ref=(i:number)=>col+(start.row+i);
  const snapshot=await annotationObjects(sheet,read,t);
  const occupied=new Set<string>();
  for(const link of snapshot.objects){
    if(link.kind!=='hyperlink')continue;
    const r=sheetRange(String(link.reference));
    if(!r||start.column<r.start.column||start.column>r.end.column)continue;
    for(let i=Math.max(start.row,r.start.row);i<=Math.min(start.row+entries.length-1,r.end.row);i++)occupied.add(col+i);
  }
  for(let i=0;i<entries.length;i+=500){
    const range=ref(i)+':'+ref(Math.min(entries.length-1,i+499));
    const page=await read({view:'foreign-clipboard',sheet,range,expected:snapshot.expected,includeFormulaKind:true});
    const content=object(page.content),cells=records(content.cells);
    if(cells.length!==Math.min(entries.length-i,500))throw Error(t('无法核对目标区域','Cannot read the destination'));
    for(const c of cells)if(c.formula||c.formulaKind||c.unavailable||object(c.content).kind!=='blank')occupied.add(col+c.row);
  }
  const rows=entries.map((item,i)=>({cell:ref(i),target:fileUri(item.path,separator),path:item.path,
    display:full?item.path:item.name,conflict:occupied.has(ref(i))}));
  const commands=rows.flatMap(({cell,target,display})=>[
    {kind:'sheet.setCell',sheet,cell,value:display},
    {kind:'sheet.setHyperlink',sheetId:sheet,range:cell,target,display}]);
  return {rows,commands,expected:snapshot.expected,conflicts:occupied.size};
}

export function sheetFileLinks(tools:OfficeTools,selected:()=>SheetSelection|undefined,read:Read,
  batch:(commands:Fields[])=>Promise<void>,pick:(next:(path:string)=>void)=>void,list:List):MenuAction {
  const t:Label=(zh,en)=>tools.label([zh,en]),label=t('创建文件超链接','Create file links');
  return {label,run:()=>{
    const source=selected();
    if(!source)return;
    pick(path=>{
      const dialog=element('dialog','sheet-settings'),body=element('div','sheet-local-body'),
        footer=element('div','sheet-settings-actions'),notice=element('div','muted');
      const sub=input(t('包含子目录','Include subfolders'),'','checkbox'),
        full=input(t('显示完整路径','Show full path'),'','checkbox'),
        destination=input(t('起始单元格','Starting cell'),source.cell);
      const title=element('div','',path),preview=element('div','sheet-range-scroll');
      title.style.overflowWrap='anywhere';preview.style.maxHeight='40vh';preview.style.overflow='auto';
      notice.setAttribute('role','status');
      let revision=0,plan:Awaited<ReturnType<typeof fileLinksPlan>>;
      const refresh=async()=>{
        const id=++revision;
        submit.disabled=true;plan=undefined;preview.replaceChildren();notice.textContent=t('正在读取目录…','Reading folder…');
        const current=()=>dialog.open&&revision===id;
        try{
          const next=await fileLinksPlan(list,path,sub.checked,full.checked,source.sheet,destination.value.trim(),read,t,current);
          if(!next||!current())return;
          plan=next;
          const table=element('table','sheet-range-preview');
          table.style.tableLayout='fixed';table.style.width='100%';
          for(const cells of [[t('位置','Cell'),t('显示名','Label'),t('文件路径','Path')],
            ...plan.rows.map(r=>[r.cell+(r.conflict?' ⚠':''),r.display,r.path])]){
            const row=table.insertRow();
            for(const text of cells){
              const c=row.insertCell();c.textContent=c.title=text;c.style.whiteSpace='normal';c.style.overflowWrap='anywhere';
            }
          }
          preview.append(table);
          notice.textContent=next.conflicts?t('请改选空白区域，已有内容或链接 ','Select an empty destination. Conflicts: ')+next.conflicts
            :t('文件数量 ','Files: ')+next.rows.length;
          submit.disabled=!!next.conflicts||!next.rows.length;
        }catch(error){if(current())notice.textContent=error instanceof Error?error.message:String(error)}
      };
      const cancel=button(t('取消','Cancel'),()=>dialog.close());
      const submit=button(t('确定','OK'),async()=>{
        if(!plan||plan.conflicts||!plan.rows.length)return;
        submit.disabled=cancel.disabled=body.inert=true;
        try{
          const {commands,expected}=plan;
          if(selected()?.sheet!==source.sheet)throw Error(t('工作表已改变','Worksheet changed'));
          await read({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId:source.sheet},expected});
          if(dialog.open){await batch(commands);dialog.close()}
        }catch(error){notice.textContent=error instanceof Error?error.message:String(error)}
        finally{cancel.disabled=body.inert=false}
      },undefined,'primary-button');
      dialog.oncancel=e=>{if(cancel.disabled)e.preventDefault()};
      dialog.onclose=()=>dialog.remove();
      dialog.setAttribute('aria-label',label);
      body.append(title,field(destination.placeholder,destination),field(sub.placeholder,sub),field(full.placeholder,full),preview);
      for(const control of [sub,full,destination])control.oninput=refresh;
      footer.append(cancel,submit);
      dialog.append(element('h3','',label),body,notice,footer);
      document.body.append(dialog);dialog.showModal();void refresh();
    });
  }};
}
