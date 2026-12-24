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
import { optionalField } from '@mokrew/contracts/field-values';
import { finite, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { isJsonValue } from '@mokrew/contracts/json-values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { presentationSources } from './presentation-sources.js';
import { toolOwnerArgs, type Tab } from '@mokrew/workbench/workbench';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readAssembly = reader(shape({
  document: shape({name: text, revision: finite}),
  content: shape({presentation: shape({slides: list(optional(isJsonValue))})}),
}), 'document.preview');
const readExportFile = reader(shape({path: text, size: finite}), 'document.save');

type Row = { id: string; revision: number; name: string; count: number; range: string; active: boolean };
type Source = { id:string; revision:number; pages:number[] };
type Output = { name:string; sources:Source[] };

function pageRange(range: string, count: number) {
  const result: number[] = [];
  let previous = 0;
  for (const segment of range.split(/[,，、]/u)) {
    const value = /^\s*(\d+)(?:\s*[-–—]\s*(\d+))?\s*$/u.exec(segment);
    if (!value) return [];
    const start = Number(value[1]), end = Number(value[2] ?? value[1]);
    if (start<=previous || start>end || end>count) return [];
    for(let p=start;p<=end;p++) result.push(p);
    previous = end;
  }
  return result;
}

function chunks(pages: number[], count: number, equal: boolean) {
  const length = equal ? Math.floor(pages.length/count) : count;
  let extra = equal ? pages.length % count : 0;
  const groups: number[][] = [];
  for(let i=0;i<pages.length;) {
    const size=length+(extra > 0 ? 1 : 0);
    if (extra>0) extra--;
    groups.push(pages.slice(i,i+size));
    i+=size;
  }
  return groups;
}

export function openPresentationAssembly(app: Workbench, tab: Tab, id: string, path: string | undefined,
  initial: 'split'|'merge', signal: AbortSignal) {
  const t = (zh:string,en:string)=>officeLabel(app,[zh,en]);
  const workspace=tab.workspaceId;
  const scope={workspace,...toolOwnerArgs(tab)};
  const dialog=element('dialog','office-dependency-bundle pptx-assembly');
  const title=t('演示文稿拆分与合并','Split and merge presentations');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  let controller: AbortController | undefined;
  const sources = presentationSources(app, scope, dialog, signal, () => controller?.abort());
  const { close } = sources;
  header.append(element('strong','',title),button(app.tr('close'),close,'x'));
  const body=element('div','office-dependency-bundle-assets');
  const rows:Row[]=[];
  const list=element('div','pptx-assembly-list');
  const operation=element('select');
  operation.setAttribute('aria-label',t('操作方式','Operation'));
  operation.add(new Option(t('拆分','Split'),'split'));
  operation.add(new Option(t('合并','Merge'),'merge'));
  operation.value=initial;
  const mode=element('select');
  mode.add(new Option(t('固定页数','Fixed page count'),'fixed'));
  mode.add(new Option(t('页面范围','Page ranges'),'ranges'));
  mode.add(new Option(t('文档个数均分','Equal parts'),'equal'));
  mode.setAttribute('aria-label',t('拆分方式','Split by'));
  const count=input(t('每份页数','Pages per file'),'1','number');
  count.min='1'; count.step='1'; count.required=true;
  const amount=field(count.placeholder,count);
  const output=input(t('输出名称','Output name'),t('合并演示文稿','Merged presentation')+'.pptx');
  const outputLabel=field(output.placeholder,output);
  const controls=element('div','pptx-assembly-controls');
  const status=element('output');
  status.setAttribute('aria-live','polite');
  const summary=element('div','muted');
  const files=element('div','pptx-assembly-results');
  const directory=input(t('输出目录','Output directory'),path?.replace(/[\\/][^\\/]+$/u,'') ?? '');
  if (directory.value===path) directory.value='';
  const settings=element('dialog','office-dependency-bundle pptx-assembly-settings');
  const timeout=input(t('超时停止（秒）','Time limit (seconds)'),'120','number');
  timeout.min='1';timeout.max='3600';timeout.required=true;
  const show=input(t('完成后打开输出目录','Show folder after completion'),'','checkbox');
  let limit=120, reveal=false;
  const browse=(value:string, confirm:(dir:string)=>void) => openPathPicker(app, {
    kind:'directory', ...optionalField('workspace', workspace), ...optionalField('initialDirectory', value || undefined),
    title:t('选择输出目录','Choose an output directory'),accept:app.tr('confirm'),
    confirm:async ([p])=>confirm(p),
  });
  const folder=element('div','pptx-assembly-controls');
  folder.append(field(directory.placeholder,directory),button(t('选择目录','Choose folder'),()=>{
    browse(directory.value,value=>{directory.value=value});
  },'folder-open'));
  const settingsBody=element('div','office-dependency-bundle-assets');
  const row=element('label');
  row.append(show,show.placeholder);
  settingsBody.append(folder,field(timeout.placeholder,timeout),row);
  const settingsFooter=element('footer');
  let outputFolder=directory.value;
  settingsFooter.append(button(app.tr('cancel'),()=>settings.close()),button(t('保存设置','Save settings'),()=>{
    if (!timeout.reportValidity() || !directory.value.trim()) return;
    limit=Number(timeout.value);
    reveal=show.checked;
    outputFolder=directory.value.trim();
    settings.close();refresh();
  },undefined,'primary-button'));
  settings.append(settingsBody,settingsFooter);
  const setup=button(t('输出设置','Output settings'),()=>{
    directory.value=outputFolder;
    timeout.value=String(limit);show.checked=reveal;
    settings.showModal();
  },undefined,'flat-button');
  const add=textButton(t('添加演示文稿','Add presentations'),()=>{
    openPathPicker(app, {kind:'file',multiple:true,...optionalField('workspace', workspace),title:t('添加演示文稿','Add presentations'),accept:app.tr('confirm'),
      confirm:async paths=>{
        for (const path of paths) {
          if(!/\.pptx$/iu.test(path)) throw new Error(t('请选择 PPTX 文件','Select a PPTX file'));
          await sources.add(path, enlist);
        }
        render();
      }});
  },'plus');
  const select=(include:(row:Row)=>boolean)=>{for(const row of rows) row.active=include(row);render()};
  controls.append(operation,add,button(t('全选','Select all'),()=>select(()=>true)),
    button(t('清空选择','Clear selection'),()=>select(()=>false)),
    button(t('仅当前文档','Current only'),()=>select(row=>row.id===id)));
  const parameters=element('div','pptx-assembly-controls');
  parameters.append(mode,amount,outputLabel,setup);
  const footer=element('footer');
  const start=button(t('开始处理','Start'),()=>void run(),undefined,'primary-button');
  const stop=button(t('停止','Stop'),()=>controller?.abort());
  stop.hidden=true;
  footer.append(button(app.tr('cancel'),close),stop,start);
  const folderLabel=element('small','muted');
  body.append(controls,list,parameters,folderLabel,summary,status,files);
  dialog.append(header,body,footer,settings);

  async function enlist(sourceId:string) {
    const existing=rows.find(r=>r.id===sourceId);
    if(existing){existing.active=true;return false}
    const {document,content}=readAssembly(await app.api(
      'document.preview',{...scope,id:sourceId,view:'workbench'},sources.signal));
    sources.signal.throwIfAborted();
    const count=content.presentation.slides.length;
    const range=count>1?'1–'+count:'1';
    rows.push({id:sourceId,revision:document.revision,name:document.name,count,range,active:true});
    return true;
  }
  function render(){
    list.replaceChildren();
    rows.forEach((row,i)=>{
      const line=element('div','pptx-assembly-row');
      line.dataset.presentation=row.name;
      const active=input(row.name,'','checkbox');
      active.checked=row.active;
      const label=element('label');
      label.append(active,element('span','',row.name));
      const range=input(t('页码范围','Page range')+' '+row.name,row.range);
      range.disabled=!row.active;
      range.oninput=()=>{row.range=range.value;refresh()};
      active.onchange=()=>{row.active=active.checked;range.disabled=!row.active;refresh()};
      line.append(label,element('small','',row.count+t(' 页',' pages')),range);
      for(const delta of [-1,1]){
        const move=button((delta<0?t('上移','Move up'):t('下移','Move down'))+' '+row.name,()=>{
          rows.splice(i+delta,0,...rows.splice(i,1));render();
        },delta<0?'chevron-up':'chevron-down');
        move.disabled=!rows[i+delta];line.append(move);
      }
      line.append(button(t('移除','Remove')+' '+row.name,()=>{rows.splice(i,1);sources.remove(row.id);render()},'x'));
      list.append(line);
    });
    refresh();
  }
  function plan():Output[]{
    const chosen=rows.filter(row=>row.active);
    if(!chosen.length) throw new Error(t('请选择演示文稿','Select a presentation'));
    if(!outputFolder) throw new Error(t('请在输出设置中选择目录','Choose a destination in output settings'));
    const split=operation.value==='split', ranges=split && mode.value==='ranges';
    const items:Output[]=[];
    const mergeSources:Source[]=[];
    const names=new Set<string>();
    for(const row of chosen){
      const groups=(ranges?row.range.split(/[;；]/u):[row.range]).map(range=>pageRange(range,row.count));
      const pages=groups.flat();
      if(groups.some(group=>!group.length)||new Set(pages).size!==pages.length)
        throw new Error(row.name+t(' 的页码范围无效',' has an invalid page range'));
      const source={id:row.id,revision:row.revision,pages};
      if(!split){mergeSources.push(source);continue}
      if(!ranges&&(!count.validity.valid||count.valueAsNumber>pages.length))
        throw new Error(row.name+t(' 的页数不足',' has too few slides'));
      const parts=ranges?groups:chunks(pages,count.valueAsNumber,mode.value==='equal');
      const base=row.name.replace(/\.pptx$/iu,'');
      parts.forEach((part,i)=>{
        const stem=base+'-'+String(i+1).padStart(2,'0');
        let name=stem+'.pptx';
        for(let copy=2;names.has(name.toLowerCase());copy++) name=stem+'-'+copy+'.pptx';
        names.add(name.toLowerCase());
        items.push({name,sources:[{...source,pages:part}]});
      });
    }
    if(!split){
      if(mergeSources.length<2) throw new Error(t('合并至少需要两份文稿','Select at least two files to merge'));
      const name=output.value.trim();
      if(!/^[^\\/:*?"<>|\x00-\x1f]+\.pptx$/iu.test(name))throw new Error(t('请输入有效的 .pptx 文件名','Enter a valid .pptx name'));
      items.push({name,sources:mergeSources});
    }
    return items;
  }
function refresh() {
    const split=operation.value==='split';
    outputLabel.hidden=split;
    mode.hidden=!split;
    amount.hidden=!split || mode.value==='ranges';
    const caption=mode.value==='equal'?t('文档个数','Number of files'):t('每份页数','Pages per file');
    if(amount.firstElementChild)amount.firstElementChild.textContent=caption;
    count.setAttribute('aria-label',caption);
    folderLabel.textContent=t('输出到 ','Destination ')+outputFolder;
    start.disabled=true;
    status.textContent='';
    try{
      const tasks=plan();
      const pages=tasks.reduce((n,job)=>n+job.sources.reduce((sum,s)=>sum+s.pages.length,0),0);
      summary.textContent=pages+t(' 页 · ',' pages · ')+tasks.length+t(' 份输出',' outputs')
        +(split && mode.value==='ranges'?t(' · 用分号分隔各文件',' · Separate files with semicolons'):'');
      start.disabled=false;
    } catch(e) {summary.textContent=e instanceof Error ? e.message:String(e)}
  }
  async function run(){
    if(controller) return;
    const work=new AbortController();
    controller=work;
    let completed=0;
    const timer=window.setTimeout(()=>work.abort(),limit*1000);
    stop.hidden=false;start.disabled=body.inert=true;
    files.replaceChildren();
    try {
      const tasks=plan();
      for(const task of tasks){
        status.textContent=t('正在生成 ','Writing ')+(completed+1)+' / '+tasks.length+' · '+task.name;
        const result=readExportFile(await app.api('document.save',{
          ...scope,id,copy:'pptx-assembly',sources:task.sources,path:outputFolder.replace(/[\\/]$/u,'')+'/'+task.name,
        },work.signal));
        work.signal.throwIfAborted();
        completed++;
        const entry=textButton(task.name,()=>{close();app.act(()=>app.openPath(result.path,workspace,undefined,tab))},'file-slides');
        entry.title=result.path;
        files.append(entry);
      }
      status.textContent=t('已完成 ','Completed ')+completed+' / '+tasks.length;
      if(reveal) openPathPicker(app, {kind:'file',...optionalField('workspace', workspace),initialDirectory:outputFolder,
        title:t('输出目录','Output directory'),accept:t('打开','Open'),
        confirm:async ([path])=>{close();await app.openPath(path,workspace,undefined,tab)},
      });
    } catch(e) {
      status.textContent=(work.signal.aborted?t('已停止','Stopped'):String(e))+t(' · 已完成 ',' · Completed ')+completed;
    } finally {
      clearTimeout(timer);
      controller=undefined;
      body.inert=false; stop.hidden=true;
      start.disabled=false;
    }
  }
  for(const control of [operation,mode,count,output])control.oninput=refresh;
  document.body.append(dialog);
  dialog.showModal();
  start.disabled=body.inert=true;
  app.act(async()=>{
    try {
      const existing=app.openPresentationTabs(tab);
      for(const source of existing) if(source.resource) await enlist(source.resource);
      if(!rows.some(r=>r.id===id)) await enlist(id);
      render();
    } finally {body.inert=false}
  });
}
