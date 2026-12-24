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
import type { EditOf, SpreadsheetEdit, WorkbookContext } from './sheet-workbench.js';
import { errorText } from '@mokrew/contracts/schema';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { readOpened, readRevision, readPreview } from './sheet-action-results.js';
import { finite, list, reader, shape, text } from '@mokrew/contracts/response-checks';
import { analysisRows, numericFields, isStringList } from './sheet-inputs.js';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { RangePicker } from './sheet-page-setup.js';
import { gridPickButton } from './sheet-tool-controls.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Fields=Record<string,unknown>;
type Source={id:string;name:string};
const readWorkbook = reader(shape({
  document: shape({revision:finite}),
  content: shape({workbook:shape({sheets:list(shape<Source>({id:text, name:text}))})}),
}), 'consolidation workbook');
type Book={id:string;name:string;revision:number;sheets:Source[]};
type Reference={sheet:Source;range:string;display:string;book?:Book};
type Settings={operation:string;top:boolean;left:boolean;link:boolean;sources:{name:string;range:string}[]};
// A cancelled edit must not overwrite the most recently accepted references.
const remembered=new WeakMap<Workbench,Map<string,Settings>>();
type Report={destination:string;rowCount:number;blockers:string[];collisions:string[];collisionCount:number;
  rows:{kind:string;fields:{cell:string;value:unknown;formula?:string}[]}[]};
function consolidationReport(value: Fields): value is Report {
  return typeof value.destination === 'string' && numericFields(value,'rowCount','collisionCount')
    && isStringList(value.blockers) && isStringList(value.collisions) && analysisRows(value.rows);
}

export interface ConsolidationContext {
  scope:WorkbookContext['scope'];
  editor:boolean;
  pick:RangePicker;
  revision:()=>number|undefined;
  pivotSource?:(range:string)=>void;
}

const absolute=(ref:string)=>ref.replace(/([A-Z]+)(\d+)/gu,'$$$1$$$2');
const quote=(name:string)=>/^[\p{L}_][\p{L}\d_.]*$/u.test(name)?name:"'"+name.replaceAll("'","''")+"'";
const unquote=(name:string)=>name.startsWith("'")&&name.endsWith("'")?name.slice(1,-1).replaceAll("''","'"):name;
const equal=(one:string,two:string)=>one.toLowerCase()===two.toLowerCase();

export function openConsolidation(app:Workbench,sheetId:string,range:string,sheets:Source[],
    read:(query:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(edit:SpreadsheetEdit)=>Promise<void>,
    locate:(cell:string)=>void,context?:ConsolidationContext):void {
  const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const title=context?.pivotSource?t('合并计算透视来源','Consolidate source for PivotTable'):t('合并计算','Consolidate');
  const key=JSON.stringify([context?.scope.id,sheetId,!!context?.pivotSource]);
  const memory=remembered.get(app)??new Map<string,Settings>();
  if(context)remembered.set(app,memory);
  const panel=element('div','menu sheet-analysis-tool sheet-consolidate');
  panel.setAttribute('role','dialog');panel.setAttribute('aria-label',title);
  const form=element('form');
  const caption=(name:string)=>element('span','',name);
  const check=(name:string)=>{
    const label=element('label');
    const node=element('input');
    node.type='checkbox';
    node.setAttribute('aria-label',name);
    label.append(node,caption(name));
    return {node,label};
  };
  const operation=element('select');
  operation.setAttribute('aria-label',t('函数','Function'));
  const functions=[
    ['SUM','求和','Sum'],['COUNTA','计数','Count'],['AVERAGE','平均值','Average'],
    ['MAX','最大值','Max'],['MIN','最小值','Min'],['PRODUCT','乘积','Product'],
    ['COUNT','计数值','Count numbers'],['STDEV','标准偏差','StdDev'],['STDEVP','总体标准偏差','StdDevp'],
    ['VAR','方差','Var'],['VARP','总体方差','Varp'],
  ] as const;
  for(const [op,zh,en] of functions)operation.add(new Option(t(zh,en),op));
  const functionField=element('label','sheet-consolidate-field');
  functionField.append(caption(t('函数(F)','Function')),operation);
  const reference=input(t('引用位置','Reference'));reference.placeholder='';
  const refLine=element('div','sheet-consolidate-reference');
  const picker=gridPickButton(app,panel,reference,change=>{
    stopDirect();
    const stop=context?.pick(value=>change(readReference(value).display));
    if(!stop){startDirect();return}
    return ()=>{stop();startDirect()};
  });
  const browse=button(t('浏览(B)…','Browse…'),browseBook);
  browse.disabled=!context;
  refLine.append(reference,picker,browse);
  const external=element('select');
  external.setAttribute('aria-label',t('来源工作表','Source worksheet'));
  external.hidden=true;
  const refField=element('div','sheet-consolidate-field');
  refField.append(caption(t('引用位置(R)','Reference')),refLine,external);
  const list=element('select','sheet-consolidate-sources');
  list.size=8;
  list.setAttribute('aria-label',t('所有引用位置','All references'));
  const references:Reference[]=[];
  const add=button(t('添加(A)','Add'),addReference);
  const remove=button(t('删除(D)','Delete'),deleteReference);
  const buttons=element('div','sheet-consolidate-actions');
  buttons.append(add,remove);
  const listField=element('div','sheet-consolidate-field');
  listField.append(caption(t('所有引用位置(E)','All references')),list,buttons);
  const labels=element('div','sheet-consolidate-field');
  const labelOptions=element('div','sheet-consolidate-actions');
  const top=check(t('首行(T)','Top row')),left=check(t('最左列(L)','Left column'));
  labelOptions.append(top.label,left.label);
  labels.append(element('strong','',t('标签位置','Use labels in')),labelOptions);
  const details=element('details','sheet-consolidate-preview');
  const summary=element('summary');
  const destination=input(t('目标首格','Destination start'),range.split(':')[0]);
  const target=element('label','sheet-consolidate-target');
  target.append(caption(t('目标首格','Destination start')),destination);
  const output=element('div','sheet-data-preview');
  const linked=check(t('创建到源数据的链接','Create links to source data'));
  const refreshButton=button(t('刷新预览','Refresh preview'),()=>void refresh());
  details.append(summary,target,linked.label,refreshButton,output);
  const status=element('div','sheet-consolidate-status');
  status.setAttribute('role','status');
  const overwrite=check(t('覆盖已有目标单元格','Overwrite occupied output cells'));
  const close=button(t('关闭','Close'),()=>app.popups.close(true));
  const submit=element('button','primary-button',t('确定','OK'));
  if(context?.pivotSource){
    top.node.checked=true;top.node.disabled=true;
    left.node.checked=true;linked.node.checked=true;
    details.open=true;
    details.append(element('p','muted',t('先将合并结果写入目标区域，再从该区域创建透视表。两个步骤可分别撤销。',
      'Write the consolidation to the destination first, then create a PivotTable from it. Each step can be undone separately.')));
    submit.textContent=t('生成合并区域并继续','Consolidate and continue');
  }
  submit.type='submit';
  const actions=element('div','sheet-consolidate-actions sheet-consolidate-footer');
  actions.append(close,submit);
  form.append(functionField,refField,listField,labels,details,status,overwrite.label,actions);
  panel.append(element('strong','sheet-consolidate-title',title),form);

  const books=new Map<string,Book>();
  let activeBook:Book|undefined;
  let pending:AbortController|undefined;
  let preview:{command:Omit<EditOf<'sheet.consolidateRanges'>,'kind'>;report:Report;revision?:number}|undefined;
  let applying=false;
  const stale=()=>new Error(t('工作簿已更改，请重新预览。','The workbook changed. Refresh the preview.'));
  function readReference(value:string):Reference {
    const original=value.trim().replace(/^=/u,'');
    const split=original.lastIndexOf('!');
    const prefix=split<0?'':unquote(original.slice(0,split));
    const raw=original.slice(split+1);
    const bounds=sheetRange(raw);
    if(!bounds||bounds.sheet||split>=0&&!prefix)throw Error(t('请输入单元格区域。','Enter a cell range.'));
    const ref=raw.replaceAll('$','').toUpperCase().split(':').map(s=>s.trim()).join(':');
    const parsed=/^\[([^\]]+)\](.+)$/u.exec(prefix);
    const book=parsed?books.get(itemAt(parsed,1).toLowerCase()):undefined;
    if(parsed&&!book)throw Error(t('请先浏览并选择来源工作簿。','Browse for the source workbook first.'));
    const name=parsed?.[2]??prefix;
    const sheet=(book?.sheets??sheets).find(s=>name?equal(s.name,name):s.id===sheetId);
    if(!sheet)throw Error(t('找不到来源工作表。','Source worksheet not found.'));
    const display=quote((book?'['+book.name+']':'')+sheet.name)+'!'+absolute(ref);
    return {sheet,range:ref,display,...optionalField('book', book)};
  }
  function referenceButtons(){
    add.disabled=!reference.value.trim()||applying;
    remove.disabled=list.selectedIndex<0||applying;
  }
  function showSource(item:Reference){
    reference.value=item.display;
    activeBook=item.book;
    external.hidden=!activeBook;
    if(activeBook){
      external.replaceChildren(...activeBook.sheets.map(s=>new Option(s.name,s.id)));
      external.value=item.sheet.id;
    }
    referenceButtons();
  }
  function resetSource(){
    list.selectedIndex=-1;
    reference.value='';
    activeBook=undefined;
    external.hidden=true;
    referenceButtons();
    reference.focus();
  }
  function addReference(){
    if(applying)return;
    try{
      const item=readReference(reference.value);
      if(references.some(r=>r.book?.id===item.book?.id&&r.sheet.id===item.sheet.id&&r.range===item.range))
        throw Error(t('该引用位置已添加。','This reference has already been added.'));
      references.push(item);
      list.add(new Option(item.display));
      list.selectedIndex=references.length-1;
      showSource(item);
      reference.focus();reference.select();
      void refresh();
    }catch(error){status.textContent=errorText(error)}
  }
  function deleteReference(){
    const index=list.selectedIndex;
    if(index<0||applying)return;
    references.splice(index,1);
    list.remove(index);
    resetSource();
    void refresh();
  }

  function browseBook(){
    if(!context||applying)return;
    const {scope,editor}=context;
    let next:Book|undefined;
    openPathPicker(app,{
      kind:'file',title:t('选择来源工作簿','Choose a source workbook'),...optionalField('workspace', scope.workspace),
      accept:app.tr('confirm'),extensions:['xlsx','xlsm','xltx','xltm'],
      confirm:async([path])=>{
        const opened=await app.api('document.open',{...scope,path,editor}).then(readOpened);
        if(opened.id===scope.id)throw Error(t('本工作簿请直接选取区域。','Select this workbook’s ranges directly.'));
        const result=await app.api(
          'document.preview',{...scope,id:opened.id,view:'workbench'}).then(readWorkbook);
        const name=path.split(/[\\/]/u).at(-1)??path;
        const other=books.get(name.toLowerCase());
        if(other&&other.id!==opened.id)throw Error(t('已选取另一个同名文件。','A different workbook with this name is already selected.'));
        const available=result.content.workbook.sheets;
        if(!available.length)throw Error(t('没有可用的工作表。','No worksheets available.'));
        next={id:opened.id,revision:result.document.revision,name,sheets:available};
      },
      accepted:()=>{
        if(!next||context.revision()===undefined)return;
        books.set(next.name.toLowerCase(),next);
        show();
        const sheet=itemAt(next.sheets, 0);
        showSource({book:next,sheet,range:'A1',display:quote('['+next.name+']'+sheet.name)+'!$A$1'});
        reference.setSelectionRange(reference.value.lastIndexOf('!')+1,reference.value.length);
      },
      cancelled:()=>{if(context.revision()!==undefined)show()},
    });
  }
  async function sources(signal:AbortSignal) {
    const result:Fields[]=[];
    let size=0;
    for(const {sheet,range,book} of references){
      const area=sheetRange(range);
    if (!area) throw new Error('Invalid consolidation range');
    const {start,end}=area;
      size+=(end.row-start.row+1)*(end.column-start.column+1);
      if(size>50000)throw Error(t('来源合计不得超过 50000 格。','Select at most 50,000 cells in total.'));
      const source:Fields={sheetId:sheet.id,range};
      if(book&&context){
        const response=await app.api('document.preview',{
          ...context.scope,id:book.id,view:'consolidateRanges',sheetId:sheet.id,captureRange:range,
        },signal).then(readPreview);
        if(response.document.revision!==book.revision)throw Error(t('来源工作簿已更改，请重新选择。','The source workbook changed. Choose it again.'));
        source.snapshot={book:book.name,name:sheet.name,values:response.content.values};
      }
      result.push(source);
    }
    return result;
  }
  function invalidate(){
    pending?.abort();preview=undefined;
    overwrite.node.checked=false;overwrite.label.hidden=true;
    submit.disabled=true;output.replaceChildren();
    status.textContent='';
    summary.textContent=t('预览及目标首格','Preview and destination')+' · '+destination.value;
  }
  async function refresh(){
    if(applying)return;
    invalidate();
    details.hidden=!references.length;
    linked.node.disabled=references.some(s=>s.book);
    if(linked.node.disabled)linked.node.checked=false;
    if(!references.length){submit.disabled=false;return}
    const request=pending=new AbortController();
    const revision=context?.revision();
    try{
      const dest=destination.value.trim().replaceAll('$','').toUpperCase();
      if(!sheetAddress(dest))throw Error(t('请输入有效的目标首格。','Invalid destination cell.'));
      const command={sheetId,destination:dest,operation:operation.value,useTopRow:top.node.checked,
        useLeftColumn:left.node.checked,link:linked.node.checked,sources:await sources(request.signal)};
      if(request.signal.aborted)return;
      const report=await read({view:'consolidateRanges',...command},request.signal);
      if (!consolidationReport(report)) throw new Error('Invalid consolidation result');
      if(request.signal.aborted)return;
      if(context&&(revision===undefined||context.revision()!==revision))throw stale();
      preview={report,command,...optionalField('revision', revision)};
      summary.textContent=t('预览及目标首格','Preview and destination')+' · '+report.destination;
      const table=element('table');
      for(const row of report.rows){
        const tr=table.insertRow();tr.dataset.analysisKind=row.kind;
        for(const field of row.fields){
          const td=tr.insertCell();
          td.textContent=String(field.value??'');td.dataset.analysisCell=field.cell;
          if(field.formula)td.title='='+field.formula;
        }
      }
      output.append(table);
      if(report.rowCount>report.rows.length)output.append(caption(t('仅显示前 150 行','Showing the first 150 rows')));
      status.textContent=report.blockers.map(message=>message==='The output overlaps a source range'?
        t('目标区域与来源重叠。','Output overlaps source.'):message).join(' · ');
      if(!report.blockers.length&&report.collisionCount){
        overwrite.label.hidden=false;
        status.textContent=t('已有内容 ','Occupied ')+report.collisions.slice(0,5).join(', ');
      }
      submit.disabled=Boolean(report.blockers.length||report.collisionCount);
    }catch(error){
      if(!request.signal.aborted)status.textContent=errorText(error);
    }
  }
  async function commit(){
    if(applying||submit.disabled)return;
    if(!references.length){
      if(reference.value.trim())addReference();
      else status.textContent=t('请添加引用位置。','Add a reference.');
      return;
    }
    if(!preview||preview.report.blockers.length||preview.report.collisionCount&&!overwrite.node.checked)return;
    const {command,revision,report}=preview;
    if(context?.pivotSource){
      const labels=report.rows[0]?.fields.map(cell=>String(cell.value??'').trim())??[];
      if(!command.useTopRow||labels.length<2||report.rowCount<2||labels.some(v=>!v)||new Set(labels).size!==labels.length){
        status.textContent=t('请选择具有唯一标题和数据行的来源，或启用链接以保留首列标题。','Choose ranges with unique headers and data, or link to preserve the corner label.');
        return;
      }
    }
    applying=true;
    form.inert=true;
    stopDirect();
    const request=pending=new AbortController();
    try{
      for(const book of new Set(references.map(item=>item.book))){
        if(!book)continue;
        const state=await app.api('document.status',{...context?.scope,id:book.id},request.signal).then(readRevision);
        if(state.revision!==book.revision)throw stale();
      }
      if(request.signal.aborted||!panel.isConnected)return;
      if(context&&(revision===undefined||context.revision()!==revision))throw stale();
      await apply({kind:'sheet.consolidateRanges',...command,allowOverwrite:overwrite.node.checked});
      if(context){
        if(references.some(r=>r.book))memory.delete(key);
        else memory.set(key,{operation:operation.value,top:top.node.checked,left:left.node.checked,link:linked.node.checked,
          sources:references.map(r=>({name:r.sheet.name,range:r.range}))});
      }
      if(panel.isConnected)app.popups.close(true);
      locate(String(command.destination));
      if(context?.pivotSource)context.pivotSource(report.destination);
    }catch(error){
      applying=false;form.inert=false;
      if(!panel.isConnected)return;
      invalidate();
      status.textContent=errorText(error);
      details.open=true;
      startDirect();
    }
  }

  let direct:(()=>void)|undefined;
  function stopDirect(){
    direct?.();direct=undefined;
    panel.removeAttribute('data-selecting');
  }
  function startDirect(){
    if(!context||!panel.isConnected||applying||direct)return;
    const events=new AbortController();
    let picking=false;
    const restore=context.pick(value=>{
      if(!picking)return;
      const item=readReference(value);
      list.selectedIndex=-1;
      showSource(item);
    });
    if(!restore)return;
    direct=()=>{events.abort();restore()};
    panel.dataset.selecting='true';
    document.addEventListener('pointerdown',event=>{
      if(!(event.target instanceof Element)||panel.contains(event.target))return;
      if(event.target.closest('.worksheet-grid,.worksheet-tab')){
        picking=true;
      }else{
        event.stopPropagation();event.preventDefault();
      }
    },{capture:true,signal:events.signal});
    const end=()=>{
      if(!picking)return;
      queueMicrotask(()=>{
        picking=false;
        if(!events.signal.aborted){reference.focus();reference.select()}
      });
    };
    document.addEventListener('pointerup',end,{signal:events.signal,capture:true});
    document.addEventListener('pointercancel',end,{signal:events.signal,capture:true});
  }

  function show(){
    app.popups.open(new DOMRect(Math.max(6,innerWidth/2-166),Math.max(6,innerHeight/2-261),0,0),
      panel,true,false,'bottom',()=>{pending?.abort();stopDirect()});
    reference.focus();startDirect();
    void refresh();
  }
  external.onchange=()=>{
    const sheet=activeBook?.sheets.find(s=>s.id===external.value);
    if(!sheet||!activeBook)return;
    reference.value=quote('['+activeBook.name+']'+sheet.name)+'!'+reference.value.slice(reference.value.lastIndexOf('!')+1);
    reference.focus();referenceButtons();
  };
  list.onchange=()=>{
    const item=references[list.selectedIndex];
    if(item)showSource(item);
    referenceButtons();
  };
  list.onkeydown=event=>{
    if(event.key==='Delete'||event.key==='Backspace'){event.preventDefault();deleteReference()}
  };
  reference.oninput=()=>{list.selectedIndex=-1;referenceButtons()};
  reference.onkeydown=event=>{
    if(event.key==='Enter'&&!event.isComposing&&list.selectedIndex<0){event.preventDefault();addReference()}
  };
  operation.onchange=top.node.onchange=left.node.onchange=linked.node.onchange=destination.onchange=()=>void refresh();
  destination.oninput=invalidate;
  overwrite.node.onchange=()=>{submit.disabled=!preview||!!preview.report.blockers.length||!overwrite.node.checked};
  form.onsubmit=event=>{event.preventDefault();void commit()};
  referenceButtons();
  show();
  // The dialog starts with an empty list even when a file already has native
  // dataConsolidate refs. Reuse only actions accepted in this document session.
  function restore(){
    const settings=memory.get(key);
    if(!settings||!panel.isConnected||reference.value||references.length)return;
    const restored=settings.sources.map(source=>readReference(quote(source.name)+'!'+source.range));
    for(const item of restored){references.push(item);list.add(new Option(item.display))}
    list.selectedIndex=-1;
    operation.value=settings.operation||'SUM';
    top.node.checked=settings.top;left.node.checked=settings.left;linked.node.checked=settings.link;
    referenceButtons();
    void refresh();
  }
  if(context)try{restore()}catch{memory.delete(key)}
}
