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
import { readSurveyEdits } from './sheet-planned-edits.js';
import { booleanFields, isSheetRecord, isSheetList, isStringList, numericFields, optionalText, recordsOf, textFields } from './sheet-inputs.js';
import type { SheetWorkbench, SheetSelection } from './sheet-workbench.js';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

type SharedRange = { reference:string; sheet:string; height:number; width:number; protectedSheet:boolean; exportable:boolean;
  permissions:{name:string;ranges:string[];verifier?:string;descriptors:number}[] };
type Source = { id:string; part:string; title:string; sheet:string; range:string; table:string;
  fields:{label:string;target:string;required:boolean}[] };
type Response = {id:string;answers:string[];missing:string[]};
type Incoming = {source:Source;responses:Response[]};

function sharedRange(value: Fields): value is SharedRange {
  return textFields(value,'reference','sheet') && numericFields(value,'height','width')
    && booleanFields(value,'protectedSheet','exportable') && recordsOf(value.permissions,
      item => typeof item.name === 'string' && isStringList(item.ranges) && optionalText(item.verifier)
        && typeof item.descriptors === 'number');
}

function surveySource(value: unknown): value is Source {
  return isSheetRecord(value) && textFields(value,'id','part','title','sheet','range','table')
    && recordsOf(value.fields, item => textFields(item,'label','target') && typeof item.required === 'boolean');
}

function incoming(value: Fields): value is Incoming {
  return surveySource(value.source) && recordsOf(value.responses, item =>
    typeof item.id === 'string' && isStringList(item.answers) && isStringList(item.missing));
}

function dialogFor(view: SheetWorkbench, anchor:HTMLElement, caption:Caption, css:string) {
  const local = (value:Caption) => view.tools.label(value);
  const title = local(caption);
  const dialog = element('dialog','pdf-scan-preview worksheet-distribution '+css);
  dialog.setAttribute('aria-label',title);
  const header = element('header');
  header.append(element('strong','',title),button(local(['关闭','Close']),()=>dialog.close(),'x'));
  const panel = element('div','pdf-signing-body');
  const status = element('p','muted worksheet-distribution-status');
  status.setAttribute('role','status');
  dialog.append(header,panel);
  dialog.addEventListener('close',()=>{dialog.remove();if(anchor.isConnected)anchor.focus()},{once:true});
  document.body.append(dialog);
  dialog.showModal();
  const report = (error:unknown) => { status.textContent = error instanceof Error ? error.message : String(error) };
  return {dialog,panel,status,report,local};
}

export function openSheetRangeSharing(view:SheetWorkbench,anchor:HTMLElement,selection:SheetSelection,sheets:Fields[]) {
  const {dialog,panel,status,report,local}=dialogFor(view,anchor,['分享单元格范围','Share cell range'],'worksheet-share-range');
  const chooser=element('select');
  chooser.setAttribute('aria-label',local(['共享工作表','Worksheet to share']));
  chooser.append(...sheets.filter(sheet=>!sheet.kind||sheet.kind==='worksheet')
    .map(sheet=>new Option(String(sheet.name),String(sheet.id))));
  chooser.value=selection.sheet;
  const address=input(local(['共享范围','Range to share']),selection.range);
  const form=element('form','worksheet-distribution-tools');
  const permissions=element('section','worksheet-share-permissions');
  const check=textButton(local(['查看范围权限','Inspect range access']),()=>form.requestSubmit(),'key-round');
  form.append(field(chooser.getAttribute('aria-label')??'',chooser),field(address.placeholder,address),check);
  form.addEventListener('submit',event=>{event.preventDefault();void update()});
  chooser.addEventListener('change',()=>{address.value=chooser.value===selection.sheet?selection.range:'A1';void update()});
  address.addEventListener('input',()=>{download.disabled=true});
  const footer=element('footer','pdf-signing-actions');
  const download=textButton(local(['保存独立工作簿','Save standalone workbook']),()=>void save(),'download');
  footer.append(download);
  panel.append(form,status,permissions,footer);
  let requested=0;
  let busy=false;
  void update();

  async function update() {
    const number=++requested;
    download.disabled=true;
    permissions.replaceChildren();
    try {
      const reportValue=await view.sheetData('shareRange',{sheet:chooser.value,range:address.value.trim()});
      if (!sharedRange(reportValue)) throw new Error('Invalid range sharing report');
      if(!dialog.open||number!==requested)return;
      status.textContent=reportValue.sheet+'!'+reportValue.reference+' · '+reportValue.height+' × '+reportValue.width;
      if(!reportValue.exportable) status.textContent += ' · '+local(['单次最多保存 500 个单元格','Save up to 500 cells at a time']);
      permissions.append(element('strong','',local(['已有范围编辑权限','Existing range permissions'])));
      if(!reportValue.permissions.length) permissions.append(element('p','muted',local(['范围内没有单独的编辑权限','No separate edit permission in this range'])));
      for(const item of reportValue.permissions) {
        const card=element('div','worksheet-share-permission');
        card.dataset.permissionName=item.name;
        const kind=item.verifier==='legacy' ? local(['旧式密码验证','Legacy password verifier']) : item.verifier
          ? local(['现代密码验证','Modern password verifier']) : local(['范围无密码','Range has no password']);
        card.append(element('span','',item.name),element('code','',item.ranges.join(' ')),
          element('small','muted',[kind,local([item.descriptors+' 个访问描述符',item.descriptors+' access descriptors'])].join(' · ')));
        permissions.append(card);
      }
      if(reportValue.protectedSheet) permissions.append(element('p','muted',local(['当前工作表已启用保护','Worksheet protection is active'])));
      download.disabled=busy||!reportValue.exportable;
    }catch(error){if(number===requested)report(error)}
  }

  async function save() {
    if(busy||download.disabled)return;
    busy=true;
    download.disabled=true;
    try {
      const result=await view.sheetData('shareRange',{action:'export',sheet:chooser.value,range:address.value.trim()});
      if(!dialog.open)return;
      const name=String(result.name);
      const payload=decodeBase64(String(result.base64));
      const url=URL.createObjectURL(new Blob([payload],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
      const link=element('a');
      link.href=url;
      link.download=name;
      link.click();
      setTimeout(()=>URL.revokeObjectURL(url),10_000);
      status.textContent=local(['已生成独立工作簿','Standalone workbook created'])+' · '+name;
    }catch(error){report(error)}
    finally{busy=false;download.disabled=false}
  }
}

export function openSheetSurveyIntake(view:SheetWorkbench,anchor:HTMLElement,selection:SheetSelection) {
  const {dialog,panel,status,report,local}=dialogFor(view,anchor,['查看表单来料','View form responses'],'worksheet-survey-intake');
  const sourceField=element('select');
  const sourceLabel=local(['链接表单','Linked form']);
  sourceField.setAttribute('aria-label',sourceLabel);
  const toolbar=element('div','worksheet-distribution-tools');
  const load=textButton(local(['选择授权的回复工作簿','Choose authorized responses workbook']),()=>choose(),'file-input');
  toolbar.append(field(sourceLabel,sourceField),load);
  const bindings=element('p','muted worksheet-survey-bindings');
  const results=element('div','worksheet-survey-results');
  const footer=element('footer','pdf-signing-actions');
  const append=textButton(local(['导入选中记录','Import selected responses']),()=>void commit(),'check');
  footer.append(append);
  panel.append(toolbar,status,bindings,results,footer);
  let sources:Source[] = [];
  let picked:{base64:string;name:string}|undefined;
  let responses:Incoming|undefined;
  const checked=new Set<string>();
  let busy=false;
  load.disabled=append.disabled=true;
  void view.sheetData('surveyIntake',{sheet:selection.sheet}).then(result=>{
    if(!dialog.open)return;
    if (!isSheetList(result.sources) || !result.sources.every(surveySource)) throw new Error('Invalid survey sources');
    sources=result.sources;
    sourceField.append(...sources.map(source=>new Option(source.title,source.part)));
    select();
  }).catch(report);
  sourceField.addEventListener('change',select);

  function select() {
    checked.clear();
    picked=undefined;
    responses=undefined;
    results.replaceChildren();
    append.disabled=true;
    const source=sources.find(item=>item.part===sourceField.value);
    load.disabled=!source;
    if(!source){
      status.textContent=local(['当前工作表没有链接表单','No linked forms on this worksheet']);
      bindings.textContent='';
      return;
    }
    status.textContent=source.title+' · '+source.sheet+'!'+source.range+' · '+source.table;
    bindings.textContent=source.fields.map(item=>item.label+' → '+item.target).join(' · ');
  }

  function choose() {
    const part=sourceField.value;
    view.file(['选择授权的回复工作簿','Choose authorized responses workbook'],load,['xlsx','xlsm','xltx','xltm'],async data=>{
      const result=await view.sheetData('surveyIntake',{action:'responses',sheet:selection.sheet,part,base64:data.base64});
      if(!dialog.open||sourceField.value!==part)return;
      picked=data;
      if (!incoming(result)) throw new Error('Invalid survey responses');
      responses=result;
      paint();
    });
  }

  function paint() {
    if(!responses||!picked)return;
    const {source,responses:rows}=responses;
    checked.clear();
    append.disabled=true;
    const count=rows.filter(row=>!row.missing.length).length;
    status.textContent=picked.name+' · '+source.sheet+'!'+source.range+' · '
      +local([count+' 条完整 · '+(rows.length-count)+' 条待补充',count+' complete · '+(rows.length-count)+' incomplete']);
    const table=element('table');
    const heading=element('thead');
    const titles=element('tr');
    titles.append(...['',local(['响应编号','Response ID']),...source.fields.map(field=>field.label),local(['状态','Status'])]
      .map(value=>element('th','',value)));
    heading.append(titles);
    const body=element('tbody');
    for(const row of rows) {
      const tr=element('tr');
      tr.dataset.formResponse=row.id;
      const select=element('input');
      select.type='checkbox';
      select.disabled=Boolean(row.missing.length);
      select.setAttribute('aria-label',local(['选择响应 ','Select response '])+row.id);
      select.addEventListener('change',()=>{
        if(select.checked)checked.add(row.id);else checked.delete(row.id);
        append.disabled=busy||!checked.size;
      });
      const checkbox=element('td');
      checkbox.append(select);
      const message=row.missing.length ? local(['缺少必填项','Required fields missing'])+' · '+row.missing.join(', ') : local(['可导入','Ready to import']);
      tr.append(checkbox,element('td','',row.id),...row.answers.map(value=>element('td','',value)),element('td','',message));
      body.append(tr);
    }
    table.append(heading,body);
    results.replaceChildren(table);
  }

  async function commit() {
    if(busy||!picked||!checked.size)return;
    busy=true;
    append.disabled=true;
    try {
      const plan=await view.sheetData('surveyIntake',{action:'import-plan',sheet:selection.sheet,
        part:sourceField.value,base64:picked.base64,responses:[...checked]});
      await view.tools.dispatch({kind:'document.batch',commands:readSurveyEdits(plan.commands)});
      dialog.close();
    }catch(error){report(error)}
    finally{busy=false;append.disabled=!checked.size}
  }
}
