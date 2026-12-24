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
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {owner,tool,stage,page,action} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-ui-form-date-calculation-20261210.pdf';
export const sharedWidgetFixtures=[file];
const hash=data=>createHash('sha256').update(data).digest('hex');
export async function checkSharedWidget(ctx) {
  const {host,project,openOffice,reopenSavedOffice,activeDocument,resize,hit,call,until,ui,evaluate,
    valueOf,mouseClick,shot,saveDocument,waitForForm,savedChecklistSamples:out}=ctx;
  const path=join(project,file);
  const report={file,original:hash(readFileSync(path)),steps:[]};
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const contents=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'fields',limit:100}})).content;
  const status=async(label,value,left)=>{
    const c=await until(async()=>{
      const a=await contents(),f=a.items.find(row=>row.name==='dispatch');
      if(f?.value===value && f.widgets[0].rect[0]===left)return a;
    },label+' reaches Agent');
    const f=c.items.find(row=>row.name==='dispatch');
    assert.deepEqual(f.widgets.map(w=>[w.pageNumber,w.rect]),[[1,[left,278,left+156,304]],[2,[160,278,316,304]]]);
    const s=await state();
    await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(c.revision))),label+' on paper');
    const step={label,value,left,id:s.id,revision:s.revision,cursor:s.cursor,dirty:s.dirty,
      ast:c.revision,field:f.id,widgets:f.widgets,disk:hash(readFileSync(path))};
    console.log(label,step.value,step.left,step.cursor);
    report.steps.push(step);writeFileSync(join(out,'shared.json'),JSON.stringify(report,null,2));
    return step;
  };
  const history=(redo=false)=>hit(redo?'redo':'undo','.office-quick-actions '+action(redo?'重做':'撤销')+':enabled');
  const widget=stage(1)+' .pdf-page-widget [aria-label="Dispatch code"]';
  const ribbon=label=>'.document-ribbon '+action(label)+':enabled';
  const enter=async()=>{
    await hit('enable editing','button.document-mode[aria-label="编辑"]');
    await hit('form tools','.document-ribbon [role=tab][aria-label="填写并签名"]');
    await hit('fill',ribbon('填写字段'));
    await until(()=>evaluate('Boolean('+ui(widget)+')'),'native shared control');
  };
  await resize(1680,1010);await owner(ctx);await openOffice(file,page(1));await enter();
  const start=await status('original','A42',160);
  await mouseClick(widget);
  await until(()=>evaluate('document.activeElement==='+ui(widget)),'focus first occurrence');
  await evaluate(ui(widget)+'.select()');await call('Input.insertText',{text:'B907'});
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9});
  const filled=await status('filled','B907',160);
  assert.equal(filled.cursor,start.cursor+1);
  await history();await status('fill-undo','A42',160);
  await history(true);await status('fill-redo','B907',160);
  await hit('design',ribbon('设计字段'));
  await hit('select a widget',ribbon('调整字段尺寸'));
  await hit('first page dispatch widget','[role=menuitem][aria-label="dispatch"]');
  await valueOf('.form-popover input[aria-label="左位置（pt）"]','170');
  await hit('move only that widget','.form-popover button[type=submit]:enabled');
  await waitForForm();
  const moved=await status('moved','B907',170);
  assert.equal(moved.cursor,filled.cursor+1);
  await history();await status('move-undo','B907',160);
  await history(true);await status('move-redo','B907',170);
  assert.equal(report.steps.every(s=>s.disk===report.original),true);
  await shot('widget-first-only');
  await saveDocument();copyFileSync(path,join(out,'first.pdf'));
  await reopenSavedOffice(file,page(1));await enter();
  const cold=await status('reopen','B907',170);
  assert.notEqual(cold.id,start.id);
  const update=async command=>{
    const {revision}=await state();
    await tool(ctx,'document_edit',{id:await activeDocument(),revision,requestId:'edit-shared-'+revision,command});
  };
  await update({kind:'pdf.setFormFieldValue',fieldName:'dispatch',value:'C814'});
  await status('agent-fill','C814',170);
  await until(()=>evaluate(ui(widget)+'?.value==="C814"'),'observe live value in first field');
  await history();await status('agent-fill-undo','B907',170);
  await history(true);await status('agent-fill-redo','C814',170);
  await hit('design after Agent fill',ribbon('设计字段'));
  await update({kind:'pdf.updateFormField',fieldId:cold.field,widgetId:cold.widgets[0].id,pageNumber:1,x:180,y:278,width:156,height:26});
  await status('agent-move','C814',180);
  await history();await status('agent-move-undo','C814',170);
  await history(true);await status('agent-move-redo','C814',180);
  await hit('inspect new placement',ribbon('调整字段尺寸'));
  await hit('peer target','[role=menuitem][aria-label="dispatch"]');
  const left=ui('.form-popover input[aria-label="左位置（pt）"]');
  await until(()=>evaluate(left+'?.value==="180"'),'current position on paper');
  await shot('widget-agent-position');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await waitForForm();
  await saveDocument();copyFileSync(path,join(out,'second.pdf'));
  await reopenSavedOffice(file,page(1));await enter();
  await status('cold','C814',180);
  await until(()=>evaluate(ui(widget)+'?.value==="C814"'),'cold first control');
}
