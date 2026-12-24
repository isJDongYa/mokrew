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
import { copyFileSync,readFileSync } from 'node:fs';
import { join } from 'node:path';

const choices='pdf-17-field-data-and-flatten.pdf';
const resetSource='pdf-89-native-form-destination.pdf';
const unsigned='pdf-30-signature-fields-and-appearances.pdf';
const signed='comparison-30-certified-and-approved.pdf';
const restricted='pdf-ui-form-action-signature-restriction-20261211.pdf';
const image='signature-30-blue-review.png';
export const pdfFormInteractionFixtures=[choices];
export const pdfFormActionSignatureFixtures=[resetSource,unsigned,signed,restricted];
export const pdfSignaturePlacementFixtures=[unsigned,image];

const tab='.document-ribbon [role=tab][aria-label="填写并签名"]';
const button=label=>'button[aria-label='+JSON.stringify(label)+']';
const ribbon=label=>'.document-ribbon '+button(label);
const stage=number=>'.pdf-stage[data-page="'+number+'"]:not([hidden])';
const canvas=number=>stage(number)+' canvas.pdf-page';

function inputEvents(call) {
  const key=async(key,code,windowsVirtualKeyCode,modifiers=0)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  const mouse=(type,point,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1,modifiers});
  return {key,mouse};
}

function formPanel({activeDocument,evaluate,hit,host,ui,until}) {
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const preview=async(page=1)=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const field=async(name,page=1)=>(await preview(page)).formFields.find(item=>item.name===name);
  const fill=async()=>{
    await hit('select the in-page filling tools',tab);
    await hit('fill native PDF fields',ribbon('填写字段')+':enabled');
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="fill"'),'enter the actual in-page filling mode');
  };
  const edit=async()=>{
    await hit('fit the native form sheet',button('适应整页'));
    if ((await status()).mode==='read') {
      await hit('edit the local sample copy','button.document-mode[aria-label="编辑"]:enabled');
    }
    await until(async()=> (await status()).mode==='edit','work in the native editable PDF view');
  };
  return {status,preview,field,fill,edit};
}

export async function checkPdfFormInteractionDesktop(context) {
  const {call,evaluate,hit,mouseClick,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,
    ui,until,valueOf}=context;
  const {key}=inputEvents(call);
  const {status,preview,field,fill,edit}=formPanel(context);
  const choice=name=>'.pdf-document[data-pdf-tool="fill"] .pdf-page-widget select[aria-label='+JSON.stringify(name)+']';
  await resize(1540,1020);
  await openOffice(choices,canvas(1));
  await edit();
  await fill();
  const menu=choice('destination');
  await shot('pdf-native-field-before-opening-the-choice');
  await mouseClick(menu);
  await key('ArrowDown','ArrowDown',40);
  await key('Escape','Escape',27);
  assert.equal((await field('destination')).value,'North route');
  assert.equal((await status()).cursor,0);
  await until(()=>evaluate('document.activeElement==='+ui(menu)),'close the native choice popup while leaving focus and its value in place');
  await key('ArrowDown','ArrowDown',40);
  await until(()=>evaluate(`document.activeElement?.getAttribute('aria-label')==='South route' && document.activeElement?.getAttribute('role')==='menuitemradio'`),
    'highlight the other option without committing it while cycling by keyboard').catch(async error=>{
      throw new Error(error.message+' '+JSON.stringify(await evaluate(`({active:document.activeElement?.outerHTML,
        options:[...document.querySelectorAll('.menu [role=menuitemradio]')].map(row=>row.getAttribute('aria-label')),
        selection:${ui(menu)}?.value})`)),{cause:error});
    });
  await key('Enter','Enter',13);
  await until(async()=> (await field('destination')).value==='South route','confirm the other actual export value by keyboard');
  await shot('pdf-native-dropdown-escape-and-confirmed-export-value');

  const radio=async name=> (await field('receiving')).widgets.find(widget=>widget.appearance.normal.some(entry=>entry.state===name));
  const day=await radio('Day'),night=await radio('Night');
  const widgetInput=widget=>'.pdf-page-widget[data-pdf-widget='+JSON.stringify(widget.id)+'] input';
  await mouseClick(widgetInput(day));
  await until(async()=> (await field('receiving')).value==='Day','select the first native radio widget');
  await until(()=>evaluate(`${ui(widgetInput(day))}?.checked && !${ui(widgetInput(night))}?.checked`),'make the actual radio group exclusive');
  const radioRevision=(await preview()).astRevision.revision;
  await until(()=>evaluate(`${ui(stage(1)+' .pdf-surface')}?.dataset.pdfRevision===${JSON.stringify(String(radioRevision))}`),
    'wait for the radio transaction to mount the current live page controls');
  await hit('show native page navigation','.document-ribbon [role=tab][aria-label="开始"]');
  await until(()=>evaluate('Boolean('+ui('.office-page-tools input[aria-label="页码"]')+')'),'show the real page-number input before selecting the multiple-choice page');
  await valueOf('.office-page-tools input[aria-label="页码"]','2');
  await until(()=>evaluate('Boolean('+ui(canvas(2))+')'),'navigate to the real multiple-choice list');
  await fill();
  const multi=choice('Review categories');
  await until(()=>evaluate(ui(multi)+'?.multiple'),'retain multi-select form semantics on the PDF page');
  await evaluate(ui(multi)+'.focus({preventScroll:true})');
  await key('ArrowDown','ArrowDown',40,8);
  await until(async()=>JSON.stringify((await field('labels',2)).value)===JSON.stringify(['Priority','Temperature']),
    'extend the actual selected list values with Shift and the arrow key');
  await shot('pdf-native-multiple-choice-two-selected-values');
  await saveDocument();
  await reopenSavedOffice(choices,'canvas.pdf-page');
  assert.equal((await field('destination')).value,'South route');
  assert.equal((await field('receiving')).value,'Day');
  assert.deepEqual((await field('labels',2)).value,['Priority','Temperature']);
  if(savedChecklistSamples) copyFileSync(join(project,choices),join(savedChecklistSamples,'pdf-17-native-choice-controls-reopened.pdf'));
}

export async function checkPdfFormActionSignatureDesktop(context) {
  const {call,evaluate,hit,mouseClick,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}=context;
  const {key,mouse}=inputEvents(call);
  const {status,preview,field,fill,edit}=formPanel(context);
  await resize(1540,1020);
  await openOffice(resetSource,canvas(1));
  const before=readFileSync(join(project,resetSource));
  await edit();
  await fill();
  const action='.pdf-stage[data-page="1"] button[data-pdf-form-action]';
  await until(()=>evaluate(ui(action)+'?.getAttribute("aria-label").startsWith("重置表单")'),'expose the authored reset pushbutton on the native paper');
  const actionWidget=(await field('ClearCode')).widgets[0];
  const beforeValues=(await preview()).formFields.filter(item=>item.type==='Tx').map(item=>item.value);
  assert.deepEqual(beforeValues,['ORIGINAL-CODE','RESERVED-CODE']);
  const fillBounds=await evaluate(ui(action)+'.getBoundingClientRect().toJSON()');
  assert.ok(fillBounds.width>0 && fillBounds.height>0);
  await mouseClick(action);
  await until(async()=> (await field('Intake.Code')).value==='ORIGINAL-DEFAULT','execute only the fields named by the authored ResetForm action');
  assert.equal((await field('Intake (2).Code')).value,'RESERVED-CODE');
  await hit('switch to design before inspecting the same pushbutton',ribbon('设计字段'));
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="form" && !'+ui(action)+'?.getClientRects().length'),'remove the fill action hit surface in form design');
  const bounds=await until(()=>evaluate(ui(canvas(1))+'?.getBoundingClientRect().toJSON()'),'fit the real pushbutton under the active design surface');
  const paper=(await preview()).pages[0];
  const [x,y,r,t]=actionWidget.rect;
  const at={x:bounds.left+bounds.width*(x+r)/2/paper.width,y:bounds.top+bounds.height*(1-(y+t)/2/paper.height)};
  await mouse('mousePressed',at);await mouse('mouseReleased',at);
  await until(()=>evaluate(`${ui('.pdf-selected-annotation[data-pdf-widget]')}?.dataset.annotationId===${JSON.stringify(actionWidget.id)}`),
    'select the unchanged authored pushbutton as a widget in design mode');
  await hit('inspect the configured action scope',ribbon('配置表单动作')+':enabled');
  await until(()=>evaluate(`Array.from(document.querySelectorAll('.menu [role=menuitem]')).some(row=>row.textContent.includes('ClearCode'))`),
    'show the editable native action declaration in the workbench');
  await key('Escape','Escape',27);
  await hit('undo the native reset action','.office-quick-actions '+button('撤销')+':enabled');
  await until(async()=> (await field('Intake.Code')).value==='ORIGINAL-CODE','restore the original authored field value on undo');
  await hit('redo the native reset action','.office-quick-actions '+button('重做')+':enabled');
  await until(async()=> (await field('Intake.Code')).value==='ORIGINAL-DEFAULT','restore the authored default on redo');
  assert.equal((await field('Intake (2).Code')).value,'RESERVED-CODE');
  assert.equal((await status()).cursor,1);
  assert.deepEqual(readFileSync(join(project,resetSource)),before);
  await saveDocument();
  await reopenSavedOffice(resetSource,canvas(1));
  assert.equal((await field('Intake.Code')).value,'ORIGINAL-DEFAULT');
  assert.equal((await field('Intake (2).Code')).value,'RESERVED-CODE');
  assert.equal((await field('ClearCode')).widgets[0].action.type,'ResetForm');
  if(savedChecklistSamples) copyFileSync(join(project,resetSource),join(savedChecklistSamples,'pdf-89-native-button-action-reopened.pdf'));

  await toggleMax(false);
  await openOffice(unsigned,canvas(1));
  await edit();await fill();
  const signature='.pdf-page-signature-field';
  await until(()=>evaluate(ui(signature)+'?.getAttribute("aria-label").includes("未签署")'),'label the actual empty signature widget as unsigned');
  await mouseClick(signature);
  await until(()=>evaluate('Boolean('+ui('.pdf-signatures-dialog[open]')+')'),'open the actual digital signature report from the unsigned widget');
  await shot('pdf-unsigned-field-accessible-status');
  await hit('close the signature report','.pdf-signatures-dialog[open] button[aria-label="关闭"]');
  await toggleMax(false);
  await openOffice(signed,canvas(1));
  await until(()=>evaluate(ui('.pdf-page-widget[data-pdf-reading-signature] '+signature)+'?.getAttribute("aria-label").includes("已签署")'),
    'label the same signed field on the actual saved certification revision');
  assert.equal((await field('InstrumentCertification')).signatureStatus,'signed');
  await shot('pdf-native-signed-field-state-on-reopen');

  await toggleMax(false);
  await openOffice(restricted,canvas(1));
  const original=readFileSync(join(project,restricted));
  await edit();
  await fill();
  await until(()=>evaluate(ui(signature)+'?.getAttribute("aria-label").includes("受限")'),'show the restricted native signature status in fill mode');
  assert.equal((await field('RestrictedSignature')).signatureStatus,'restricted');
  const link=action+'[aria-label="打开链接 · Verification portal"]';
  const confirmation='.pdf-link-confirmation[role=dialog]';
  const accept=confirmation+' '+button('打开外部链接');
  const destination='https://example.invalid/mokrew/form-action';
  await evaluate(`(() => {
    const original=window.open;
    window.pdfFormOpenTargets=[];
    window.open=(...target)=>{window.pdfFormOpenTargets.push(target);return null};
    window.pdfRestoreFormOpen=()=>{window.open=original;delete navigator.onLine};
    window.pdfFormOnline=false;
    Object.defineProperty(navigator,'onLine',{configurable:true,get:()=>window.pdfFormOnline});
  })()`);
  try {
    assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(action)}).length`),1);
    assert.equal((await field('BlockedExternalTarget')).widgets[0].action.uri,'file:///mokrew-form-check.pdf');
    assert.equal(await evaluate(`(()=>{
      const target=${ui(link)},r=target.getBoundingClientRect();
      return target.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
    })()`),true,'the transparent signature overlay must not cover an adjacent link');
    await shot('pdf-form-action-and-signature-hit-targets');
    await mouseClick(link);
    await until(()=>evaluate(`${ui(confirmation+' .pdf-link-address')}?.textContent===${JSON.stringify(destination)}
      && ${ui(accept)}?.disabled && ${ui(confirmation+' [role=status]')}?.textContent.includes('离线')`),
    'offer the authored button URL in the same permission flow and disable opening offline');
    assert.deepEqual(await evaluate('window.pdfFormOpenTargets'),[]);
    await shot('pdf-restricted-signature-and-offline-form-action');
    await evaluate('window.pdfFormOnline=true;window.dispatchEvent(new Event("online"))');
    await until(()=>evaluate(ui(accept)+'?.disabled===false'),'enable the same exact form destination after coming online');
    await mouseClick(confirmation+' '+button('取消'));
    await until(()=>evaluate(`!${ui(confirmation)} && document.activeElement===${ui(link)}`),'restore focus to the actual button after cancellation');
    assert.deepEqual(await evaluate('window.pdfFormOpenTargets'),[]);
    await mouseClick(link);
    await mouseClick(accept+':enabled');
    await until(()=>evaluate('window.pdfFormOpenTargets.length===1'),'deliver the one authorized form URL to the external window handler');
    assert.deepEqual(await evaluate('window.pdfFormOpenTargets'),[[destination,'_blank','noopener,noreferrer']]);
  } finally {
    await evaluate('window.pdfRestoreFormOpen()');
  }
  assert.equal((await status()).dirty,false);
  assert.deepEqual(readFileSync(join(project,restricted)),original);
}

export async function checkPdfSignaturePlacementDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,
  project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const {key,mouse}=inputEvents(call);
  const apply='.pdf-signature-placement-actions '+button('应用签名外观');
  const draft='.pdf-image-transform[data-pdf-placement-preview]';
  const confirm=button('在页上预览');
  const dialog='.pdf-signature-appearance[open]';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const preview=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const click=async point=>{await mouse('mousePressed',point);await mouse('mouseReleased',point)};
  const at=(selector,u=.5,v=.5)=>until(()=>evaluate(`(() => {
    const e=${ui(selector)},b=e?.getBoundingClientRect();if(!b?.width)return;
    const x=b.left+b.width*${u},y=b.top+b.height*${v};return e.contains(document.elementFromPoint(x,y)) && {x,y};
  })()`),'reach the actual PDF appearance control '+selector);
  const menu=async mode=>{
    await hit('show signature appearance tools',tab);
    const entry=ribbon('在页上放置签名外观')+':enabled';
    await hit('open appearance placement',entry);
    // The page-ready callback may refresh the ribbon on the next animation frame.
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    await shot('pdf-signature-appearance-source-menu');
    // Compact groups temporarily mount the button in a separate popup.
    // Once the menu takes over, that clone has been removed.
    const expanded=await evaluate(`(()=>{
      const b=${ui(entry)},r=b?.getBoundingClientRect();
      const visible=r?.width&&!b.closest('[inert],[hidden]');
      return visible && b.getAttribute('aria-expanded')==='true' ||
        !visible && ['手写签名外观','输入签名外观','导入签名外观'].every(label=>
          document.querySelector('[role=menuitem][aria-label="'+label+'"]')?.offsetWidth>0);
    })()`);
    assert.equal(expanded,true,mode);
    await hit(mode,'[role=menuitem][aria-label='+JSON.stringify(mode)+']:enabled');
  };
  const place=async()=>{
    await until(()=>evaluate('Boolean('+ui('.pdf-document[data-pdf-drawing="image-point"]')+')'),'arm the editable appearance on the physical sheet');
    await click(await at(stage(1),.31,.60));
    await until(()=>evaluate(`Boolean(${ui(apply)}&&${ui(draft+' image')})`),'display the staged appearance with native page handles');
  };
  await resize(1590,1050);
  await openOffice(unsigned,canvas(1));
  const original=readFileSync(join(project,unsigned));
  await hit('fit the actual signature source',button('适应整页'));
  await hit('edit only the test copy','button.document-mode[aria-label="编辑"]');
  const before=await preview();
  await menu('手写签名外观');
  const draw=await at(dialog+' canvas',.23,.5);
  await mouse('mousePressed',draw);
  await mouse('mouseMoved',{x:draw.x+25,y:draw.y-12});
  await mouse('mouseMoved',{x:draw.x+75,y:draw.y+8});
  await mouse('mouseReleased',{x:draw.x+75,y:draw.y+8});
  await hit('finish the actual handwritten appearance',dialog+' '+confirm+':enabled');
  await place();
  await mouseClick('.pdf-signature-placement-actions '+button('取消签名外观'));
  assert.equal((await status()).cursor,0);
  await menu('导入签名外观');
  const imageRow='.path-picker[open] .path-picker-row[data-path='+JSON.stringify(join(project,image))+']';
  await hit('choose the visible signature image from the fixture folder',imageRow);
  await hit('confirm the actual local signature image','.path-picker[open] button[aria-label="确认"]:enabled');
  await place();
  await key('Escape','Escape',27);
  await until(()=>evaluate('!'+ui(draft)),'cancel the imported draft on the paper');
  assert.equal((await status()).cursor,0);
  await menu('输入签名外观');
  await until(()=>evaluate('document.activeElement==='+ui(dialog+' input')),'focus the text for a typed signature appearance');
  await call('Input.insertText',{text:'Avery Test'});
  await hit('preview the typed appearance',dialog+' '+confirm+':enabled');
  await place();
  const grip=await at(draft+' [data-pdf-image-corner="1,0.5"]');
  const output='.pdf-signature-placement-actions output';
  const size=await evaluate(ui(output)+'.value');
  await mouse('mousePressed',grip);
  await mouse('mouseMoved',{x:grip.x+36,y:grip.y});
  await mouse('mouseReleased',{x:grip.x+36,y:grip.y});
  await until(()=>evaluate(ui(output)+'?.value!=='+JSON.stringify(size)),'size the appearance with a real page handle before a transaction');
  const rotation=await at(draft+' '+button('旋转签名外观'));
  const center=await at(draft+' .pdf-signature-placement-body');
  const turned={x:center.x+center.y-rotation.y,y:center.y+rotation.x-center.x};
  await mouse('mousePressed',rotation);
  await mouse('mouseMoved',turned,8);
  await mouse('mouseReleased',turned,8);
  await until(()=>evaluate(`${ui(output)}?.value.match(/· (90|270)°$/)`),'rotate the image through a quarter turn in the staged display');
  await shot('pdf-typed-signature-appearance-size-and-rotation-draft');
  assert.equal((await status()).cursor,0);
  await mouseClick(apply);
  const written=await until(async()=>{
    const page=(await preview()).pages[0];
    return page.images.length===before.pages[0].images.length+1 && page.images.at(-1);
  },'add exactly one appearance image to the actual PDF page');
  assert.ok([90,270].includes(written.editablePlacement.rotation));
  assert.deepEqual((await preview()).formFields.map(field=>field.signatureStatus),before.formFields.map(field=>field.signatureStatus));
  await hit('undo the applied appearance','.office-quick-actions '+button('撤销')+':enabled');
  await until(async()=> (await preview()).pages[0].images.length===before.pages[0].images.length,'undo only the placed appearance');
  await hit('redo the rotation and dimensions in one transaction','.office-quick-actions '+button('重做')+':enabled');
  await until(async()=> (await preview()).pages[0].images.length===before.pages[0].images.length+1,'restore the same artwork');
  assert.deepEqual(readFileSync(join(project,unsigned)),original);
  await saveDocument();
  await reopenSavedOffice(unsigned,canvas(1));
  assert.deepEqual((await preview()).pages[0].images.at(-1).transform,written.transform);
  assert.ok((await preview()).formFields.every(field=>field.signatureStatus==='unsigned'));
  if(savedChecklistSamples) copyFileSync(join(project,unsigned),join(savedChecklistSamples,'pdf-30-signature-appearance-with-rotation-reopened.pdf'));
  await shot('pdf-signature-placement-reopened');
}

const calculatedFile='pdf-73-saved-calculated-fields.pdf';
export const pdfFormRuleFixtures=[calculatedFile];
export async function checkPdfFormRuleDesktop(ctx) {
  const {openOffice,reopenSavedOffice,resize,project,hit,valueOf,shot,waitForForm,until,
    activeDocument,host,evaluate,ui,saveDocument,savedChecklistSamples}=ctx;
  const path=join(project,calculatedFile),original=readFileSync(path);
  const current=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const fields=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.formFields;
  const target=async()=>(await fields()).find(f=>f.name==='cachedTotal');
  const field=label=>'.form-popover [aria-label="'+label+'"]';
  const product={operation:'PRD',names:['quantity','rate']};
  await resize(1460,980);
  await openOffice(calculatedFile,canvas(1));
  await hit('edit the test copy','button.document-mode[aria-label="编辑"]');
  await hit('select the form tools',tab);
  await hit('configure a calculation rule',ribbon('配置表单动作')+':enabled');
  await hit('choose the stored total','[role=menuitem][aria-label="计算 · cachedTotal"]');
  await until(()=>evaluate('!!'+ui(field('计算方式'))),'show the calculation form');
  await valueOf(field('计算方式'),'PRD');
  await valueOf(field('来源字段名（每行一个）'),'quantity\nrate');
  await shot('pdf-calculate-quantity-times-rate');
  await hit('apply the declared rule','.form-popover button[type=submit]');
  await waitForForm();
  const verify=async()=>{
    const f=await target();
    assert.equal(f.calculation.status,'local');
    assert.deepEqual(f.calculation.rule,product);
  };
  await until(async()=> (await current()).cursor===1,'save the rule in a single AST change');
  await verify();
  await hit('undo the rule change','.office-quick-actions '+button('撤销')+':enabled');
  await until(async()=> (await current()).cursor===0,'restore the original action');
  assert.equal((await target()).calculation.status,'unsupported');
  await hit('redo the rule change','.office-quick-actions '+button('重做')+':enabled');
  await until(async()=> (await current()).cursor===1,'put the declaration back');
  await verify();
  assert.deepEqual(readFileSync(path),original);
  await saveDocument();
  await reopenSavedOffice(calculatedFile,canvas(1));
  await verify();
  assert.equal((await current()).dirty,false);
  await shot('pdf-calculate-declaration-reopened');
  copyFileSync(path,join(savedChecklistSamples,'calculated-total.pdf'));
}
