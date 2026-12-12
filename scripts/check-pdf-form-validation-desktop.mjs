import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-ui-form-date-calculation-20261210.pdf';
export const pdfFormValidationFixtures=[fixture];
const calculations='pdf-ui-standard-form-calculations-20261210.pdf';
const cached='pdf-73-saved-calculated-fields.pdf';
export const pdfFormCalculationFixtures=[calculations,cached];

export async function checkPdfFormValidationDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}) {
  const stage=page=>'.pdf-stage[data-page="'+page+'"]:not([hidden])';
  const widget=(page,label)=>stage(page)+' .pdf-page-widget [aria-label='+JSON.stringify(label)+']';
  const canvas=stage(1)+' canvas.pdf-page';
  const dispatch=widget(1,'Dispatch code');
  const nextUnits=widget(1,'Accepted units');
  const extraUnits=widget(1,'Additional units');
  const total=widget(1,'Total units');
  const choices=widget(1,'Inspection status');
  const shared=widget(2,'Dispatch code');
  const date=widget(2,'Inspection date');
  const file=join(project,fixture);
  const original=readFileSync(file);
  const projected=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const fields=async()=>Object.fromEntries((await projected()).formFields.map(field=>[field.name,field.value]));
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const matches=async expected=>{
    const values=await fields();
    return Object.entries(expected).every(([name,value])=>values[name]===value);
  };
  const focus=selector=>until(()=>evaluate(`${ui(selector)} && document.activeElement===${ui(selector)}`),'focus '+selector);
  const key=async(key,code,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  const tab=(reverse=false)=>key('Tab','Tab',9,reverse?8:0);
  async function replace(selector,text) {
    await focus(selector);
    await evaluate(`${ui(selector)}.select()`);
    if (text) await call('Input.insertText',{text});
    else await key('Backspace','Backspace',8);
  }
  const undo=()=>hit('undo the latest complete form update','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo=()=>hit('redo the latest complete form update','.office-quick-actions button[aria-label="重做"]:enabled');
  await resize(1510,975);
  await openOffice(fixture,canvas);
  await hit('fit the source page','button[aria-label="适应整页"]');
  const highlighter='.document-reading-controls button[aria-label="高亮表单域"]';
  const highlights=stage(1)+' .pdf-form-field-highlight';
  await hit('show temporary field affordances',highlighter);
  await until(()=>evaluate(`Boolean(${ui(highlighter+'[aria-pressed=true]')} && ${ui(highlights)}) && getComputedStyle(${ui(highlights)}).display==='block'`),
    'show editable widget highlights separately from the original appearance');
  await hit('hide temporary field affordances',highlighter);
  await until(()=>evaluate(`getComputedStyle(${ui(highlights)}).display==='none'`),'hide the screen-only field layer again');
  await hit('enable editing for form validation','button.document-mode[aria-label="编辑"]');
  await hit('show PDF form tools','.document-ribbon [role=tab][aria-label="填写并签名"]');
  await hit('enable the actual in-page widgets','.document-ribbon button[aria-label="填写字段"]:enabled');
  await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfTool==='fill' && Boolean(${ui(dispatch)})`),'show the in-page form controls');
  await mouseClick(dispatch);
  await focus(dispatch);
  assert.equal(await evaluate(ui(dispatch)+'.getAttribute("aria-required")'),'true');
  assert.match(await evaluate(ui(dispatch)+'.getAttribute("aria-description")'),/2/u);
  const sharedField=(await projected()).formFields.find(field=>field.name==='dispatch');
  assert.deepEqual(sharedField.widgets.map(widget=>widget.pageNumber),[1,2]);
  await replace(dispatch,'');
  await tab();
  await focus(dispatch);
  assert.equal(await evaluate(ui(dispatch)+'.getAttribute("aria-invalid")'),'true');
  assert.equal((await status()).cursor,0);
  const outside=await evaluate(`(() => {
    const box=${ui(stage(1))}.getBoundingClientRect();return{x:box.left+box.width*.18,y:box.top+box.height*.11};
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...outside,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...outside,button:'left',clickCount:1});
  await focus(dispatch);
  await shot('pdf-required-field-focused-with-invalid-draft');
  await key('Escape','Escape',27);
  assert.equal(await evaluate(ui(dispatch)+'.value'),'A42');
  await replace(dispatch,'ZYX987TOO LONG');
  assert.equal(await evaluate(ui(dispatch)+'.value'),'ZYX987');
  await tab();
  await until(()=>matches({dispatch:'ZYX987'}),'commit the bounded value once to the shared native field');
  await focus(nextUnits);

  await replace(nextUnits,'n/a');
  await tab();
  await until(()=>evaluate(`${ui(nextUnits)}?.getAttribute('aria-invalid')==='true' && ${ui(nextUnits)}?.value==='n/a'`),
    'reject a nonnumeric calculation input and keep its draft in the original widget');
  await focus(nextUnits);
  assert.equal((await status()).cursor,1);
  assert.equal((await fields()).units_total,'5');
  await shot('pdf-invalid-calculation-keeps-the-original-widget');
  await replace(nextUnits,'7');
  await tab();
  await until(()=>matches({units_a:'7',units_total:'10'}),'update the input and computed total in one native edit');
  await focus(extraUnits);
  assert.equal((await status()).cursor,2);
  assert.equal(await evaluate(ui(total)+'.disabled'),true);
  assert.equal(await evaluate(ui(total)+'.value'),'10');
  await tab();
  await focus(choices);
  assert.deepEqual(await evaluate(`Array.from(${ui(choices)}.options,option=>option.value).filter(Boolean)`),['Open','Closed']);
  await valueOf(choices,'unknown');
  await until(()=>evaluate(`${ui(choices)}?.getAttribute('aria-invalid')==='true'`),'flag a missing required selection without changing its saved value');
  assert.equal((await fields()).inspection_status,'Open');
  await valueOf(choices,'Closed');
  await until(()=>matches({inspection_status:'Closed'}),'write only a permitted native choice value');
  await focus(choices);
  await tab();
  await focus(shared);
  assert.equal(await evaluate(ui(shared)+'.value'),'ZYX987');
  await tab(true);
  await focus(choices);
  await tab();
  await focus(shared);
  await tab();
  await focus(date);
  assert.equal(await evaluate(ui(date)+'.type'),'date');
  assert.equal(await evaluate(ui(date)+'.value'),'2026-12-09');
  await valueOf(date,'2026-02-30');
  await until(()=>evaluate(`${ui(date)}?.getAttribute('aria-invalid')==='true'`),'keep a required date with a malformed entry in the focused widget');
  assert.equal((await fields()).inspection_date,'2026-12-09');
  await valueOf(date,'2026-12-11');
  await until(()=>matches({inspection_date:'2026-12-11'}),'commit the recognized date format in the actual field');
  await focus(date);
  await shot('pdf-native-date-and-shared-field');

  await hit('reset the current native form attributes','.document-ribbon button[aria-label="重置表单"]:enabled');
  const defaults={dispatch:'A42',units_a:'2',units_b:'3',units_total:'5',inspection_status:'Open',inspection_date:'2026-12-09'};
  const edits={dispatch:'ZYX987',units_a:'7',units_b:'3',units_total:'10',inspection_status:'Closed',inspection_date:'2026-12-11'};
  await until(()=>matches(defaults),'reset shared text, date and the calculation in a single document transaction');
  await until(()=>evaluate(`${ui(date)}?.value==='2026-12-09' && ${ui(shared)}?.value==='A42'`),'redraw the reset values on the actual second page');
  await undo();
  await until(()=>matches(edits),'undo the entire native reset');
  await redo();
  await until(()=>matches(defaults),'redo the entire native reset');
  await undo();
  await until(()=>matches(edits),'recover the edited revision to save it');
  assert.deepEqual(readFileSync(file),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'pdf-date-shared-calculation-reopened.pdf'));
  await reopenSavedOffice(fixture,'canvas.pdf-page');
  assert.ok(await matches(edits));
  assert.equal((await projected()).formFields.find(field=>field.name==='dispatch').widgets.length,2);
  await shot('pdf-validated-shared-and-calculated-fields-reopened');
  console.log('Verified required validation and focus, MaxLen, shared page fields, native date, safe calculation, reset, undo/redo and reopened PDF.');
}

export async function checkPdfFormCalculationsDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const field=label=>'.pdf-stage[data-page="1"] .pdf-page-widget input[aria-label='+JSON.stringify(label)+']';
  const values=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    return Object.fromEntries(content.formFields.filter(item=>item.terminal).map(item=>[item.name,item.value]));
  };
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:enabled');
  const status=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  async function open(filename) {
    await openOffice(filename,canvas);
    await hit('fit the actual form','button[aria-label="适应整页"]');
    const control='button.document-mode[aria-label="编辑"]:not([aria-busy])';
    if(await evaluate('Boolean('+ui(control)+')')) await hit('enter form editing',control);
    await hit('show form filling','.document-ribbon [role=tab][aria-label="填写并签名"]');
    await hit('enable in-page inputs','.document-ribbon button[aria-label="填写字段"]:enabled');
    await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfTool==='fill'`),'mount the real fillable page');
  }
  async function replace(label,text) {
    const control=field(label);
    await until(()=>evaluate('Boolean('+ui(control)+')'),'mount the field '+label);
    await mouseClick(control);
    await until(()=>evaluate('document.activeElement==='+ui(control)),'focus the field '+label);
    await evaluate(ui(control)+'.select()');
    await call('Input.insertText',{text});
    assert.equal(await evaluate(ui(control)+'.value'),text);
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9});
  }
  async function matches(expected,description) {
    await until(async()=>{
      const actual=await values();
      return Object.entries(expected).every(([name,value])=>actual[name]===value);
    },description);
  }

  await resize(1520,970);
  await open(calculations);
  const initial={a:'2.5',b:'-4',SUM:'-1.5',AVG:'-0.75',PRD:'-10',MIN:'-4',MAX:'2.5'};
  const changed={a:'6',b:'-4',SUM:'2',AVG:'1',PRD:'-24',MIN:'-4',MAX:'6'};
  await matches(initial,'read the original calculated fields');
  await replace('Input A','6');
  await matches(changed,'write all five standard operations from one confirmed change');
  assert.equal(await status(),1);
  const outputFields=[['SUM','Sum result'],['AVG','Average result'],['PRD','Product result'],['MIN','Minimum result'],['MAX','Maximum result']];
  for(const [output,name] of outputFields) {
    const control=field(name);
    await until(()=>evaluate(`${ui(control)}?.disabled===true && ${ui(control)}.value===${JSON.stringify(changed[output])}`),
      'show the current calculated value in '+name);
  }
  await shot('pdf-five-standard-calculations-updated-together');
  await history('撤销');
  await matches(initial,'undo the input and derived values together');
  await history('重做');
  await matches(changed,'redo the input and all five values together');
  await until(()=>evaluate(ui(field('Input A'))+'?.value==="6" && '+ui(field('Sum result'))+'?.value==="2"'),
    'wait for the revised widget appearances before issuing reset');
  await hit('reset the inputs and their calculations','.document-ribbon button[aria-label="重置表单"]:enabled');
  await matches(initial,'reset the inputs and all derived values');
  await history('撤销');
  await matches(changed,'undo the actual reset');
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,calculations),join(savedChecklistSamples,'pdf-five-standard-calculations-saved.pdf'));
  await reopenSavedOffice(calculations,canvas);
  await matches(changed,'reopen the actual five calculated native fields');

  await toggleMax(false);
  await open(cached);
  await matches({quantity:'3',rate:'7.25',cachedTotal:'18.30'},'keep the cached total from the source file');
  await replace('quantity','9');
  await matches({quantity:'9',rate:'7.25',cachedTotal:'18.30'},'editing the quantity preserves the cached result of an unsupported script');
  assert.equal(await status(),1);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,cached),join(savedChecklistSamples,'pdf-73-unsupported-calculation-cached-saved.pdf'));
  await reopenSavedOffice(cached,canvas);
  await matches({quantity:'9',rate:'7.25',cachedTotal:'18.30'},'reopen the cached result and the independent input value');
  await shot('pdf-nonstandard-calculation-preserves-cached-value');
}
