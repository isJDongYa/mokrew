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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-ui-form-date-calculation-20261210.pdf';
export const pdfFieldGroupFixtures=[fixture];
const orderFixture='pdf-15-widget-tab-order.pdf';
export const pdfFormTabOrderFixtures=[orderFixture];

export async function checkPdfFormTabOrderDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const original=readFileSync(join(project,orderFixture));
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const command=title=>'.document-ribbon button[aria-label='+JSON.stringify(title)+']:enabled';
  const widget=name=>'.pdf-page-widget input[aria-label='+JSON.stringify(name)+']';
  const contents=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const snapshot=async()=>{
    const content=await contents();
    const names=new Map(content.formFields.flatMap(field=>field.widgets.map(widget=>[widget.id,field.name])));
    return content.annotationTabOrders.map(order=>({page:order.pageNumber,declared:order.declaredMode,mode:order.mode,
      widgets:order.entries.map(entry=>names.get(entry.id)).filter(Boolean)}));
  };
  const tab=async(reverse=false)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9,modifiers:reverse?8:0});
  };
  const focused=name=>until(()=>evaluate(`(()=>{
    const field=${ui(widget(name))},area=${ui('.pdf-document')}.getBoundingClientRect();
    const b=field?.getBoundingClientRect();
    return field===document.activeElement && b.top>=area.top-1 && b.bottom<=area.bottom+1 &&
      b.left>=area.left-1 && b.right<=area.right+1;
  })()`),'focus the fully visible '+name+' widget for the custom order');
  async function form() {
    await hit('show current PDF AcroForm tools','.document-ribbon [role=tab][aria-label="填写并签名"]');
    await hit('prepare native widget filling',command('填写字段'));
  }
  await resize(1470,940);
  await openOffice(orderFixture,canvas);
  await hit('fit the first real form sheet','button[aria-label="适应整页"]');
  await hit('enter native PDF field design','button.document-mode[aria-label="编辑"]');
  await form();
  const originalOrder=await snapshot();
  await hit('set the current form’s custom order',command('自定义字段顺序'));
  for(const [name,index] of Object.entries({p1_a:2,p1_b:4,p1_c:1,p1_d:3})) {
    await valueOf('.form-popover input[aria-label='+JSON.stringify(name)+']',String(index));
  }
  await hit('write the chosen widget order','.form-popover button[type=submit]:enabled');
  await waitForForm();
  const order=await until(async()=>{const found=await snapshot();return found[0]?.widgets[0]==='p1_c' && found},
    'observe the written order in the fresh document');
  assert.deepEqual(order[0].widgets,['p1_c','p1_a','p1_d','p1_b']);
  // Page one requests /W, promoting the 1.3 catalog to 2.0. Other
  // declarations stay identical and now determine the effective traversal.
  const expected=(page,declared,mode,letters)=>({page,declared,mode,
    widgets:[...letters].map(letter=>'p'+page+'_'+letter)});
  const modes=['W','R','C','S'];
  assert.deepEqual(originalOrder.slice(1),modes.map((mode,i)=>expected(i+2,mode,'A','dbca')));
  assert.deepEqual(order.slice(1),modes.map((mode,i)=>expected(i+2,mode,mode,['dbca','abcd','acbd','bdac'][i])));
  assert.deepEqual(order[0],expected(1,'W','W','cadb'));
  await hit('undo the custom field order','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>JSON.stringify(await snapshot())===JSON.stringify(originalOrder),'original field order');
  await hit('redo the custom field order','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>JSON.stringify(await snapshot())===JSON.stringify(order),'reapply custom field order');
  await form();
  const next=order.find(item=>item.page>1 && item.widgets.length);
  assert.ok(next);
  async function walk() {
    await until(()=>evaluate('Boolean('+ui(widget('p1_c'))+')'),'mount the reopened page’s editable form control');
    await mouseClick(widget('p1_c'));
    await focused('p1_c').catch(async e=>{
      console.log('tab focus',await evaluate('[document.activeElement.outerHTML.slice(0,132),'+ui(widget('p1_c'))+'?.getBoundingClientRect(),'+ui('.pdf-document')+'.getBoundingClientRect()]'));
      await shot('pdf-L116-focus'); throw e;
    });
    for(const name of [...order[0].widgets.slice(1),next.widgets[0]]) { await tab();await focused(name) }
    assert.match(await evaluate(ui('.pdf-page-status')+'?.textContent'),new RegExp('^'+next.page+' /'));
    await shot('pdf-custom-widget-order-tab-reaches-next-page');
    await tab(true);await focused('p1_b');
  }
  await walk();
  assert.deepEqual(readFileSync(join(project,orderFixture)),original);
  await saveDocument();
  const saved=readFileSync(join(project,orderFixture));
  assert.match(saved.subarray(original.length).toString('latin1'),/\/Tabs\s*\/W/u);
  if(savedChecklistSamples) copyFileSync(join(project,orderFixture),join(savedChecklistSamples,'pdf-custom-tab-order-and-cross-page-fields.pdf'));
  await reopenSavedOffice(orderFixture,canvas);
  assert.deepEqual(await snapshot(),order);
  await hit('return to editing the saved form','button.document-mode[aria-label="编辑"]');
  await form();
  await walk();
}

export async function checkPdfFieldGroupDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const stage=page=>'.pdf-stage[data-page="'+page+'"]:not([hidden])';
  const canvas=page=>stage(page)+' canvas.pdf-page';
  const source=join(project,fixture);
  const original=readFileSync(source);
  const entry=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']:enabled';
  const control=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:enabled';
  const history=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const fields=async()=>Object.fromEntries((await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.formFields
    .map(field=>[field.name,field]));
  const key=async(key,code,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  };
  const waitGroup=(count)=>until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent.includes('+JSON.stringify(count+' 个字段')+')'
    +' && document.querySelectorAll('+JSON.stringify(stage(1)+' .pdf-group-widget')+').length==='+String(count-1)),
    'show the primary and '+(count-1)+' independently outlined PDF widgets');
  const rightX=field=>field.widgets[0].rect[0];
  const bottomY=field=>field.widgets[0].rect[1];
  async function at(x,y) {
    return until(()=>evaluate('(() => {const p='+ui(stage(1))+';if(!p?.querySelector("canvas"))return;'
      +'const b=p.getBoundingClientRect(),x=b.left+b.width*'+x+'/520,y=b.top+b.height*(1-'+y+'/380);'
      +'return p.contains(document.elementFromPoint(x,y)) && {x,y};})()'),'reach the native widget on the PDF page');
  }
  const mouse=(type,point,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1,modifiers});
  async function clickWidget(field,extend=false) {
    const [l,b,r,t]=field.widgets[0].rect;
    const point=await at((l+r)/2,(b+t)/2);
    await mouse('mousePressed',point,extend?4:0);
    await mouse('mouseReleased',point,extend?4:0);
  }
  async function formTab() {
    await hit('open the PDF form workbench','.document-ribbon [role=tab][aria-label="填写并签名"]');
    await hit('enter PDF widget design',control('设计字段'));
  }
  const submit=async()=>{
    await hit('apply the current PDF field design','.form-popover button[type=submit]:enabled');
    await waitForForm();
  };
  const move=async()=>{
    await hit('open native widget geometry',control('调整字段尺寸'));
    await hit('choose the accepted units field',entry('units_a'));
    await valueOf('.form-popover input[aria-label="左位置（pt）"]','218');
    await valueOf('.form-popover input[aria-label="下位置（pt）"]','216');
    await submit();
    await until(async()=>rightX((await fields()).units_a)===218,'stagger the first comparison widget in page coordinates');
  };
  const align=async label=>{
    await hit('open the selected field layout menu',control('对齐或分布字段'));
    await hit(label,entry(label));
  };
  const undo=()=>hit('undo the PDF field design transaction','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo=()=>hit('redo the PDF field design transaction','.office-quick-actions button[aria-label="重做"]:enabled');
  await resize(1700,1090);
  await openOffice(fixture,canvas(1));
  await hit('fit the real two-page form','button[aria-label="适应整页"]');
  await hit('enable editing','button.document-mode[aria-label="编辑"]');
  await formTab();
  const initial=await fields();
  await move();
  const staggered=await fields();
  await clickWidget(staggered.units_a);
  const [left,bottom,right,top]=staggered.units_a.widgets[0].rect;
  const start=await at((left+right)/2,(bottom+top)/2);
  const edge=rightX(staggered.units_b);
  const near=await at((left+right)/2+edge-left+2,(bottom+top)/2-9);
  const guides=stage(1)+' .pdf-alignment-guides';
  await mouse('mousePressed',start);
  await mouse('mouseMoved',near);
  await until(()=>evaluate(`(() => {
    const guide=${ui(guides)}, frame=${ui(stage(1)+' .pdf-widget-transform[data-pdf-image-dragging] polygon')};
    if (!guide || !frame) return false;
    const visible=frame.getAttribute('points').split(' ').map(point=>Number(point.split(',')[0]));
    return Math.abs(Math.min(...visible)-${edge/520*1000})<.01 && [...guide.querySelectorAll('line')].some(line=>{
      const x=Number(line.getAttribute('x1'));
      return line.getAttribute('x1')===line.getAttribute('x2') && x>=${edge/520*1000-.01} && x<=${(edge+right-left)/520*1000+.01};
    });
  })()`),'align a dragged widget with the neighbouring native field edges');
  await shot('pdf-widget-drag-snap-to-neighbour');
  await key('Escape','Escape',27);
  await mouse('mouseReleased',near);
  await until(()=>evaluate('!'+ui(guides)),'remove widget alignment on Escape');
  assert.equal(await history(),1);
  assert.deepEqual((await fields()).units_a.widgets[0].rect,staggered.units_a.widgets[0].rect);
  await clickWidget(staggered.dispatch);
  await clickWidget(staggered.units_a,true);
  await waitGroup(2);
  await until(()=>evaluate(ui('.pdf-widget-transform-label')+'?.dataset.fieldName==="units_a"'),'use the last chosen widget as the primary reference');
  await until(()=>evaluate('document.querySelector(".pdf-object-properties")?.innerText.includes("混合属性")'),'distinguish mixed settings from primary field');
  await shot('pdf-design-meta-widget-group');
  await align('以主字段左对齐');
  await until(async()=>rightX((await fields()).dispatch)===218,'align to the primary widget’s left edge');
  assert.equal(await history(),2);
  assert.deepEqual((await fields()).dispatch.widgets[1].rect,initial.dispatch.widgets[1].rect);

  const a=await at(120,324),z=await at(408,169);
  await mouse('mousePressed',a);
  await mouse('mouseMoved',z);
  await shot('pdf-field-marquee-preview');
  await mouse('mouseReleased',z);
  await waitGroup(3).catch(async error=>{
    await shot('pdf-field-marquee-after');
    throw error;
  });
  await align('垂直等距分布');
  const distributed=await until(async()=>{
    const current=await fields();
    return Math.abs(bottomY(current.units_a)-225.5)<.01 && current;
  },'distribute three chosen widgets on the physical page');
  assert.equal(bottomY(distributed.units_b),173);
  assert.equal(bottomY(distributed.dispatch),278);
  assert.equal(distributed.units_total.value,'5');
  assert.equal(distributed.dispatch.value,'A42');
  assert.equal(distributed.dispatch.defaultValue,'A42');
  assert.equal(await history(),3);
  await undo();
  await until(async()=>bottomY((await fields()).units_a)===216,'undo the layout transaction without changing the values');
  await redo();
  await until(async()=>bottomY((await fields()).units_a)===225.5,'redo the same native widget bounds');
  await shot('pdf-design-box-selected-widgets-distributed');

  await clickWidget(distributed.dispatch);
  await until(()=>evaluate('document.querySelector(".pdf-object-properties")?.innerText.includes("共享值 · 2")'),'explicit shared field scope');
  await hit('duplicate just the current shared widget as an independent field',control('复制为独立字段'));
  const name='.form-popover input[aria-label="独立字段名 · dispatch"]';
  await until(()=>evaluate(ui(name)+'?.value==="dispatch_copy"'),'show an independent, unique copy name');
  await valueOf(name,'dispatch_copy');
  await submit();
  const copied=await until(async()=> (await fields()).dispatch_copy,'write the independent native field');
  assert.equal(copied.widgets.length,1);
  assert.notEqual(copied.id,distributed.dispatch.id);
  assert.equal(copied.defaultValue,'A42');
  assert.equal(copied.value,'A42');
  await undo();
  await until(async()=> !(await fields()).dispatch_copy,'undo the independent widget creation');
  await redo();
  await until(async()=> (await fields()).dispatch_copy?.value==='A42','restore the independent widget with its value');
  await hit('fill the new independent field in the page',control('填写字段'));
  const widget=stage(1)+' .pdf-page-widget[data-pdf-widget='+JSON.stringify(copied.widgets[0].id)+'] input';
  await until(()=>evaluate('Boolean('+ui(widget)+')'),'mount the independent input from its actual native widget');
  await evaluate(ui(widget)+'.focus();'+ui(widget)+'.select()');
  await call('Input.insertText',{text:'COPY01'});
  await key('Tab','Tab',9);
  await until(async()=> (await fields()).dispatch_copy?.value==='COPY01','commit input to the new widget only');
  assert.equal((await fields()).dispatch.value,'A42');
  assert.deepEqual(readFileSync(source),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-field-layout-and-independent-copy-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas(1));
  const reopened=await fields();
  assert.equal(reopened.dispatch_copy.value,'COPY01');
  assert.equal(reopened.dispatch_copy.defaultValue,'A42');
  assert.equal(reopened.dispatch.value,'A42');
  assert.deepEqual(reopened.dispatch.widgets.map(widget=>widget.rect),distributed.dispatch.widgets.map(widget=>widget.rect));
  assert.deepEqual(reopened.units_a.widgets[0].rect,distributed.units_a.widgets[0].rect);
  await shot('pdf-independent-widget-copy-real-file-reopened');
  console.log('Verified form-design Meta and marquee selection, primary alignment, distribution, history and an independently fillable widget copy.');
}
