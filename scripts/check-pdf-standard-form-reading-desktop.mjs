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
import {writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-archival-pdf-ua-1-ae61f2f378e54.pdf';
export const pdfTaggedFormFiles=[file];

export async function checkPdfTaggedFormDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples:dir,shot,ui,until}) {
  const input=readFileSync(join(project,file));
  const page='.pdf-stage[data-page="1"] canvas.pdf-page';
  const field=label=>'.pdf-page-widget [aria-label='+JSON.stringify(label)+']';
  const preview=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const states=[];
  const values=async()=>(await preview()).formFields.map(x=>x.value);
  const tab=async(back=false)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',
      {type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9,modifiers:back?8:0});
  };
  const enter=async text=>{
    for(const key of text) {
      const code='Key'+key.toUpperCase(),windowsVirtualKeyCode=key.toUpperCase().charCodeAt(0);
      for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',
        {type,key,code,windowsVirtualKeyCode,...(type==='keyDown'?{text:key}:{})});
    }
  };
  const focus=async(name,value)=>{
    await until(()=>evaluate(`(() => {const e=${ui(field(name))};return e===document.activeElement && e.value===${JSON.stringify(value)}})()`),
      'move to '+name+' with current value '+value);
    const state=await until(async()=>{
      const {nodes}=await call('Accessibility.getFullAXTree');
      return nodes.find(node=>node.role?.value==='textbox' && node.name?.value===name && (node.value?.value??'')===value &&
        node.properties?.some(p=>p.name==='focused' && p.value.value));
    },'actual accessibility text box with current focus and value');
    states.push(state);
  };
  const start=async()=>{
    await hit('fit the form to its physical page','button[aria-label="适应整页"]');
    await hit('change to editing','button.document-mode[aria-label="编辑"]');
    await hit('open the forms tab','.document-ribbon [role=tab][aria-label="填写并签名"]');
    await hit('start filling fields','.document-ribbon button[aria-label="填写字段"]:enabled');
    await until(()=>evaluate('Boolean('+ui(field('first_name'))+')'),'mount the first tagged text field');
    await mouseClick(field('first_name'));
  };
  const wait=async wanted=>until(async()=>JSON.stringify(await values())===JSON.stringify(wanted),'updated field values '+wanted);
  await resize(1480,940);
  await call('Accessibility.enable');
  await openOffice(file,page);
  const {formFields,annotationTabOrders}=await preview();
  const map=new Map(formFields.flatMap(f=>f.widgets.map(w=>[w.id,f.alternateName])));
  const order=annotationTabOrders[0];
  assert.deepEqual(order.entries.map(e=>map.get(e.id)),['first_name','second_name']);
  await start();
  await focus('first_name','');
  await enter('Sara');
  await focus('first_name','Sara');
  await tab();
  await focus('second_name','');
  await enter('Ivy');
  await focus('second_name','Ivy');
  await tab(true);
  await focus('first_name','Sara');
  await wait(['Sara','Ivy']);
  await shot('ua-form-traversal');
  for(const [title,wanted] of [['撤销',['Sara','']],['撤销',['','']],['重做',['Sara','']],['重做',['Sara','Ivy']]]) {
    await hit('apply '+title+' to the real form','.office-quick-actions button[aria-label='+JSON.stringify(title)+']:enabled');
    await wait(wanted);
  }
  assert.deepEqual(readFileSync(join(project,file)),input);
  await saveDocument();
  const data=readFileSync(join(project,file));
  assert.deepEqual(data.subarray(0,input.length),input);
  assert.ok(data.length>input.length);
  writeFileSync(join(dir,'ua-typed.pdf'),data);
  await reopenSavedOffice(file,page);
  await wait(['Sara','Ivy']);
  await start();
  await focus('first_name','Sara');
  await tab();
  await focus('second_name','Ivy');
  await shot('ua-form-reopened');
  writeFileSync(join(dir,'ua-form.json'),JSON.stringify({file,order,states},null,2));
}
