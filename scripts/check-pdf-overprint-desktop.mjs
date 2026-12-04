import assert from 'node:assert/strict';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { overprintFixture,width,height,points } from './pdf-overprint-fixture.mjs';

export const pdfOverprintFixtures=[overprintFixture];
export const pdfOverprintIds=['PDF-R056'];

export async function checkPdfOverprintDesktop(context) {
  const {openOffice,activeDocument,reopenSavedOffice,saveDocument,resize,host,evaluate,until,hit,valueOf,waitForForm,
    shot,passed,project,ui,savedChecklistSamples}=context;
  assert.ok(process.env.MOKREW_MUTOOL,'Provide an actual managed local mutool for this desktop test.');
  const sheet='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const dialog='.pdf-output-proof[open]';
  const paper=dialog+' .pdf-output-proof-paper img';
  const checkbox=dialog+' input[aria-label="模拟叠印"]';
  const profile=dialog+' select[aria-label="输出意图"]';
  const source=join(project,overprintFixture);
  const original=readFileSync(source);
  const coordinates=Object.values(points);
  const results=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'output-proof',
    page:1,outputIntent:'output-intent:9:0',overprint:true})).content;

  async function edit() {
    await hit('enter PDF editing','button.document-mode[aria-label="编辑"]');
    await hit('open native PDF commands','[role=tab][aria-label="编辑"]');
  }
  async function proof() {
    await hit('open selected press output profile','button[aria-label="输出意图预览"]:not(:disabled)');
    await until(()=>evaluate(`${ui(dialog+' .pdf-output-proof-paper')}?.getAttribute('aria-busy')==='false'`),'finish the initial ordinary output proof');
    assert.equal(await evaluate(`${ui(profile)}.value`),'output-intent:9:0');
    assert.ok(await evaluate(`!${ui(checkbox)}.disabled`));
    await hit('turn on genuine overprint simulation',checkbox);
    await until(()=>evaluate(`${ui(dialog+' footer')}?.textContent.includes('MuPDF 叠印模拟') && ${ui(paper)}?.complete && ${ui(paper)}?.naturalWidth>0`),
      'show the managed local ink-plate proof');
    const pixels=await evaluate(`(() => {
      const image=${ui(paper)};
      const canvas=document.createElement('canvas');
      canvas.width=image.naturalWidth; canvas.height=image.naturalHeight;
      const context=canvas.getContext('2d'); context.drawImage(image,0,0);
      return ${JSON.stringify(coordinates)}.map(([x,y])=>[...context.getImageData(Math.floor(x*canvas.width/${width}),
        Math.floor((${height}-y)*canvas.height/${height}),1,1).data]);
    })()`);
    const [cyan,green,red,yellow]=pixels;
    assert.ok(cyan[0]<45 && cyan[1]>200 && cyan[2]>220,JSON.stringify(pixels));
    assert.ok(green[0]<45 && green[1]>200 && green[2]<55,JSON.stringify(pixels));
    assert.ok(red[0]>190 && red[1]<90 && red[2]<55,JSON.stringify(pixels));
    assert.ok(yellow[0]>210 && yellow[1]>210 && yellow[2]<55,JSON.stringify(pixels));
    const result=await results();
    assert.equal(result.overprint,true);
    assert.equal(await evaluate(`${ui(paper)}.src.split(',')[1]`),result.image);
    return result.image;
  }
  const close=()=>hit('close print proof',dialog+' button[aria-label="关闭"]');

  await resize(1440,1000);
  await openOffice(overprintFixture,sheet);
  const report=await host.runtime.dispatch('environment.list',{});
  assert.ok(report.groups.find(group=>group.kind==='mutool').programs.some(program=>program.path===process.env.MOKREW_MUTOOL && program.version));
  await edit();
  const before=await proof();
  await shot('checklist-pdf-78-process-and-spot-overprint');
  await close();
  await hit('open native PDF text insertion','button[aria-label="添加文字"]:not(:disabled)');
  await valueOf('.form-popover input[aria-label="文字"]','Current native output proof');
  await valueOf('.form-popover input[aria-label="字号"]','5');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  const pending=await proof();
  assert.notEqual(pending,before);
  await close();
  await saveDocument();
  const saved=readFileSync(source);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-78-overprint-desktop-saved-reopened.pdf'),saved);
  }
  await reopenSavedOffice(overprintFixture,sheet);
  await edit();
  assert.equal(await proof(),pending);
  await shot('checklist-pdf-78-process-and-spot-overprint-reopened');
  await close();
  passed(...pdfOverprintIds);
}
