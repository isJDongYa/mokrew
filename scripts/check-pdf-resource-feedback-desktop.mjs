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
import { benchTab, draftFinalizeFixtures, hash, offlineScanFixtures, prepare, press, profile } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {chmodSync,copyFileSync,mkdirSync,readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {key,historyStep,gesture,openText,exposePdfRibbonCommand as expose} from './check-pdf-local-desktop.mjs';
import {action,owner,page,reader,stage} from './check-pdf-core-metrics-desktop.mjs';
export {draftFinalizeFixtures,offlineScanFixtures};
const A='pdf-ui-visual-native-backgrounds-20261210.pdf';
const B='VIP - Premium.pdf';
export const membershipWords=[[A,B]];

async function recognition(ctx,compact){
  const {ui,evaluate,until,hit,openOffice,resize,activeDocument,project,valueOf}=ctx;
  const name=offlineScanFixtures[0],path=join(project,name),original=hash(readFileSync(path));
  const {record,checkSize}=profile(ctx,compact);
  await resize(1460,980);await owner(ctx);await openOffice(name,page(1));
  await hit('fit image-only page',reader+' '+action('适应整页'));
  await hit('edit scan','button.document-mode[aria-label="编辑"]');
  await checkSize();
  const status=async()=>ctx.host.runtime.dispatch('document.status',{id:await activeDocument()});
  const before=await status();
  await record('resources-before');
  await benchTab(ctx,'工具');
  await press(ctx,await expose(ctx,'扫描识别'));
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  const panel='.pdf-ocr-panel ',language=panel+'select[aria-label="识别语言"]';
  const option=panel+'[aria-label="识别语言代码"]',range=panel+'[aria-label="页码范围"]';
  const start=panel+action('识别当前页')+':enabled';
  await until(()=>evaluate('!!'+ui(language+' option[value="manual"]')),'manual language support');
  const supported=await evaluate('Array.from('+ui(language)+'.options,n=>n.value)');
  assert.ok(supported.includes('en-US'));
  const missing=['zu-ZA','ga-IE','sm-WS','ti-ET','to-TO'].find(id=>!supported.includes(id));
  assert.ok(missing);
  await valueOf(language,'manual');
  await valueOf(option,missing);
  await valueOf(range,'1–1');
  await press(ctx,start);
  const message=await until(()=>evaluate(ui(panel.trim())+'.innerText.includes("本机识别服务没有提供语言") && '+ui(panel.trim())+'.innerText'),'identify missing local OCR language');
  assert.ok(message.includes(missing)&&message.includes('自动检测'));
  assert.equal(await evaluate(ui(option)+'.value'),missing);
  assert.equal(await evaluate(ui(range)+'.value'),'1–1');
  await record('language-unavailable',undefined,{supported,missing,message});
  await valueOf(option,'en-US');
  await press(ctx,start);
  const first=panel+'[data-ocr-page="1"][data-ocr-status="done"] textarea';
  await until(()=>evaluate('!!'+ui(first)),'local recognition after correcting the code');
  const text=await evaluate(ui(first)+'.value');
  assert.ok(text);
  await valueOf(option,missing);
  await press(ctx,start);
  assert.equal(await evaluate(ui(first)+'.value'),text);
  await record('ocr-preserved',undefined,{text,missing});
  await press(ctx,'.office-properties .office-side-title '+action('关闭窗格'));
  assert.equal(hash(readFileSync(path)),original);
  assert.deepEqual(await status(),before);
  await record('language-closed');
}
export const ocrWide=ctx=>recognition(ctx,false);
export const ocrCompact=ctx=>recognition(ctx,true);

export const native=[A];
async function dependencies(ctx,compact){
  const {ui,evaluate,until,call,project,valueOf,savedChecklistSamples}=ctx;
  const {record,status,source,path}=await prepare(ctx,compact,A);
  const before=await status();
  await record('font-before');
  const run=await until(()=>evaluate(`(()=>{
    const n=Array.from(document.querySelectorAll('[data-office-pdf-text]')).find(s=>s.textContent.startsWith('BOLD'));
    if(!n)return;
    const r=n.getBoundingClientRect();
    return {x:r.left+r.width*.25,y:r.top+r.height*.5};
  })()`),'known four-letter native run');
  await gesture(ctx,run);
  await until(()=>evaluate('!!'+ui('.document-ribbon '+action('选择字体')+':enabled')),'font picker available');
  await press(ctx,await expose(ctx,'选择字体'));
  const box='.pdf-text-style-menu input[role=combobox]';
  await until(()=>evaluate('document.activeElement==='+ui(box)),'font query focus');
  const requested='Uninstalled Local Face 2031';
  await call('Input.insertText',{text:requested});
  await key(ctx,'Enter',13);
  const error=await until(()=>evaluate(ui('.pdf-text-style-feedback')+'?.textContent'),'unavailable font response');
  assert.ok(error.includes(requested)&&error.includes('Helvetica')&&error.includes('Courier'));
  assert.equal(await evaluate(ui(box)+'.value'),requested);
  await record('font-error',run,{requested,error});
  await key(ctx,'Escape',27);
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  await benchTab(ctx,'转换');
  await press(ctx,await expose(ctx,'批量转换'));
  const root='.pdf-office-batch[open] ',field=name=>root+'[aria-label="'+name+'"]';
  const params=['输出目录','转换格式','页码范围','输出文件名','遇到重名'];
  const read=()=>evaluate('['+params.map(n=>ui(field(n))+'.value').join(',')+']');
  const ready=()=>until(()=>evaluate(ui(field('检查输出'))+'?.disabled===false'),'queue accepts review');
  const review=async()=>{
    await press(ctx,field('检查输出'));
    await ready();
    if(!await evaluate(ui(field('开始转换'))+'.disabled')){
      await press(ctx,field('开始转换'));
      await ready();
    }
    const report=await evaluate(ui(root+'.pdf-office-batch-state')+'.textContent');
    console.log('output',report);
    return report;
  };
  const denied=join(project,'unwritable'),target=join(project,'available');
  mkdirSync(denied);mkdirSync(target);
  await ready();
  await valueOf(field('输出目录'),denied);
  await valueOf(field('转换格式'),'pptx');
  await valueOf(field('页码范围'),'1');
  await valueOf(field('输出文件名'),'Original layout');
  const original=await read();
  chmodSync(denied,0o500);
  try {
    const message=await review();
    assert.ok(message.includes(denied)&&message.includes('写入权限')&&message.includes('重新检查'),message);
    assert.deepEqual(await read(),original);
    assert.deepEqual(readdirSync(denied),[]);
    await record('target-not-writable',undefined,{message,original});
  }finally{chmodSync(denied,0o700)}
  await valueOf(field('输出目录'),target);
  assert.deepEqual((await read()).slice(1),original.slice(1));
  const result=await review();
  assert.match(result,/已保存/u);
  const filename='Original layout.pptx';
  const saved=join(target,filename);
  const contents=unzipSync(readFileSync(saved));
  assert.ok(contents['ppt/slides/slide1.xml']&&!contents['ppt/slides/slide2.xml']);
  copyFileSync(saved,join(savedChecklistSamples,filename));
  await record('target-corrected',undefined,{result,sha256:hash(readFileSync(saved))});
  await press(ctx,field('关闭'));
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  assert.equal(hash(readFileSync(path)),source);
  assert.deepEqual(await status(),before);
  await record('resource-closed');
}
export const resourceWide=ctx=>dependencies(ctx,false);
export const resourceCompact=ctx=>dependencies(ctx,true);

async function preservedWords(ctx,compact) {
  const {ui,evaluate,until,call,valueOf,waitForForm,host,activeDocument,hit}=ctx;
  const {record,status,persist,query}=await prepare(ctx,compact,B);
  const inspect=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    return {
      text:(await query('text',{page:1})).items.map(n=>n.text).join(''),
      annotations:content.pages[0].annotations?.map(n=>n.contents)??[],
      bookmarks:content.outline?.map(n=>n.title)??[],
    };
  };
  const initial=await inspect(),note='Premium · VIP 会员级别',bookmark='VIP · 会员服务协议';
  await record('before',undefined,{initial});
  const submit=async()=>{
    await press(ctx,'.form-popover button[type=submit]:enabled');
    await waitForForm();
    if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  };
  await openText(ctx,'BOLD ',1);
  const editor='.pdf-inline-text-input';
  await evaluate(ui(editor)+'.setSelectionRange(6,10)');
  await call('Input.insertText',{text:'VIP'});
  await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')+' && '+ui(editor)+'?.value==="Plain VIP Italic"'),'native VIP replacement');
  await record('native-word');
  await press(ctx,'.pdf-context:not([hidden]) '+action('应用改字')+':enabled');
  await until(async()=>(await status()).cursor===1,'VIP applied');
  const next={...initial,text:initial.text.replace('BOLD','VIP')};
  assert.deepEqual(await inspect(),next);
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await inspect(),initial);
  await historyStep(ctx,'重做',1);
  assert.deepEqual(await inspect(),next);
  await benchTab(ctx,'编辑');
  await press(ctx,await expose(ctx,'添加书签'));
  await valueOf('.form-popover input[aria-label="标题"]',bookmark);
  await valueOf('.form-popover input[aria-label="目标页码"]','1');
  await submit();
  await until(async()=>(await status()).cursor===2,'bookmark applied');
  const marked={...next,bookmarks:[...next.bookmarks,bookmark]};
  assert.deepEqual(await inspect(),marked);
  await historyStep(ctx,'撤销',1);assert.deepEqual(await inspect(),next);
  await historyStep(ctx,'重做',2);assert.deepEqual(await inspect(),marked);
  await record('bookmark-added',undefined,{marked});
  await benchTab(ctx,'批注');
  await until(()=>evaluate(ui('.pdf-document')+'.dataset.pdfTool==="annotation"'),'annotation mode');
  await press(ctx,await expose(ctx,'在页上添加批注'));
  await press(ctx,'[role=menuitemradio][aria-label="便笺"]');
  await until(()=>evaluate(ui('.pdf-document')+'.dataset.pdfDrawing==="annotation-point"'),'arm a note');
  const at=await evaluate(`(()=>{
    const b=${ui(stage(1)+' .pdf-surface')}.getBoundingClientRect();
    return {x:b.left+b.width*.77,y:b.top+b.height*.47};
  })()`);
  await gesture(ctx,at);
  const input='.form-popover textarea[aria-label="内容"]';
  await until(()=>evaluate('!!'+ui(input)),'show note input');
  await valueOf(input,note);
  await record('note-draft',at,{note});
  await submit();
  await until(async()=>(await status()).cursor===3,'note applied');
  const final={...marked,annotations:[...marked.annotations,note]};
  assert.deepEqual(await inspect(),final);
  await historyStep(ctx,'撤销',2);assert.deepEqual(await inspect(),marked);
  await historyStep(ctx,'重做',3);assert.deepEqual(await inspect(),final);
  const saved=await persist('VIP - Premium');
  assert.deepEqual(await inspect(),final);
  assert.ok(await evaluate('!!'+ui('.tab button.title[aria-label='+JSON.stringify(B)+']')));
  await record('vip-opened',undefined,{saved,name:B,final});
  await hit('re-enter the saved revision','button.document-mode[aria-label="编辑"]');
  await benchTab(ctx,'编辑');
  await openText(ctx,'VIP ',1);
  assert.equal(await evaluate(ui(editor)+'.value'),'Plain VIP Italic');
  await key(ctx,'Escape',27);
  assert.equal((await status()).dirty,false);
  await record('vip-editable');
}
export const wordsWide=ctx=>preservedWords(ctx,false);
export const wordsCompact=ctx=>preservedWords(ctx,true);
