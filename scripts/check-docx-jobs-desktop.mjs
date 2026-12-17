import assert from 'node:assert/strict';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const rangeFiles=['docx-30-actuator-release-print-layout.docx'];
export const bookletFiles=['docx-31-yard-switchgear-booklet.docx'];
export const reviewFiles=['docx-63-rivergate-print-dispatch.docx'];
export const deviceFiles=['docx-101-riverside-ordinary-layout.docx','docx-101-riverside-printer-directives.docx'];
const option=key=>'.word-print-preview[open] [data-word-print-'+key+']';
const preview='.word-print-sheets > .word-print-sheet > .word-print-paper';
const settle=c=>c.evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');

function sheets(root){
  return Array.from(document.querySelectorAll(root),side=>{
    const slot=Array.from(side.querySelectorAll(':scope > [data-word-print-source]'),p=>Number(p.dataset.wordPrintSource)||null);
    return {face:side.dataset.wordPrintFace||'',indices:slot.length?slot:[Number(side.dataset.wordPrintPage)],
      size:[side.style.inlineSize,side.style.blockSize],label:side.dataset.wordPrintLabel??'',
      revisions:side.querySelectorAll('[data-word-revision-visible="true"]').length,
      comments:side.querySelectorAll('[data-word-print-comment]').length,
      hidden:Array.from(side.querySelectorAll('[data-word-hidden-run]')).filter(node=>!node.hidden).length,
      text:Array.from(side.querySelectorAll('p')).map(p=>p.textContent).join('\n')};
  });
}

async function setup(c,file,modify){
  await c.until(()=>c.evaluate('window.__isolatedPrintSink===true'),'Require intercepted webContents.print');
  const t=probe(c,file),{status}=localDocxDriver(c);
  if(modify)t.prepare(modify);
  await t.open();
  const before=await status();
  const editor=()=>c.evaluate('Array.from(document.querySelectorAll(".document-body .office-page"),p=>[p.dataset.pageLabel,p.style.inlineSize,p.style.minBlockSize,p.textContent])');
  const layout=await editor();
  const start=async()=>{
    await c.mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
    await c.until(()=>c.evaluate('Boolean(document.querySelector('+JSON.stringify(preview)+'))'),'render print preview');
    await settle(c);
  };
  const value=(key,value)=>c.valueOf(option(key),value);
  const check=async(key,checked)=>{
    const selector=option('option="'+key+'"');
    if(await c.evaluate('document.querySelector('+JSON.stringify(selector)+').checked')!==checked)await c.click(selector);
  };
  const capture=async label=>{
    await c.until(()=>c.evaluate('Boolean(document.querySelector(".word-print-preview[open] [data-word-print]:not(:disabled)"))'),'enabled job');
    await settle(c);
    const expected=await c.evaluate('('+sheets.toString()+')('+JSON.stringify(preview)+')');
    assert.ok(expected.length);
    await c.shot(label);
    const sink='.word-print-export > .print-page > .word-print-paper';
    await c.evaluate('window.__printed=null;window.__capturePrint=options=>{window.__printed={options,sides:('+sheets.toString()+')('+JSON.stringify(sink)+')}};true');
    assert.equal(await c.evaluate('window.__isolatedPrintSink===true'),true);
    await c.click('.word-print-preview[open] [data-word-print]:not(:disabled)');
    const job=await c.until(()=>c.evaluate('window.__printed'),'intercepted job '+label);
    await c.until(()=>c.evaluate('!document.querySelector(".word-print-export")'),'cleanup after cancellation');
    t.report(label,{expected,...job,disposition:'cancelled before device'});
    assert.deepEqual(job.sides,expected);
    assert.ok(expected.every(p=>p.size.every(k=>parseFloat(k)>0)));
    return job;
  };
  const close=async()=>{
    await c.evaluate('document.querySelector("dialog.word-print-preview[open]")?.close()');
    await settle(c);
    assert.deepEqual(await editor(),layout);
    const after=await status();
    for(const key of ['cursor','dirty','revision'])assert.equal(after[key],before[key]);
  };
  return {start,layout,capture,value,check,close,t};
}
export async function checkRange(c){
  const j=await setup(c,rangeFiles[0]);
  await j.start();await j.value('layout','single');
  const all=await j.capture('physical');
  const order=job=>job.sides.flatMap(side=>side.indices);
  assert.ok(all.sides.length>=2);
  for(const scope of ['odd','even']){
    await j.value('scope',scope);
    assert.deepEqual(order(await j.capture(scope)),order(all).filter(n=>n%2===Number(scope==='odd')));
  }
  await j.close();
  c.passed('DOCX-K-226-range');
}
export async function checkBooklet(c){
  const j=await setup(c,bookletFiles[0]);
  await j.start();await j.value('layout','booklet');
  const book=await j.capture('booklet');
  assert.deepEqual(book.sides.map(s=>s.indices),[[null,1],[2,null],[6,3],[4,5]]);
  assert.equal(book.options.duplexMode,'shortEdge');
  await j.value('layout','single');await j.value('scope','section');
  await c.evaluate('(()=>{const n=document.querySelector("[data-word-print-range]");n.value="1:vii,2:31";n.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const pair=await j.capture('section-labels');
  assert.deepEqual(pair.sides.map(s=>s.indices),[[1],[4]]);
  await j.close();
  const {select,clickGlyph}=localDocxDriver(c);
  const line='.document-body p[data-paragraph="word:para:31A00001"]';
  await clickGlyph(line,1);await select(line,line,1,6);
  await j.start();await j.value('layout','single');
  if(await c.evaluate('Boolean(document.querySelector("[data-word-print-option=fields]:enabled"))')){
    await j.check('fields',true);
    const refreshed=await j.capture('temporary-field-refresh');
    assert.equal(refreshed.sides.length,6);
  }
  await j.value('scope','selection');
  const snippet=await j.capture('selection-only');
  assert.equal(snippet.sides.length,1);
  assert.equal(snippet.sides[0].text.trim(),'rriva');
  await j.close();
  c.passed('DOCX-K-226-booklet');
}
export async function checkReview(c){
  const j=await setup(c,reviewFiles[0],xml=>xml.replace('<w:body>','<w:body><w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden register</w:t></w:r></w:p>'));
  await j.start();await j.value('layout','single');
  await j.check('revisions',false);await j.check('comments',false);
  const clean=await j.capture('clean');
  assert.ok(clean.sides.every(p=>!p.revisions&&!p.comments&&!p.hidden));
  await j.check('revisions',true);await j.check('comments',true);await j.check('hidden',true);await j.check('background',true);
  const markup=await j.capture('markup');
  for(const key of ['comments','revisions','hidden'])assert.ok(markup.sides.some(p=>p[key]>0),key);
  assert.ok(markup.options.printBackground);
  await j.value('scope','range');
  await c.evaluate('(()=>{const n=document.querySelector("[data-word-print-range]");n.value="1,3-4";n.dispatchEvent(new Event("input",{bubbles:true}))})()');
  await j.check('reverse',true);await j.value('layout','two');await j.value('copies','3');await j.value('duplex','longEdge');
  const pair=await j.capture('reversed');
  assert.deepEqual(pair.sides.map(s=>s.indices),[[4,3],[1,null]]);
  assert.equal(pair.options.copies,3);assert.equal(pair.options.duplexMode,'longEdge');
  await j.close();
  c.passed('DOCX-K-226-mixed','DOCX-K-228');
}
export async function checkDevice(c){
  const jobs=[];
  for(const [i,name] of deviceFiles.entries()){
    const j=await setup(c,name);
    await j.start();
    const result=await j.capture('printer-'+i);
    jobs.push({sizes:result.sides.map(p=>p.size),options:result.options});
    await j.close();
    await c.toggleMax(false);
  }
  assert.deepEqual(jobs[0],jobs[1]);
  c.passed('DOCX-K-230-offline');
}
