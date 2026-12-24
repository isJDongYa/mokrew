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
// Generate the Mokrew half of the local comparison. Only an independent
// reference application can supply the other half. Never upload documents.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { probe } from './check-docx-page-geometry-desktop.mjs';

const groups={
  'docx-04-multilingual-formatting.docx':'中文通知',
  'docx-09-section-paper-settings.docx':'多节报告',
  'docx-03-repeated-table-headers.docx':'跨页长表',
  'docx-24-gantry-clearance-anchors.docx':'图文混排',
  'docx-05-tracked-changes-comments.docx':'审阅稿',
  'docx-76-protected-inspection-form.docx':'表单',
  'docx-79-multipage-field-report.docx':'复杂域',
};
export const matrixFiles=Object.keys(groups);
const sha=b=>createHash('sha256').update(b).digest('hex');
export async function checkMatrix(c){
  const {exportPdfCases}=await import('./check-docx-searchable-pdf-desktop.mjs');
  const result=[];
  const frozen = process.env.MOKREW_DOCX_MATRIX_INPUTS;
  // Replay the actual exchange files when checking archived exports. Write only
  // to the isolated test project. The normal scenario still creates fresh edits.
  if (frozen) for (const file of matrixFiles) {
    const tag=file.slice(5,7);
    const bytes=readFileSync(join(frozen,'k264-'+tag+'-input.docx'));
    writeFileSync(join(c.project,file),bytes);
  }
  const cases=await exportPdfCases(c,matrixFiles,'k264-',async(file,save)=>{
    const location=join(c.project,file);
    const source=readFileSync(location),tag=file.slice(5,7);
    save('source.docx',source);
    if(!frozen && tag==='04'){
      const t=probe(c,file);
      const replace=(n,old,text)=>({kind:'word.editTextSelection',paragraphId:'word:para:E000000'+n,startOffset:0,endOffset:old.length,text});
      await t.edit({kind:'document.batch',commands:[
        replace(0,'多语言段落与直接格式','关于开展交接记录复核工作的通知'),
        replace(1,'对照混排文字、不同方向、字体样式、文字间距和编号。','各站点请于本月十六日前复核交接记录。附件列出多语言填写示例。'),
      ]});
      const seen=text=>c.until(()=>c.evaluate("document.querySelector('.document-body .office-page')?.innerText.includes("+JSON.stringify(text)+")"),text);
      await seen('交接记录复核工作的通知');
      await t.history('撤销');await seen('多语言段落与直接格式');
      await t.history('重做');await seen('交接记录复核工作的通知');
      await t.reopen();await seen('交接记录复核工作的通知');
      await c.mouseClick('button.document-mode[aria-label="编辑"]');
    }
    const bytes=readFileSync(location);
    save('input.docx',bytes);
    const display=await c.evaluate('('+function(){
      const pages=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'));
      const fonts=new Set(pages.flatMap(p=>[...p.querySelectorAll('p,span')].map(s=>getComputedStyle(s).fontFamily)));
      return {locale:navigator.language,timezone:Intl.DateTimeFormat().resolvedOptions().timeZone,
        fonts:[...fonts].sort(),paper:pages.map(p=>[p.offsetWidth,p.offsetHeight])};
    }.toString()+')()');
    assert.ok(display.paper.length&&display.fonts.length);
    await c.shot('reference-'+tag);
    result.push({file,tag,group:groups[file],sourceHash:sha(source),inputHash:sha(bytes),display});
  });
  for(const [i,{tag,pages}] of cases.entries()){
    const item=result[i];
    assert.equal(item.tag,tag);
    assert.ok(pages.length&&pages.some(page=>page.text.trim()));
    if(tag==='04')assert.match(pages[0].text.replace(/\s/gu,''),/交接记录复核工作的通知/u);
    if(tag==='03'||tag==='09')assert.ok(pages.length>1);
    item.pages=pages.length;
    if(c.savedChecklistSamples)item.pdfHash=sha(readFileSync(join(c.savedChecklistSamples,'k264-'+tag+'-output.pdf')));
  }
  if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,'matrix.json'),JSON.stringify(result,null,2)+'\n');
  c.passed(frozen ? 'DOCX-K-264-frozen-inputs' : 'DOCX-K-264-Mokrew');
}

export const contentsFiles=['docx-51-heading-contents.docx','docx-04-multilingual-formatting.docx'];
export async function checkContentsWidth(c){
  const {localDocxDriver}=await import('./check-docx-visual-desktop.mjs');
  const {word}=localDocxDriver(c);
  const doc=probe(c,contentsFiles[0]);
  await doc.open();
  const before=await word(),head=before.blocks.find(p=>p.styleId==='Heading1');
  const title='长标题'+('水闸运行记录与交接 '.repeat(13)).trim();
  await doc.edit({kind:'word.editTextSelection',paragraphId:head.id,startOffset:0,endOffset:head.text.length,text:title});
  async function refresh(scope,n){
    const current=await word();
    // Start the native section at a high page label. Live PAGEREF fields
    // use the actual heading location, independent of the stored result.
    const location=await c.evaluate('('+function(){
      const sheets=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'));
      const byId={};
      for(const [index,sheet] of sheets.entries())for(const p of sheet.querySelectorAll('p[data-paragraph]'))
        byId[p.dataset.paragraph]??=index+1;
      return {count:sheets.length,byId};
    }.toString()+')()');
    const start=n-location.byId[current.blocks.find(p=>p.styleId==='Heading1').id]+1;
    assert.ok(start>0);
    const paragraphs=Object.fromEntries(current.blocks.filter(p=>p.type==='paragraph').map(p=>{
      const physical=location.byId[p.id]??1;
      return [p.id,{physical,label:String(start+physical-1),section:1,sectionPages:location.count}];
    }));
    await doc.edit({kind:'document.batch',commands:[
      {kind:'word.setSectionLayout',sectionId:current.sections[0].id,pageNumberStart:start},
      {kind:'word.updateHeadingContents',scope,tableId:current.contentsTables[0].id,pagination:{count:location.count,paragraphs}},
    ]});
  }
  async function read(n){
    const w=await word();
    const id=w.contentsTables[0].paragraphIds.find(id=>w.blocks.find(p=>p.id===id)?.text.includes('长标题'));
    assert.ok(id);
    const result=await c.until(()=>c.evaluate('('+function(id,n){
      const p=document.querySelector('.document-body p[data-paragraph="'+id+'"]');
      if(!p||!p.textContent.includes('长标题')||!p.textContent.includes(String(n)))return;
      const chars=[];
      const r=document.createRange(),walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      while(walker.nextNode()){
        const node=walker.currentNode;
        for(let j=0;j<node.length;j++){
          if(!/[\d\p{Script=Han}]/u.test(node.data[j]))continue;
          r.setStart(node,j);r.setEnd(node,j+1);
          const b=r.getBoundingClientRect();
          if(b.width)chars.push({c:r.toString(),l:b.left,r:b.right,t:b.top,b:b.bottom});
        }
      }
      return {chars,box:p.getBoundingClientRect().toJSON()};
    }.toString()+')('+JSON.stringify(id)+','+n+')'),'contents label '+n);
    doc.report('long-title-'+n,result);
    const digits=result.chars.filter(ch=>/\d/u.test(ch.c)),label=result.chars.filter(ch=>!/\d/u.test(ch.c));
    assert.equal(digits.map(ch=>ch.c).join(''),String(n));
    assert.equal(label.map(ch=>ch.c).join(''),title.replaceAll(' ',''));
    assert.ok(label.at(-1).t>label[0].t);
    for(const d of digits){
      assert.ok(d.r<=result.box.right+1&&d.l>=result.box.left-1);
      // A glyph range includes the font's ascent and descent. Its outer
      // leading may cross the adjacent line by a pixel at tight line spacing.
      const sameLine=label.filter(ch=>ch.t<(d.t+d.b)/2&&ch.b>(d.t+d.b)/2);
      assert.ok(sameLine.length&&sameLine.every(ch=>ch.r<=d.l+0.1));
    }
    return digits.at(-1).r;
  }
  await refresh('all',99);
  const x=await read(99);
  await refresh('pages',100);
  const y=await read(100);
  await c.shot('contents-width');
  assert.ok(Math.abs(y-x)<2,[x,y].join(','));
  await doc.history('撤销');await read(99);
  await doc.history('重做');await read(100);
  await doc.reopen();
  await read(100);
  c.passed('DOCX-K-184');
  const ref=process.env.MOKREW_DOCX_REFERENCE_DIR;
  if(!ref)return;
  await c.toggleMax(false);
  const file=contentsFiles[1],copy=join(c.project,file);
  const bytes=readFileSync(join(ref,'external','RoundTrip04.docx'));
  // Replace only the isolated file-tree input, preserving the EXTERNAL export.
  writeFileSync(copy,bytes);
  const reopened=probe(c,file);
  await reopened.open();
  const returned=await word(),p=returned.blocks[1];
  assert.match(returned.blocks[0].text,/^【回验】关于开展交接记录复核工作的通知$/u);
  const changed=p.text+'已核。';
  const seen=text=>c.until(()=>c.evaluate("document.querySelector('.document-body .office-page')?.innerText.includes("+JSON.stringify(text)+")"),'returned body');
  await seen('【回验】');
  await c.shot('external-returned');
  await reopened.edit({kind:'word.editTextSelection',paragraphId:p.id,startOffset:p.text.length,endOffset:p.text.length,text:'已核。'});
  await seen(changed);
  await reopened.history('撤销');
  await c.until(async()=>(await word()).blocks[1].text===p.text,'returned undo');
  await c.until(()=>c.evaluate(`Boolean(document.querySelector('.document-ribbon:not([hidden]) button[aria-label="重做"]:enabled')) && !document.querySelector('.document-body .office-page').innerText.includes('已核。')`),'render returned undo');
  await reopened.history('重做');await seen(changed);
  await reopened.reopen();await seen(changed);
  const result=await word();
  assert.deepEqual(result.blocks.map(p=>p.text),returned.blocks.map((p,i)=>i===1?changed:p.text));
  assert.deepEqual(result.blocks[3].runs,returned.blocks[3].runs);
  await c.shot('external-second-cold');
  reopened.report('external-return',{fromExternal:sha(bytes),after:sha(readFileSync(copy)),title:result.blocks[0].text,body:result.blocks[1].text,htmlPages:await c.evaluate("document.querySelectorAll('.document-body .office-page[data-document-page]').length")});
  c.passed('DOCX-K-243');
}
export const cycleFiles=['docx-04-multilingual-formatting.docx'];
export async function checkWindowCycles(c){
  assert.equal(process.env.MOKREW_DOCX_SCENARIO_ONLY,'1');
  const [file]=cycleFiles;
  const source=join(c.project,file),original=sha(readFileSync(source));
  const t=probe(c,file),runs=[];
  await t.open();
  const text=await c.evaluate('document.querySelector(".document-body .office-page").innerText');
  assert.ok(text.includes('多语言'));
  await c.toggleMax(false);
  for(const scale of [2,4]){
    const steps=[];
    for(let i=0;i<scale;i++){
      const start=performance.now();
      await c.restartDocxWindow();
      const restarted=performance.now();
      await t.open();
      const opened=performance.now();
      const heap=await c.call('Runtime.getHeapUsage',{});
      assert.ok(heap.usedSize>0);
      const status=await c.host.runtime.dispatch('document.status',{id:await c.activeDocument()});
      assert.equal(status.dirty,false);
      assert.equal(await c.evaluate('document.querySelector(".document-body .office-page").innerText'),text);
      assert.equal(sha(readFileSync(source)),original);
      steps.push({restartMs:restarted-start,openMs:opened-restarted,clientHeapBytes:heap.usedSize,hostRssBytes:process.memoryUsage().rss});
      if(i===scale-1)await c.shot('client-cycle-'+scale);
      await c.toggleMax(false);
    }
    runs.push({scale,steps});
    t.report('client-cycles',{file,original,runs});
  }
  c.passed('DOCX-K-255');
}
