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
import {chmodSync,copyFileSync,existsSync,readFileSync,realpathSync,statSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {open,sha} from './check-docx-story-paper-desktop.mjs';

export const handbook=['docx-01-operations-handbook.docx'];
export const reviewed=['docx-25-relief-valve-review.docx'];
export const checkHandbook=c=>check(c,handbook[0],'handbook');
export const checkReview=c=>check(c,reviewed[0],'review');
const modal='.word-final-prompt[open]',banner='.word-final-banner:not([hidden])';
const accept=modal+' .primary-button',cancel=modal+' .flat-button';
const paper='.document-body .office-page';
const presence=selector=>'!!document.querySelector('+JSON.stringify(selector)+')';
const state=w=>({comments:w.comments,revisions:w.revisions,protection:w.settings?.documentProtection,
  body:w.blocks.map(p=>[p.id,p.text,p.styleId])});
const wordParts=file=>Object.fromEntries(Object.entries(unzipSync(readFileSync(file))).filter(([k])=>k.startsWith('word/')).map(([k,v])=>[k,sha(v)]));

async function check(c,name,kind){
  const key='file-final-'+kind,original=join(c.project,name);
  const {word,d,log,click,idle,edit,round,test}=await open(c,name,key);
  const [title]=word.blocks,start=state(word),initial=sha(readFileSync(original)),source=wordParts(original);
  if(kind==='review'){assert.equal(start.comments.length,1);assert.equal(start.revisions.length,8)}
  const file=async label=>{
    await click('.document-ribbon:not([hidden]) .office-file-menu');
    await click('.word-file-menu [role=menuitem][aria-label="'+label+'"]:enabled');
  };
  const current=async(stage,marked,owner=name)=>{
    await c.until(async()=>await c.evaluate(presence(banner))===marked,'final marker '+stage);
    await idle();const now=await d.status(),editable=await c.evaluate(presence('.document-body[data-word-paper-editor]'));
    assert.equal(now.path,join(c.project,owner));
    assert.deepEqual(state(await d.word()),start);
    if(marked){
      assert.ok(!editable);
      const {part}=await test.read({scope:'package',id:'docProps/custom.xml'});
      const items=part.propertyValues.items;
      const i=items.findIndex(row=>row.attributes?.name==='_MarkAsFinal');
      assert.ok(i>=0);assert.equal(items[i+1].name,'bool');assert.equal(items[i+1].text,'true');
    }
    log(stage,{owner,editable,marked,cursor:now.cursor,dirty:now.dirty,revisions:start.revisions.length,comments:start.comments.length});
  };
  const prompt=async(owner,pattern)=>{
    await d.observe(modal);
    const message=await c.evaluate('document.querySelector('+JSON.stringify(modal)+').innerText');
    assert.ok(message.includes(owner));assert.match(message,pattern);
    assert.equal(await c.evaluate('document.activeElement.ariaLabel'),'取消');
    log('confirmation',{message});
  };
  const ask=async()=>{await file('文档定稿');await prompt(name,/有编辑权限的人都可以移除/u)};
  await d.clickGlyph(paper+' p[data-paragraph="'+title.id+'"]',2);
  await ask();await c.shot(key+'-confirm');await click(cancel);
  await current('cancelled',false);assert.equal((await d.status()).dirty,false);
  assert.equal(sha(readFileSync(original)),initial);
  await ask();await edit(()=>click(accept));await current('marked',true);
  await round(stage=>current('mark '+stage,stage==='redo'));
  const insert={kind:'word.editTextSelection',paragraphId:title.id,startOffset:0,endOffset:0,text:'Update '};
  await assert.rejects(test.edit(insert),/已定稿|docx-marked-final/u);
  await current('agent refused',true);
  if(process.platform!=='win32' && process.getuid?.()!==0){
    assert.match(realpathSync(c.project),/\/mokrew-desktop-[^/]+\/Project files$/u);
    const mode=statSync(c.project).mode&0o777;
    try{
      chmodSync(c.project,mode&~0o222);
      await click('.office-quick-actions button[aria-label="保存"]');
      await c.until(()=>c.evaluate('document.querySelector("#notice")?.innerText.includes("EACCES")'),'write denied');
      assert.equal(sha(readFileSync(original)),initial);assert.ok((await d.status()).dirty);
      await c.shot(key+'-denied');await current('failed write',true);
    }finally{chmodSync(c.project,mode)}
  }
  await c.saveDocument();await current('saved',true);
  const marked=sha(readFileSync(original));assert.notEqual(marked,initial);assert.deepEqual(wordParts(original),source);
  copyFileSync(original,join(c.savedChecklistSamples,'marked-'+name));log('source saved',{initial,marked,source});
  const copy='issued-'+name,dest=join(c.project,copy);assert.ok(!existsSync(dest));
  await file('另存为');await c.waitForFolder(c.project);
  await c.evaluate('document.querySelector('+JSON.stringify(d.picker+' .path-picker-details input')+').select()');
  await d.typing(copy);await click(d.picker+' .path-picker-accept:enabled');
  await c.until(async()=> (await d.status()).path===dest,'marked copy opened');
  await current('save as',true,copy);assert.deepEqual(wordParts(dest),source);
  copyFileSync(dest,join(c.savedChecklistSamples,copy));
  await c.reopenSavedOffice(copy,paper);await current('reopened copy',true,copy);
  await click(banner+' button');await prompt(copy,/限制编辑设置继续有效/u);
  await c.shot(key+'-resume');await click(cancel);await current('cancel resume',true,copy);
  assert.ok(!(await d.status()).dirty);
  await click(banner+' button');await edit(()=>click(accept));
  await current('resumed',false,copy);await round(stage=>current('resume '+stage,stage==='undo',copy));
  await edit(()=>test.edit(insert));assert.equal((await test.read({scope:'paragraph',id:title.id})).text,insert.text+title.text);
  const renderedTitle = () => c.evaluate(`(() => {
    const id = ${JSON.stringify(title.id)};
    const paragraph = [...document.querySelectorAll('.document-body p[data-paragraph]')].find(p => p.dataset.paragraph === id);
    return paragraph?.textContent;
  })()`);
  log('agent change', { rendered: await renderedTitle(), revision: (await d.status()).revision, expected: insert.text + title.text });
  await c.until(async () => (await renderedTitle())?.includes(insert.text + title.text), 'the Agent edit reaches the editable paragraph before Undo');
  await d.history('撤销');
  await c.until(async()=> (await test.read({scope:'paragraph',id:title.id})).text===title.text,'undo test typing');
  await c.until(async () => (await renderedTitle()) === title.text, 'the same paragraph shows the restored text');

  await current('editable',false,copy);await c.saveDocument();await c.reopenSavedOffice(copy,paper);
  await current('cleared copy',false,copy);assert.deepEqual(wordParts(dest),source);
  assert.equal(sha(readFileSync(original)),marked);
  copyFileSync(dest,join(c.savedChecklistSamples,'cleared-'+name));
  await c.toggleMax(false);await c.openOffice(name,paper);await current('reopened issued source',true);
  await c.shot(key+'-original');c.passed('UI-F062-'+kind,'UI-L124-'+kind,'UI-R013-'+kind);
}
