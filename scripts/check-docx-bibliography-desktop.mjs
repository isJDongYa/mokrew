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
import { unzipSync } from 'fflate';
import { bibliographyFixtures, bibliographyResults } from './docx-bibliography-cases.mjs';

export { bibliographyFixtures };

export async function checkDocxBibliography({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  toggleMax, resize, project, savedChecklistSamples, waitForForm, ui }) {
  const [name] = bibliographyFixtures;
  const surface = '.office-page[data-document-page="1"]';
  const paragraphs = ".document-body .office-page p[data-paragraph]";
  const command = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const expression = label => '([...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')].find(p => p.textContent.startsWith('
    + JSON.stringify(label + ':') + ')))';

  async function waitForResults(style) {
    await until(() => evaluate('(() => { const nodes = [...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')]; const results = '
      + JSON.stringify(Object.entries(bibliographyResults[style])) + '; return results.every(([label, result]) => label === "Source bibliography"'
      + ' ? nodes.some(p => p.innerText.trim() === result)'
      + ' : nodes.some(p => p.innerText.trim() === label + ": " + result)); })()'), 'all ' + style + ' citation results and bibliography rows render');
  }

  async function setCaret(label) {
    await until(() => evaluate('(() => { const line = ' + expression(label) + '; if (!line) return false;'
      + 'line.scrollIntoView({ block: "center" }); const selection = getSelection(); const range = document.createRange();'
      + 'range.selectNodeContents(line); range.collapse(false); selection.removeAllRanges(); selection.addRange(range);'
      + 'line.dispatchEvent(new PointerEvent("pointerup", { bubbles: true })); return line.classList.contains("office-active-object"); })()'),
    'place the Word insertion point at the end of ' + label);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  }

  async function selectForm(label, selectLabel, value, options) {
    await hit(label, command(label));
    const form = ui('.form-popover form');
    await until(() => evaluate('Boolean(' + form + ')'), 'open form ' + label);
    const selector = 'select[aria-label=' + JSON.stringify(selectLabel) + ']';
    const found = await evaluate('(() => { const form = ' + form + '; const select = form.querySelector(' + JSON.stringify(selector)
      + '); const choices = [...select.options].map(option => option.value); select.value = ' + JSON.stringify(value)
      + '; if (!select.value) throw new Error("Bibliography choice is unavailable"); form.requestSubmit(); return choices; })()');
    assert.deepEqual(found, options);
    await waitForForm();
  }

  await resize(1600, 1000);
  await openOffice(name, surface);
  await waitForResults('APA');
  await shot('docx-38-apa-bibliography-preview');
  await hit('open the DOCX editor', 'button.document-mode[aria-label="编辑"]');
  await hit('open references tools', '[role=tab][aria-label="引用"]');
  await selectForm('书目样式', '样式', 'MLA', ['APA', 'MLA']);
  await waitForResults('MLA');
  await setCaret('Method follow-up');
  await selectForm('引文', '文献来源', 'Chen19', ['Board24', 'Chen19']);
  await until(() => evaluate(expression('Method follow-up') + '?.innerText.trim() === "Method follow-up: (Chen)"'), 'the inserted citation displays the selected source');
  await setCaret('Additional listing');
  await hit('insert a live bibliography', command('生成书目'));
  const listing = 'Additional listing: ' + bibliographyResults.MLA['Source bibliography'];
  await until(() => evaluate(expression('Additional listing') + '?.innerText.trim() === ' + JSON.stringify(listing)),
    'the generated list displays both native cache lines');

  await saveDocument();
  await reopenSavedOffice(name, surface);
  await waitForResults('MLA');
  assert.equal(await evaluate(expression('Method follow-up') + '?.innerText.trim()'), 'Method follow-up: (Chen)');
  assert.equal(await evaluate(expression('Additional listing') + '?.innerText.trim()'), listing);
  const file = join(project, name);
  const parts = unzipSync(readFileSync(file));
  const nativeStore = Buffer.from(parts['customXml/item1.xml']).toString();
  const nativeWord = Buffer.from(parts['word/document.xml']).toString();
  assert.match(nativeStore, /SelectedStyle="\\MLA\.XSL" StyleName="MLA"/u);
  assert.match(nativeWord, /w:instr="CITATION &quot;Chen19&quot;"/u);
  assert.match(nativeWord, /<w:instrText[^>]*>BIBLIOGRAPHY<\/w:instrText>[\s\S]{0,420}<w:br\/>/u);
  assert.match(nativeWord, /w:fldLock="1"[^>]*>[\s\S]{0,160}Editorial archive citation/u);
  await shot('docx-38-mla-bibliography-on-reopen');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-47-bibliography-edited.docx'));
  passed('DOCX-P206', 'DOCX-R058', 'DOCX-V027', 'DOCX-V028', 'DOCX-E213', 'DOCX-E214', 'DOCX-E215');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkSourceEdits(c) {
  const {session}=await import('./check-docx-shape-drawing-desktop.mjs');
  const {t,d,note,wait,history}=await session(c,process.env.MOKREW_DOCX_SCENARIO,bibliographyFixtures[0]);
  const read=async()=>{
    const {items:sources,style}=await t.read({scope:'bibliography'});
    const {items:authors}=await t.read({scope:'bibliography',id:'Chen19'});
    const {items:fields}=await t.read({scope:'fields'});
    const dependencies=[];
    for(const f of fields)dependencies.push((await t.read({scope:'fields',id:f.id})).dependencies);
    return {style,sources,authors,fields,dependencies};
  };
  const at=async label=>{
    const block=(await t.read({scope:'body',limit:100})).items.find(b=>b.preview?.startsWith(label+':'));
    const node='.document-body .office-page p[data-paragraph="'+block.id+'"]';
    await d.node(node,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    await d.clickGlyph(node,2);await d.select(node,node,block.length,block.length);await d.idle();
  };
  const fill=async(label,pairs)=>{
    await d.command(label);
    const form='.form-popover form ';
    for(const [field,value] of pairs)await d.change(form+'[aria-label="'+field+'"]',value);
    await d.click(form+'button[type=submit]');
  };
  let state=await read(),depth=(await d.status()).cursor;
  note('original',state);
  const step=async(tag,run)=>{
    const prior=state;
    await run();await wait(depth+1);await d.idle();
    state=await read();note(tag,state);await c.shot(tag);
    assert.equal(state.fields[3].result,'Editorial archive citation');
    assert.equal(state.fields[4].result,'Reference preserved offline');
    assert.equal(state.dependencies[4].problem,'field-bibliography-source-missing');
    await history('撤销',depth);assert.deepEqual(await read(),prior);
    await history('重做',++depth);assert.deepEqual(await read(),state);
  };
  assert.equal(state.style,'APA');
  assert.equal(state.sources[0].corporateAuthor,'River Survey Board');
  assert.deepEqual(state.authors,[{first:'Ada',last:'Chen'}]);
  assert.equal(state.sources[1].locale,'1033');
  await at('Method follow-up');
  await step('insert',()=>fill('引文',[['文献来源','Chen19'],['页码或范围','35']]));
  assert.equal(state.fields[5].result,'(Chen, 2019, p. 35)');
  const author=(tag,name)=>fill('修改作者',[['文献来源',tag],['首位作者姓氏或机构名',name]]);
  await step('surname',()=>author('Chen19','Yuan'));
  assert.deepEqual(state.authors,[{first:'Ada',last:'Yuan'}]);
  assert.equal(state.fields[5].result,'(Yuan, 2019, p. 35)');
  assert.equal(state.fields[1].result,'(River Survey Board, 2024)');
  await step('institution',()=>author('Board24','Delta Council'));
  assert.equal(state.sources[0].corporateAuthor,'Delta Council');
  assert.equal(state.fields[2].result,'(Yuan, 2019, p. 14; Delta Council, 2024, pp. 28–32)');
  await step('style',()=>fill('书目样式',[['样式','MLA']]));
  assert.equal(state.style,'MLA');
  assert.equal(state.fields[5].result,'(Yuan 35)');
  assert.equal(state.fields[2].result,'(Yuan 14; Delta Council 28–32)');
  await at('Additional listing');
  await step('bibliography',()=>d.command('生成书目'));
  const entries=state.fields.filter(f=>f.instruction.startsWith('BIBLIOGRAPHY'));
  assert.equal(entries.length,2);
  assert.equal(entries[0].result,entries[1].result);
  assert.match(entries[0].result,/^Delta Council\..*\nYuan, Ada\./u);
  assert.deepEqual(state.dependencies[state.fields.findIndex(f=>f.instruction==='BIBLIOGRAPHY')].sources,[
    {type:'bibliography',key:'Board24'},{type:'bibliography',key:'Chen19'},
  ]);
  await t.pages('live');await t.reopen();await t.pages('reopened');
  const reopened=await read();note('reopened',reopened);assert.deepEqual(reopened,state);
  await c.shot('reopened');c.passed('DR-08','FD-11','UI-T234');
}
