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

const name = 'docx-64-cedar-well-proofreading.docx';
export const proofingFixtures = [name];

const paper = '.document-body .office-page[data-document-page="1"]';
const paragraph = number => paper + ' [data-paragraph="word:para:0000640' + number + '"]';
const inline = number => paragraph(number) + ' .document-inline-input';
const ribbon = '.document-ribbon:not([hidden])';
const action = id => ribbon + ' button[data-office-command-id=' + JSON.stringify(id) + ']:not(:disabled)';
const menu = name => '[role=menuitem][aria-label=' + JSON.stringify(name) + ']';
const mode = name => 'button.document-mode[aria-label=' + JSON.stringify(name) + ']';
const review = ribbon + ' [role=tab][aria-label="审阅"]';
const field = name => '.form-popover [aria-label=' + JSON.stringify(name) + ']';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
const baseEnglish = 'Keep calibration sample: ';
const baseFrench = 'Conserver l’échantillon: ';
const typo = 'cedrr';
const original = 'speling at the intake. Keep second speling in the raw import.';
const corrected = 'spelling at the intake. Keep second speling in the raw import.';

export async function checkDocxProofing({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot,
  passed, hit, valueOf, call, toggleMax, resize, project, savedChecklistSamples, mouseClick }) {
  const textIs = (number, value) => until(() => evaluate(q(paragraph(number))+'?.textContent === '+JSON.stringify(value)),
    value + ' rendered on paper');
  const idle = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  async function select(number, start, end = start) {
    await evaluate('(() => { const p='+q(paragraph(number))+'; const t=p.firstElementChild.firstChild; p.focus({preventScroll:true}); '+
      'getSelection().setBaseAndExtent(t,'+start+',t,'+end+');p.dispatchEvent(new PointerEvent("pointerup",{bubbles:true,button:0})); })()');
    await idle();
  }
  async function key(key, code, windowsVirtualKeyCode) {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code,windowsVirtualKeyCode,text:key === ' ' ? key : undefined});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code,windowsVirtualKeyCode});
  }
  async function configure(locale, replacement) {
    await hit('AutoCorrect is available for the selected Word proofing language',action('AutoCorrect'));
    await until(() => evaluate(q('.menu-label')+'?.textContent.endsWith('+JSON.stringify(' · '+locale)+')'),
      'AutoCorrect displays selected native Word proofing language '+locale);
    await hit('add a language-specific autocorrect rule',menu('添加规则'));
    await valueOf(field('原词'),typo);
    await valueOf(field('更正为'),replacement);
    await mouseClick('.form-popover button[type=submit]');
    await until(() => evaluate('!'+q('.form-popover')),'language-specific autocorrect preference saved');
  }
  async function typeRule(number, base, expected) {
    await select(number,base.length);
    await key('F2','F2',113);
    await until(() => evaluate('document.activeElement === '+q(inline(number))), 'native Word editor acquired keyboard focus');
    await call('Input.insertText',{text:typo});
    assert.equal(await evaluate(q(inline(number))+'.value'),base+typo);
    await key(' ','Space',32);
    const final = base+expected+' ';
    assert.equal(await evaluate(q(inline(number))+'.value'),final);
    assert.equal(await evaluate(q(inline(number))+'.selectionStart'),final.length);
    await key('Tab','Tab',9);
    await textIs(number,final);
  }

  await resize(1560,960);
  await openOffice(name,paper);
  await textIs(2,original);
  await hit('activate the native Word workbench',mode('编辑'));
  await hit('open Review ribbon',review);
  await select(2,0,'speling'.length);
  await hit('native spelling suggestions enabled for one selected word',action('Spelling suggestions'));
  const native = await evaluate('window.mokrew.wordSuggestions("speling","en-US")');
  assert.ok(native.includes('spelling'),'Electron native suggestions should include spelling, got '+JSON.stringify(native));
  await until(() => evaluate('Boolean('+q(menu('spelling'))+')'),'native provider rendered an individual spelling command');
  await shot('docx-64-native-spelling-suggestions');
  await mouseClick(menu('spelling'));
  await textIs(2,corrected);

  await select(3,0);
  await configure('en-US','cedar');
  await select(4,0);
  await configure('fr-CA','cèdre');
  await typeRule(3,baseEnglish,'cedar');
  await typeRule(4,baseFrench,'cèdre');
  await saveDocument();

  const archive=unzipSync(readFileSync(join(project,name)));
  const xml=Buffer.from(archive['word/document.xml']).toString();
  const p = id => xml.match(new RegExp('<w:p[^>]*w14:paraId="0000640'+id+'"[^>]*>([\\s\\S]*?)</w:p>','u'))?.[1] ?? '';
  const runs = paragraph => [...paragraph.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(match=>match[1]).join('');
  assert.equal(runs(p(2)),corrected);
  assert.match(p(2),/<w:b\b[^>]*\/>[\s\S]*?<w:color w:val="0E628B"\/>[\s\S]*?<w:lang w:val="en-US"\/>[\s\S]*?<w:t(?:\s[^>]*)?>spelling<\/w:t>/u);
  assert.equal(runs(p(3)),baseEnglish+'cedar ');
  assert.match(p(3),/<w:lang w:val="en-US"\/>/u);
  assert.equal(runs(p(4)),baseFrench+'cèdre ');
  assert.match(p(4),/<w:lang w:val="fr-CA"\/>/u);

  await reopenSavedOffice(name,paper);
  await textIs(2,corrected);
  await textIs(3,baseEnglish+'cedar ');
  await textIs(4,baseFrench+'cèdre ');
  await shot('docx-64-bilingual-proofing-saved');
  if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,'docx-proofing-saved.docx'));
  passed('DOCX-E114','DOCX-E115');
  await toggleMax(false);
  await resize(1280,900);
}

export async function checkDocxTopSpellCheck(context) {
  const {localDocxDriver}=await import('./check-docx-visual-desktop.mjs');
  const {resize,mouseClick,until,shot,evaluate,saveDocument,reopenSavedOffice,passed}=context;
  const {scenario,word,status,record,roundtrip,observe,history,clickGlyph,press,cursor}=localDocxDriver(context);
  await resize(1810,980);
  await scenario(name);
  const start=(await status()).cursor;
  const initial=await word();
  const line=w=>w.blocks[1].text;
  const source=line(initial);
  const check='.word-spelling-dialog ';
  const mark=check+'mark';
  const click=async query=>{
    await observe(query);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
    await mouseClick(query);
  };
  const item=title=>check+'button[aria-label="'+title+'"]:enabled';
  const entry=check+'input';
  const at=async offset=>until(()=>evaluate('(()=>{const mark=document.querySelector('+JSON.stringify(mark)+');return mark?.textContent==="speling" && mark.previousSibling?.textContent.length==='+offset+'})()'),'spelling candidate at '+offset);
  await clickGlyph(paragraph(3),3);
  const beforeF7=await cursor();
  assert.equal(beforeF7?.id,'word:para:00006403');
  await press('F7','F7',118);
  await at(0);
  await shot('top-239-f7');
  await press('Escape','Escape',27);
  await until(async()=>!await evaluate('Boolean(document.querySelector(".word-spelling-dialog"))'),'F7 popup dismissed');
  assert.deepEqual(await cursor(),beforeF7,'Esc restores the original paper insertion point');
  assert.equal((await status()).cursor,start);
  await click(review);
  const launch=async()=>{
    await click(action('Check spelling'));
    await at(0);
    await observe(entry+':enabled');
  };
  await launch();
  const localeSelector = '.word-spelling-dialog select[aria-label="词典语言"]';
  const selectLanguage = async locale => {
    const result=await evaluate(`(()=>{
      const field=document.querySelector(${JSON.stringify(localeSelector)});
      field.value=${JSON.stringify(locale)};
      field.dispatchEvent(new Event('change',{bubbles:true}));
      return field.value;
    })()`);
    assert.equal(result,locale);
    await observe(localeSelector+':enabled');
    await at(0);
  };
  const locales=await evaluate('Array.from(document.querySelector('+JSON.stringify(localeSelector)+').options,o=>o.value)');
  const english=['en-US','en','en-GB'].find(v=>locales.includes(v)) ?? locales.find(v=>v.startsWith('en-'));
  assert.ok(english,'an installed English spelling dictionary');
  await selectLanguage(english);
  const candidates=await evaluate('Array.from(document.querySelectorAll(\'.word-spelling-dialog select[aria-label="更改建议"] option\'),o=>o.value)');
  assert.ok(candidates.includes('spelling'));
  await shot('top-239-suggestions');
  // Extra dictionary flags vary by the installed system dictionaries. Drain
  // the current scan and restore every ignore before testing persistent entries.
  let skips=0;
  while (await evaluate('!!document.querySelector(".word-spelling-dialog mark")')) {
    assert.ok(++skips<=32,'spelling scan must advance');
    await click(item('全部忽略'));
  }
  const completed=await evaluate('document.querySelector(".word-spelling-dialog output").textContent');
  assert.match(completed,/^检查完毕/u);
  await observe(check+'button[aria-label="更改"]:disabled');
  await shot('top-239-complete');
  for (let n=0;n<skips;n++) await click(item('撤销忽略'));
  await selectLanguage('');
  assert.equal((await status()).cursor,start);
  assert.equal(line(await word()),source);
  await click(item('添加到词典'));
  await until(()=>evaluate('document.querySelector(".word-spelling-dialog mark")?.textContent!=="speling"'),'local dictionary accepts both occurrences');
  await click(item('自定义词典'));
  const dict=check+'.word-dictionary ';
  await observe(dict+'select[size]');
  const savedWords=()=>evaluate('Array.from(document.querySelectorAll(".word-dictionary select[size] option"),o=>o.value)');
  assert.deepEqual(await savedWords(),['speling']);
  const setLocale=locale=>evaluate('(()=>{const e=document.querySelector(".word-dictionary select");e.value='+JSON.stringify(locale)+';e.dispatchEvent(new Event("change"));return e.value})()');
  const alternate=await evaluate('Array.from(document.querySelector(".word-dictionary select").options,o=>o.value).find(s=>s!=="en-US")');
  if (alternate) {
    assert.equal(await setLocale(alternate),alternate);
    assert.deepEqual(await savedWords(),[]);
    await setLocale('en-US');
    assert.deepEqual(await savedWords(),['speling']);
  }
  await shot('top-239-custom-dictionary');
  await click(item('移除单词'));
  assert.deepEqual(await savedWords(),[]);
  await click(item('返回拼写检查'));
  await at(0);
  assert.equal((await status()).cursor,start);
  await click(item('删除'));
  const deleted=w=>line(w)===source.replace('speling','');
  await until(async()=>deleted(await word()),'delete only the current misspelling');
  await roundtrip(w=>line(w)===source,deleted);
  await history('撤销');
  await until(async()=>line(await word())===source,'restore first misspelling');
  await launch();
  await click(item('忽略'));
  await at(source.lastIndexOf('speling'));
  await shot('top-239-next');
  await click(item('撤销忽略'));
  await at(0);
  assert.equal((await status()).cursor,start);
  const set=()=>evaluate('(()=>{const e=document.querySelector('+JSON.stringify(entry)+');e.value="spelling";e.dispatchEvent(new Event("input",{bubbles:true}))})()');
  await set();
  await click(item('更改'));
  const single=w=>line(w)===source.replace('speling','spelling');
  await until(async()=>single(await word()),'replace only the first occurrence');
  await roundtrip(w=>line(w)===source,single);
  await history('撤销');
  await until(async()=>line(await word())===source,'undo one replacement');
  await observe(ribbon+' button[aria-label="重做"]:enabled');
  await launch();
  await click(item('全部忽略'));
  await until(()=>evaluate('document.querySelector(".word-spelling-dialog mark")?.textContent!=="speling"'),'ignore every matching word');
  await click(item('撤销忽略'));
  await at(0);
  await set();
  await click(item('全部更改'));
  const all=w=>line(w)===source.replaceAll('speling','spelling');
  await until(async()=>all(await word()),'replace all matching words');
  await roundtrip(w=>line(w)===source,all);
  await saveDocument();await reopenSavedOffice(name,paragraph(2));
  const saved=await word();
  assert.ok(all(saved));
  assert.equal(saved.blocks[3].text,initial.blocks[3].text);
  await shot('top-240-spelling-reopen');
  record('top-spelling-check',name,{before:source,after:line(saved),ignoredUndo:true,restoredF7Caret:beforeF7,
    languages:['document',english,'document'],candidates,completed,undoneIgnores:skips});
  passed('DOCX-T239-personal-dictionary','DOCX-T239-delete','DOCX-T239-ignore-undo','DOCX-T240-single-batch');
}
