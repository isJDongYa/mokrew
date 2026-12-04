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
