import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename = 'docx-69-tidal-intake-headers.docx';
const first = 'Tidal intake · first briefing · ';
const even = 'Tidal intake · even readings · ';
const odd = 'Tidal intake · odd watch · ';
const revised = 'Tidal intake · verified even readings · ';
const dialog = '.word-story-dialog[open]';
const header = page => '.document-body .office-page[data-document-page="' + page + '"] > header.word-page-story';
const field = '[data-word-page-field="PAGE"]';
const stories = ['first','even','default','first','default','even'];

export const wordHeaderVariantFixtures = [filename];

export async function checkDocxHeaderVariants(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, click, toggleMax, project,
    savedChecklistSamples, ui, call, passed } = context;
  const file = join(project,filename);
  const original = unzipSync(readFileSync(file));
  const button = label => dialog + ' button[aria-label=' + JSON.stringify(label) + ']';
  const ready = () => until(() => evaluate('Boolean(' + ui(dialog + ' fieldset:not(:disabled)') + ')'), 'the native header editor is ready');
  const assertRenderedHeaders = async evenHeader => {
    const sample = [first,evenHeader,odd,first,odd,evenHeader];
    for (const [index, title] of sample.entries()) {
      const page = index + 1;
      await until(() => evaluate(`(() => {
        const header = ${ui(header(page))};
        return header?.innerText.includes(${JSON.stringify(title + page)})
          && header.querySelector(${JSON.stringify(field)})?.textContent === ${JSON.stringify(String(page))}
          && header.parentElement.dataset.wordStoryType === ${JSON.stringify(stories[index])};
      })()`), 'paint the correct ' + stories[index] + ' header and field on page ' + page);
    }
    assert.equal(await evaluate(ui(header(6) + ' a') + '.getAttribute("href")'), 'https://example.org/tidal-gate#observations');
    assert.equal(await evaluate('document.querySelectorAll(".document-body .office-page").length'), 6);
  };
  const scroll = page => evaluate(ui(header(page)) + '.scrollIntoView({ block:"center" })');

  await openOffice(filename, '.office-page[data-document-page="6"]');
  await assertRenderedHeaders(even);
  await scroll(2);
  await shot('checklist-docx-69-source-even-header');
  await hit('switch the Word page to the native editor','.document-mode[aria-label="编辑"]');
  const editable = header(2) + '[data-word-story="header"]';
  await until(() => evaluate('Boolean(' + ui(editable) + ')'), 'the page has an editable header Story');
  await scroll(2);
  const point = await evaluate(`(() => {
    const item = ${ui(editable)};
    const {x,y,width,height} = item.getBoundingClientRect();
    return { x:x + Math.round(width * 0.5), y:y + Math.round(height * 0.5) };
  })()`);
  for (const clickCount of [1,2]) {
    await call('Input.dispatchMouseEvent',{ type:'mousePressed', ...point, button:'left', buttons:1, clickCount });
    await call('Input.dispatchMouseEvent',{ type:'mouseReleased', ...point, button:'left', clickCount });
  }
  await ready();
  assert.deepEqual(await evaluate(`[${ui(dialog)}.dataset.wordStory,${ui(dialog)}.dataset.wordStoryType]`),['header','even']);
  const contents = dialog + ' input[aria-label="内容"]';
  assert.equal(await evaluate(ui(contents) + '.value'), even);
  await evaluate(`(() => {
    const input = ${ui(contents)};
    input.value = ${JSON.stringify(revised)};
    input.dispatchEvent(new InputEvent('input',{ bubbles:true }));
  })()`);
  await hit('apply the edited even-page Story',button('应用文字') + ':not(:disabled)');
  await ready();
  await assertRenderedHeaders(revised);
  await shot('checklist-docx-69-edit-even-header');
  await click(button('关闭'));
  await until(() => evaluate('!' + ui(dialog)), 'the header Story dialog closes');
  await saveDocument();

  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(saved).sort(),Object.keys(original).sort());
  assert.deepEqual(Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(Buffer.from(original[part]))), ['word/header2.xml']);
  assert.match(Buffer.from(saved['word/header2.xml']).toString(), /<w:fldSimple w:instr=" PAGE ">/u);
  await reopenSavedOffice(filename,'.office-page[data-document-page="6"]');
  await assertRenderedHeaders(revised);
  for (const page of [1,2,3,4,5,6]) {
    await evaluate(ui(header(page)) + '.closest(".office-page").scrollIntoView({ block:"start" })');
    await shot('checklist-docx-69-reopened-page-' + page);
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'docx-69-edited-desktop.docx'));
  }
  await toggleMax(false);
  passed('DOCX-P166','DOCX-V015');
}
