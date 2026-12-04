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
