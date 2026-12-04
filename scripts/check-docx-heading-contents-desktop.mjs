import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { headingContents, headingContentsFixtures, previousContents } from './docx-heading-contents-cases.mjs';

export { headingContentsFixtures };

export async function checkDocxHeadingContents({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  toggleMax, resize, project, savedChecklistSamples, waitForForm, ui }) {
  const [name] = headingContentsFixtures;
  const surface = '.office-page[data-document-page="1"]';
  const firstPage = '.document-body .office-page[data-document-page="1"]';
  const paragraphs = firstPage + ' p[data-paragraph]';
  const file = join(project, name);
  const wordXml = () => Buffer.from(unzipSync(readFileSync(file))['word/document.xml']).toString();
  const command = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const expression = label => '([...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')].find(p => p.textContent.startsWith('
    + JSON.stringify(label) + ')))';
  async function waitForTable(rows, count = 1) {
    await until(() => evaluate('(() => {const contents = [...document.querySelectorAll(' + JSON.stringify(paragraphs)
      + ')].filter(p => p.querySelector("[data-word-bookmark-ref]")); return ' + JSON.stringify(rows)
      + '.every(([title, page]) => contents.filter(p => p.textContent.startsWith(title) && p.textContent.trim().endsWith(page)).length === '
      + count + '); })()'), 'the native TOC shows the expected entries and live page labels');
  }
  async function fill(label, values) {
    await hit(label, command(label));
    const form = ui('.form-popover form');
    await until(() => evaluate('Boolean(' + form + ')'), 'open form ' + label);
    await evaluate('(() => { const form = ' + form + '; for (const [label, value] of Object.entries(' + JSON.stringify(values)
      + ')) { const input = form.querySelector("[aria-label=" + JSON.stringify(label) + "]"); input.value = value; } form.requestSubmit(); })()');
    await waitForForm();
  }
  async function inEditor() {
    await hit('activate the native DOCX editor', 'button.document-mode[aria-label="编辑"]');
    await hit('open table of contents tools', '[role=tab][aria-label="引用"]');
  }
  async function setCaret(label) {
    await until(() => evaluate('(() => { const line = ' + expression(label) + '; if (!line) return false;'
      + 'line.scrollIntoView({ block: "center" }); const selection = getSelection(); const range = document.createRange();'
      + 'range.selectNodeContents(line); range.collapse(false); selection.removeAllRanges(); selection.addRange(range);'
      + 'line.dispatchEvent(new PointerEvent("pointerup", { bubbles: true })); return line.classList.contains("office-active-object"); })()'),
    'place the insertion point at ' + label);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  }

  await resize(1600, 1000);
  await openOffice(name, surface);
  await waitForTable(previousContents);
  await inEditor();
  await fill('更新目录', { 更新范围: 'pages' });
  await waitForTable(previousContents);
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await waitForTable(previousContents);
  const pagesOnly = wordXml();
  assert.match(pagesOnly, /PAGEREF _Toc7351611 \\h <\/w:instrText>[\s\S]{0,220}<w:t[^>]*>2<\/w:t>/u);
  assert.match(pagesOnly, /PAGEREF _Toc7351612 \\h <\/w:instrText>[\s\S]{0,220}<w:t[^>]*>3<\/w:t>/u);
  assert.match(pagesOnly, /Tide board instructions \(old\)/u);
  passed('DOCX-E209');

  await inEditor();
  await fill('更新目录', { 更新范围: 'all' });
  await waitForTable(headingContents);
  assert.equal(await evaluate('Boolean(' + expression('Tide board instructions (old)') + ')'), false);
  await setCaret('Placement for new contents');
  await fill('按标题生成目录', { 标题级数: '2' });
  await waitForTable(headingContents, 2);
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await waitForTable(headingContents, 2);
  const rebuilt = wordXml();
  assert.equal([...rebuilt.matchAll(/<w:docPartGallery w:val="Table of Contents"\/>/gu)].length, 2);
  assert.equal([...rebuilt.matchAll(/<w:fldSimple w:instr="PAGEREF [^"]+ \\h"/gu)].length, 8);
  assert.doesNotMatch(rebuilt, /Tide board instructions \(old\)|Permit issuing procedure \(old\)/u);
  assert.match(rebuilt, /Published contents/u);
  await shot('docx-heading-contents-reopened');
  const heading = 'Issue access permit';
  const anchor = await evaluate(expression(heading) + '?.querySelector("[data-word-bookmark-ref]")?.dataset.wordBookmarkRef');
  assert.ok(anchor?.startsWith('_Toc'), 'reopened native hyperlink has a bookmark anchor');
  await hit('navigate from the rendered contents to the actual heading', firstPage + ' a[data-word-bookmark-ref=' + JSON.stringify(anchor) + ']');
  await until(() => evaluate('(() => {const page = document.querySelector(".document-body .office-page[data-document-page=\\"3\\"]"); const heading = [...page.querySelectorAll("p[data-paragraph]")].find(node => node.textContent.trim() === '
      + JSON.stringify(heading) + '); const top = heading?.getBoundingClientRect().top; return typeof top === "number" && top >= 0 && top < innerHeight / 2; })()'),
    'a native entry jumps to its heading on page three');
  await shot('docx-heading-contents-link-target');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-51-heading-contents-edited.docx'));
  passed('DOCX-E208', 'DOCX-E210');
  await toggleMax(false);
  await resize(1280, 900);
}
