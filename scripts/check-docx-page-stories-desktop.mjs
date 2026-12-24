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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

import { checkDocxHeaderVariants, wordHeaderVariantFixtures } from './check-docx-header-variants-desktop.mjs';
import { checkDocxWatermark, watermarkFixtures } from './check-docx-watermark-desktop.mjs';
import {
  relayPageStoryFixture, relayPageStoryText, strictPageStoryCommands, strictPageStoryFixture, strictPageStoryText,
} from './docx-page-story-cases.mjs';

export const pageStoryFixtures = [relayPageStoryFixture, strictPageStoryFixture, ...wordHeaderVariantFixtures, ...watermarkFixtures];

export async function checkDocxPageStories(context) {
  await checkDocxRelayPageStories(context);
  await checkDocxStrictPageStories(context);
  await checkDocxHeaderVariants(context);
  await checkDocxWatermark(context);
}

export async function checkDocxRelayPageStories({ openOffice, reopenSavedOffice, saveDocument, resize, evaluate, until,
  hit, click, mousePoint, valueOf, ui, call, passed, shot, project, savedChecklistSamples, toggleMax, host, activeDocument, tree }) {
  const name = relayPageStoryFixture;
  const paper = page => '.office-page[data-document-page="' + page + '"]';
  const region = (page, story) => paper(page) + ' > ' + story;
  const dialog = '.word-story-dialog[open]';
  const control = label => dialog + ' [aria-label="' + label + '"]';
  const editable = dialog + ' fieldset:not(:disabled)';
  const shown = (selector, expected) => until(() => evaluate(`${ui(selector)}?.textContent.includes(${JSON.stringify(expected)})`),
    'Word page region shows ' + expected);
  const ready = () => until(() => evaluate('Boolean(' + ui(editable) + ')'), 'the Story editor reloads the native revision');
  const openStory = async (page, story, type = 'default') => {
    const target = region(page, story);
    await evaluate(`${ui(target)}.scrollIntoView({ block: 'center' })`);
    const at = await mousePoint(target);
    for (const clickCount of [1, 2]) {
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount });
    }
    const settings = target + '[data-word-story-active] [aria-label="页眉页脚设置"]';
    await until(()=>evaluate('!!'+ui(settings)),'double click edits the actual page story');
    await click(settings);
    await ready();
    assert.equal(await evaluate(`${ui(dialog)}.dataset.wordStory`), story);
    assert.equal(await evaluate(`${ui(dialog)}.dataset.wordStoryType`), type);
  };
  const setText = async value => {
    await evaluate(`(() => {
      const field = ${ui(control('内容'))};
      field.value = ${JSON.stringify(value)};
      field.dispatchEvent(new InputEvent('input', { bubbles: true }));
    })()`);
    await click(control('应用文字'));
    await ready();
  };
  const closeStory = async () => {
    await click(control('关闭'));
    await until(() => evaluate('!' + ui(dialog)), 'dismiss Word page story');
    const close = '[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]';
    if (await evaluate('!!'+ui(close))) await click(close);
  };
  const file = join(project, name);
  const original = readFileSync(file);
  await resize(1680, 1020);
  await openOffice(name, paper(4));
  assert.equal(await evaluate('document.querySelectorAll("[data-word-story]").length'), 0);
  await click('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(region(2, 'header') + '[data-word-story="header"]') + ')'), 'native Word page story hit areas');
  await openStory(2, 'header');
  assert.equal(await evaluate(`${ui(control('内容'))}.value`), 'Cabinet inspection · ');
  assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), false);
  await click(control('链接到上一节'));
  await ready();
  await shown(region(2, 'header'), 'Relay inspection');
  assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), true);
  await click(control('首页不同'));
  await ready();
  await valueOf(control('页面类型'), 'first');
  await setText(relayPageStoryText.first);
  await shown(region(2, 'header'), 'Inspection handover');
  await shown(region(3, 'header'), 'Relay inspection');
  await closeStory();

  await openStory(3, 'footer');
  assert.equal(await evaluate(`${ui(control('内容'))}.value`), 'Service records · ');
  assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), true);
  await click(control('链接到上一节'));
  await ready();
  assert.equal(await evaluate(`${ui(control('链接到上一节'))}.checked`), false);
  await setText(relayPageStoryText.footer);
  await shown(region(1, 'footer'), 'Service records');
  await shown(region(3, 'footer'), 'Section checks');
  assert.equal(await evaluate(`${ui(region(3, 'footer') + ' a')}.getAttribute('href')`), 'https://example.com/relay-inspection-log');
  await click(control('奇偶页不同'));
  await ready();
  await valueOf(control('页面类型'), 'even');
  await setText(relayPageStoryText.even);
  await shown(region(3, 'footer'), 'Section checks');
  await shown(region(4, 'footer'), 'Even inspection folio');
  await click(control('插入页码字段'));
  await ready();
  await shown(region(4, 'footer') + ' [data-word-page-field="PAGE"]', '4');
  await shot('checklist-docx-page-stories-dialog');
  await closeStory();
  const id = await activeDocument();
  const preview = async id => (await host.runtime.dispatch('document.preview', { id, view: 'workbench' })).content;
  await hit('open the Word Insert ribbon', '[role=tab][aria-label="插入"]');
  await hit('Word ribbon page number shortcut', '.office-ribbon-body button[aria-label="页码"]');
  await ready();
  assert.equal(await evaluate(`document.activeElement === ${ui(control('插入页码字段'))}`), true);
  await closeStory();
  const pageNumber = region(4,'footer')+' [data-word-page-field="PAGE"]';
  await evaluate(ui(pageNumber)+'.scrollIntoView({block:"center"})');
  const point = await mousePoint(pageNumber);
  for (const clickCount of [1,2]) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',clickCount});
  }
  await hit('restart the current section from its page number','.word-page-number-actions:not([hidden]) button[aria-label="重新编号"]');
  await until(()=>evaluate('!!document.querySelector(".form-popover input[type=number]")'),'restart form');
  await evaluate('(()=>{const n=document.querySelector(".form-popover input[type=number]"); n.value="20"; n.dispatchEvent(new Event("input",{bubbles:true})); n.form.requestSubmit()})()');
  await shown(region(4, 'footer') + ' [data-word-page-field="PAGE"]', '22');
  await click('[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]');
  assert.deepEqual(readFileSync(file), original);
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, name)));
  const source = unzipSync(original);
  assert.deepEqual(saved['word/footer1.xml'], source['word/footer1.xml']);
  assert.deepEqual(saved['word/_rels/footer2.xml.rels'], source['word/_rels/footer1.xml.rels']);
  assert.match(Buffer.from(saved['word/footer3.xml']).toString(), /<w:fldSimple w:instr=" PAGE ">/u);
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-22-desktop-saved.docx'));
  assert.match(Buffer.from(saved['word/document.xml']).toString(), /<w:pgNumType w:start="20"\s*\/>/u);
  await reopenSavedOffice(name, paper(4));
  await shown(region(2, 'header'), 'Inspection handover');
  await shown(region(3, 'header'), 'Relay inspection');
  await shown(region(3, 'footer'), 'Section checks');
  await shown(region(4, 'footer'), relayPageStoryText.even + '22');
  const reloaded = await preview(await activeDocument());
  assert.equal(reloaded.word.sections[1].pageLayout.pageNumberStart, 20);
  assert.equal(reloaded.word.evenAndOddHeaders, true);
  await evaluate(`${ui(region(4, 'footer'))}.scrollIntoView({ block: 'center' })`);
  await shot('docx-22-page-stories-reopened');
  passed('DOCX-E135','DOCX-E136','DOCX-E137','DOCX-E138','DOCX-E139','DOCX-E140','DOCX-E141','DOCX-E142','DOCX-R044');

  const runtime = join(tree, 'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime');
  const [{ createDocxDocumentSession }, { compileDocxArchive }] = await Promise.all([
    import(pathToFileURL(join(runtime, 'session.js')).href),
    import(pathToFileURL(join(runtime, 'compiler/package.js')).href),
  ]);
  const loaded = createDocxDocumentSession(name, readFileSync(file));
  const full = compileDocxArchive(loaded.ast(), new Map(Object.entries(saved)), 'full');
  loaded.close();
  writeFileSync(file, full);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-22-desktop-fully-compiled.docx'));
  await reopenSavedOffice(name, paper(4));
  await shown(region(2, 'header'), 'Inspection handover');
  await shown(region(3, 'header'), 'Relay inspection');
  await shown(region(3, 'footer'), 'Section checks');
  await shown(region(4, 'footer'), relayPageStoryText.even + '22');
  const fullProjection = await preview(await activeDocument());
  assert.equal(fullProjection.word.sections[1].pageLayout.pageNumberStart, 20);
  assert.equal(fullProjection.word.evenAndOddHeaders, true);
  await evaluate(`${ui(region(4, 'footer'))}.scrollIntoView({ block: 'center' })`);
  await shot('docx-22-page-stories-full-reopened');
  passed('DOCX-C007');
  await toggleMax(false);
}

async function checkDocxStrictPageStories({ openOffice, reopenSavedOffice, saveDocument, resize, evaluate, until,
  hit, ui, passed, shot, project, savedChecklistSamples, toggleMax, host, activeDocument }) {
  const name = strictPageStoryFixture;
  const file = join(project, name);
  const original = readFileSync(file);
  const paper = page => '.office-page[data-document-page="' + page + '"]';
  const header = page => paper(page) + ' > header';
  await resize(1680, 1020);
  await openOffice(name, paper(1));
  const id = await activeDocument();
  const request = (id, view) => host.runtime.dispatch('document.preview', { id, view }).then(result => result.content);
  const { word, wordPackage } = await request(id, 'workbench');
  assert.equal(word.documentFamily, 'strict');
  assert.equal(wordPackage.documentPart, 'brief.xml');
  await hit('open Strict DOCX editing', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'native Strict Word editing ready');
  const commands = strictPageStoryCommands(word);
  await host.runtime.dispatch('document.command', { id, command: { kind: 'document.batch', commands } });
  const visible = (selector, text) => until(() => evaluate(`(() => {
    const rendered = ${ui(selector)};
    return rendered?.getBoundingClientRect().width > 0 && rendered.innerText.includes(${JSON.stringify(text)});
  })()`), 'render Strict DOCX content ' + text);
  const assertVisible = async () => {
    await visible(header(1), strictPageStoryText.header);
    await visible(header(2), strictPageStoryText.first + '30');
    await visible(header(2) + ' [data-word-page-field="PAGE"]', '30');
    await visible(paper(2), strictPageStoryText.revision.trim());
  };
  await assertVisible();
  const inserted = paper(2) + ' [data-word-revision-type="insert"][data-word-revision-visible="true"]';
  await visible(inserted, strictPageStoryText.revision.trim());
  await evaluate(`${ui(header(2))}.scrollIntoView({ block: 'center' })`);
  await shot('docx-37-strict-page-stories-live');
  assert.deepEqual(readFileSync(file), original);
  await saveDocument();
  const archive = unzipSync(readFileSync(file));
  assert.match(Buffer.from(archive['settings.xml']).toString(), /<w:trackRevisions\s*\/>/u);
  assert.match(Buffer.from(archive['brief.xml']).toString(), /<w:pgNumType w:start="30"\s*\/>/u);
  assert.match(Buffer.from(archive['brief.xml']).toString(), /<w:ins\b/u);
  assert.match(Buffer.from(archive['_rels/brief.xml.rels']).toString(),
    /Type="http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/header"/u);
  await reopenSavedOffice(name, paper(2));
  await assertVisible();
  const reopenedId = await activeDocument();
  const settings = (await request(reopenedId, 'workbench')).word;
  assert.equal(settings.trackChanges, true);
  assert.equal(settings.evenAndOddHeaders, true);
  assert.ok(settings.revisions.some(revision => revision.type === 'insert' && revision.text.includes(strictPageStoryText.revision.trim())));
  const schema = await request(reopenedId, 'word-schema-validation');
  assert.deepEqual([schema.family, schema.invalidParts, schema.issueCount], ['strict', 0, 0], JSON.stringify(schema));
  await evaluate(`${ui(header(2))}.scrollIntoView({ block: 'center' })`);
  await shot('docx-37-strict-page-stories-reopened');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-37-strict-page-stories-desktop.docx'));
  await toggleMax(false);
  passed('DOCX-E252','DOCX-V513','DOCX-V519');
}
