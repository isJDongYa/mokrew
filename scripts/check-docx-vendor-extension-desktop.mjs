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
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

const fixture = 'docx-98-alternate-content-text-box.docx';
export const vendorExtensionFixtures = [fixture];

const title = 'Vendor Extension Compatibility';
const boxText = 'XML TEXT BOX EXTENSION WITNESS';
const update = 'Mokrew native body edit verified.';
const paper = '.document-body .office-page[data-document-page="1"]';
const box = paper + ' .word-text-box[aria-label="文本框 1"] .word-text-box-story';
const wordPart = 'word/document.xml';
const compatibility = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const vml = 'urn:schemas-microsoft-com:vml';
const office = 'urn:schemas-microsoft-com:office:office';
const vendorParts = [
  '[Content_Types].xml', '_rels/.rels', 'docProps/app.xml', 'docProps/custom.xml', 'word/_rels/document.xml.rels',
  'customXml/item1.xml', 'customXml/_rels/item1.xml.rels', 'customXml/itemProps1.xml',
];
const xml = (parts, part) => Buffer.from(parts[part]).toString('utf8');
const vendorBlock = source => source.match(/<mc:AlternateContent\b[^>]*>[\s\S]*?<\/mc:AlternateContent>/u)?.[0];
const digest = bytes => createHash('sha256').update(bytes).digest('hex');

export async function checkDocxVendorExtension(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, host, ui, tree } = context;
  const { findOoxmlElements, getOoxmlAttribute, parseOoxmlXml } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js')).href);
  const path = join(project, fixture);
  const original = readFileSync(path);
  const source = unzipSync(original);
  assert.match(xml(source, 'docProps/app.xml'), /<Application>OOXML fixture<\/Application>/u);
  const declaration = 'xmlns:wsh="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
  assert.ok(xml(source, wordPart).includes(declaration));
  const extension = vendorBlock(xml(source, wordPart));
  assert.ok(extension);
  assert.match(extension, /<mc:Choice Requires="wsh">[\s\S]*?<wsh:wsp>[\s\S]*?<wsh:txbx>[\s\S]*?XML TEXT BOX EXTENSION WITNESS/u);
  assert.match(extension, /<mc:Fallback>[\s\S]*?<v:textbox>[\s\S]*?XML TEXT BOX EXTENSION WITNESS/u);
  assert.match(xml(source, 'word/_rels/document.xml.rels'), /Target="\.\.\/customXml\/item1\.xml"/u);
  const extensionTree = archive => {
    const choices = findOoxmlElements(parseOoxmlXml(xml(archive, wordPart)), compatibility, 'AlternateContent');
    assert.equal(choices.length, 1);
    return choices[0];
  };
  const fallbackPayload = extension => {
    const [shape] = findOoxmlElements(extension, vml, 'shape');
    const payload = Buffer.from(getOoxmlAttribute(shape, office, 'gfxdata'), 'base64');
    assert.equal(payload.subarray(0, 4).toString('hex'), '504b0304');
    return payload;
  };

  async function verifyChoice() {
    await until(() => evaluate(`(() => {
      const story = ${ui(box)};
      if (!story?.innerText.includes(${JSON.stringify(boxText)}) || story.getBoundingClientRect().width <= 100) return false;
      const frame = getComputedStyle(story.closest('.word-text-box'));
      return frame.backgroundColor === 'rgb(255, 255, 255)' && frame.borderTopColor === 'rgb(0, 0, 0)'
        && parseFloat(frame.borderTopWidth) > 0;
    })()`), 'the alternate-content modern text-box story is painted on the real Word page');
    const id = await activeDocument();
    const { content: { word } } = await host.runtime.dispatch('document.preview', { id });
    const drawings = word.blocks.filter(block => block.type === 'drawing' && block.drawingKind === 'text-box');
    assert.equal(drawings.length, 1);
    assert.equal(drawings[0].text, boxText);
    assert.equal(drawings[0].box.fill, '#FFFFFF');
    assert.equal(drawings[0].box.border, 'black');
    assert.ok(word.stories.some(story => story.kind === 'text-box'));
    return { id, word };
  }

  await resize(1536, 960);
  await openOffice(fixture, box);
  const opened = await verifyChoice();
  const first = opened.word.blocks.find(block => block.type === 'paragraph' && block.text === title);
  assert.ok(first);
  await shot('docx-98-modern-text-box');
  await hit('enter edit mode for the alternate-content file', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(paper + ' .word-text-box[data-word-text-box]') + ')'),
    'the vendor-created modern text box is exposed as a native editor target');
  await host.runtime.dispatch('document.command', { id: opened.id, command: {
    kind:'word.insertParagraph', afterParagraphId:first.id, text:update,
  } });
  await until(() => evaluate(ui(paper) + '?.innerText.includes(' + JSON.stringify(update) + ')'), 'the separate native AST body edit renders');
  const driver=localDocxDriver(context),history=[];
  for (const [action,cursor] of [['撤销',0],['重做',1]]) {
    await driver.history(action);
    await until(async()=> (await driver.status()).cursor===cursor,action+' the separate body change');
    await until(()=>evaluate(ui(paper)+'?.innerText.includes('+JSON.stringify(update)+')==='+Boolean(cursor)),action+' on paper');
    const {word}=await verifyChoice();
    assert.equal(word.blocks.filter(b=>b.type==='paragraph'&&b.text===update).length,cursor);
    const status=await driver.status();
    assert.equal(status.dirty,Boolean(cursor));
    history.push({action,cursor,revision:status.revision,textBox:boxText,dirty:status.dirty});
    await shot('docx-98-vendor-'+(cursor?'redo':'undo'));
  }
  assert.deepEqual(readFileSync(path), original);
  await saveDocument();

  const savedBytes = readFileSync(path);
  const saved = unzipSync(savedBytes);
  assert.notEqual(digest(savedBytes), digest(original));
  assert.ok(xml(saved, wordPart).includes(update) && xml(saved, wordPart).includes(declaration));
  const savedExtension = vendorBlock(xml(saved, wordPart));
  const modernChoice = value => value.match(/<mc:Choice\b[^>]*>[\s\S]*?<\/mc:Choice>/u)[0];
  assert.equal(modernChoice(savedExtension), modernChoice(extension), 'the active modern Word shape retains its authored XML bytes');
  assert.deepEqual(extensionTree(saved), extensionTree(source), 'the decoded choice and legacy fallback are unchanged');
  const fallback = fallbackPayload(extensionTree(saved));
  assert.deepEqual(fallback, fallbackPayload(extensionTree(source)), 'the legacy fallback embedded ZIP bytes are identical');
  for (const name of vendorParts) assert.deepEqual(saved[name], source[name], name + ' retains its original bytes');
  await reopenSavedOffice(fixture, box);
  const reopened = await verifyChoice();
  assert.notEqual(reopened.id, opened.id);
  assert.ok(reopened.word.blocks.some(block => block.type === 'paragraph' && block.text === update));
  await shot('docx-98-vendor-extension-reopened');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'docx-98-vendor-extension-reopened.docx'));
  const witness={ fixture: 'AlternateContent', history, sourceSha256: digest(original),
    savedSha256: digest(savedBytes), modernChoiceSha256: digest(modernChoice(savedExtension)), fallbackPayloadSha256: digest(fallback),
    legacyFallbackLexicalNormalization: extension !== savedExtension, identicalParts:vendorParts };
  driver.record('vendor-retention',null,witness);
  console.log(JSON.stringify(witness));
  passed('DOCX-V516');
  await toggleMax(false);
  await resize(1280, 900);
}
