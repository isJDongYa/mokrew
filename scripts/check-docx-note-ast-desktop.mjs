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
import { installed } from './document-check.mjs';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-12-footnotes-across-pages.docx';
export const noteAstFixtures = [name];

export async function checkDocxNoteAst({ activeDocument, evaluate, hit, host, openOffice, passed, project,
  reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, until }) {
  const q = JSON.stringify;
  const file = join(project, name);
  const original = readFileSync(file);
  const paper = '.office-page';
  const noteBodies = '.document-body .word-page-notes';
  const marker = (kind, id) => `a[data-word-note-ref="${kind}:${id}"]`;
  const backlink = (kind, id) => `a[data-word-note-back="${kind}:${id}"]`;
  const revisedRule = 'Calibration verification continued';
  const retainedText = 'Approved supplemental calibration';
  const endText = 'The archive holds the calibration certificate.';
  const transientText = 'Temporary calibration note.';
  const retained = '.word-note-entry:has(' + backlink('footnote', '4') + ')';
  const scroll = selector => evaluate('document.querySelector(' + q(selector) + ').scrollIntoView({block:"center"})');
  const view = id => host.runtime.dispatch('document.preview', { id });
  const snapshot = () => view(activeId);
  const references = kind => evaluate(`[...document.querySelectorAll(${q(`.document-body a[data-word-note-ref^="${kind}:"]`)})]
    .map(node => [node.dataset.wordNoteRef, node.textContent])`);
  const textAt = (selector, phrase) => evaluate(`document.querySelector(${q(selector)})?.textContent.includes(${q(phrase)})`);
  const rendered = (selector, phrase) => until(() => textAt(selector, phrase), 'Render note content: ' + phrase);

  await resize(1680, 1020);
  await openOffice(name, paper);
  const activeId = await activeDocument();
  const { content } = await snapshot();
  const applyBatch = async commands => {
    const latest=await snapshot();
    await host.runtime.dispatch('document.command', { id:activeId, revision:latest.document.revision,
      command:{kind:'document.batch',commands} });
    assert.equal((await snapshot()).document.revision,latest.document.revision+1);
  };
  await until(async () => (await references('footnote')).length === 2, 'Paint both authored footnote anchors');
  assert.deepEqual(await references('footnote'), [['footnote:1', '1'], ['footnote:2', '2']]);
  await hit('Enable DOCX editor', 'button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean(document.querySelector(".document-body[data-word-paper-editor]"))'),'The document is in paper edit mode');

  const paragraph = text => {
    const target = content.word.blocks.find(node => node.text?.startsWith(text));
    assert.ok(target, text);
    return target.id;
  };
  await applyBatch([
    { kind: 'word.insertNote', paragraphId: paragraph('Calibration log'), offset: 5, noteType: 'footnote', text: transientText },
    { kind: 'word.insertNote', paragraphId: paragraph('END-OF-MAIN-STORY.'), offset: 6, noteType: 'footnote', text: 'Draft supplemental calibration' },
    { kind: 'word.insertNote', paragraphId: paragraph('Close the calibration'), offset: 5, noteType: 'endnote', text: endText },
    { kind: 'word.updateNoteSpecialStory', noteType: 'footnote', storyKind: 'continuation-separator', text: revisedRule },
  ]);
  await rendered(retained, 'Draft supplemental calibration');
  await rendered('.word-note-entry:has(' + backlink('footnote', '3') + ')', transientText);
  await rendered('.word-note-entry:has(' + backlink('endnote', '1') + ')', endText);
  assert.deepEqual(await references('footnote'), [['footnote:3', '1'], ['footnote:1', '2'], ['footnote:2', '3'], ['footnote:4', '4']]);
  await applyBatch([
    { kind: 'word.deleteNote', noteType: 'footnote', noteId: '3' },
    { kind: 'word.updateNote', noteType: 'footnote', noteId: '4', text: retainedText },
  ]);
  await rendered(retained, retainedText);
  assert.deepEqual(readFileSync(file), original);

  const layout = () => evaluate(`(() => {
    const surface = document.querySelector('.document-body');
    const pages = [...surface.querySelectorAll('.office-page')];
    const continuation = [...surface.querySelectorAll('[data-word-footnote-continuation]')];
    const short = surface.querySelector('[data-word-note-back="footnote:1"]');
    const long = surface.querySelector('[data-word-note-back="footnote:2"]');
    if (!short || !long) return undefined;
    const pageNumber = node => Number(node.closest('.office-page').dataset.documentPage);
    const entry = [long.closest('.word-note-entry'), ...continuation];
    const noteText = entry.map(node => node.querySelector('.word-note-content').textContent).join('');
    return {
      pages: pages.length,
      shortOnReference: pageNumber(short) === pageNumber(surface.querySelector('[data-word-note-ref="footnote:1"]')),
      longOnReference: pageNumber(long) === pageNumber(surface.querySelector('[data-word-note-ref="footnote:2"]')),
      continuation: continuation.map(node => {
        const separator = node.parentElement.querySelector('[data-word-note-separator="continuation-separator"]');
        const line = separator?.querySelector('.word-note-rule');
        return { page: pageNumber(node), text: separator?.textContent, width: line?.getBoundingClientRect().width ?? 0 };
      }),
      overlaps: pages.some(page => {
        const region = page.querySelector('.word-page-notes');
        return region && Array.from(page.children).some(node =>
          !node.matches('.word-page-story, .word-page-notes') && node.getBoundingClientRect().bottom > region.getBoundingClientRect().top + 1);
      }),
      labels: [...noteText.matchAll(/calibration-(\\d{3})/gu)].map(match => Number(match[1])),
      fullNote: ['START-OF-LONG-NOTE.', 'END-OF-LONG-PARAGRAPH.', 'Continuation paragraph 5.', 'END-OF-LONG-NOTE.']
        .every(text => noteText.includes(text)),
      oneBacklink: surface.querySelectorAll('[data-word-note-back="footnote:2"]').length === 1,
    };
  })()`);
  const phases=[];
  const verifyPage = async () => {
    await rendered(retained, retainedText);
    await rendered('.word-note-entry:has(' + backlink('endnote', '1') + ')', endText);
    assert.deepEqual(await references('footnote'), [['footnote:1', '1'], ['footnote:2', '2'], ['footnote:4', '3']]);
    assert.ok(!await evaluate(`document.querySelector(${q('.document-body')}).textContent.includes(${q(transientText)})`));
    const result = await until(async () => {
      const next = await layout();
      return next?.continuation?.length > 2 && next.continuation.every(item => item.text === revisedRule) ? next : undefined;
    }, 'Render the complete continuation across multiple physical pages');
    assert.ok(result.pages > 5 && result.shortOnReference && result.longOnReference && result.oneBacklink);
    assert.ok(!result.overlaps && result.fullNote);
    assert.deepEqual(result.labels, Array.from({ length: 108 }, (_, index) => index + 1));
    assert.ok(result.continuation.every(({ width, page }, index) => width > 400
      && (index === 0 || page === result.continuation[index - 1].page + 1)));
    phases.push(result);
  };
  await verifyPage();
  const prefix='前文核对记录。'.repeat(12);
  const beforeParagraph=content.word.blocks[1];
  const leading='p[data-paragraph="'+beforeParagraph.id+'"]';
  await applyBatch([{kind:'word.editTextSelection',paragraphId:beforeParagraph.id,startOffset:0,endOffset:0,text:prefix}]);
  await rendered(leading,prefix);
  await verifyPage();
  for (const direction of ['undo','redo','undo']) {
    await host.runtime.dispatch('document.command',{id:activeId,direction});
    await until(async()=>Boolean(await textAt(leading,prefix))===(direction==='redo'),'preceding edit '+direction);
    await verifyPage();
  }
  assert.deepEqual(phases[0],phases[2]);
  assert.deepEqual(phases[1],phases[3]);
  assert.deepEqual(phases[0],phases[4]);
  await scroll(noteBodies + ' [data-word-note-separator="continuation-separator"]');
  await shot('docx-12-note-ast-continuation-before-save');
  await saveDocument();

  const parts = unzipSync(readFileSync(file));
  const { parseOoxmlXml, findOoxmlElements, getOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
  const { OOXML_NAMESPACE } = await installed('document/dist/opc/ooxml/namespaces.js');
  const ns = OOXML_NAMESPACE.wordprocessingml;
  const nodes = (path, name) => findOoxmlElements(parseOoxmlXml(Buffer.from(parts[path]).toString(), path), ns, name);
  const idOf = node => getOoxmlAttribute(node, ns, 'id');
  const referencesOnDisk = nodes('word/document.xml', 'footnoteReference').map(idOf);
  assert.deepEqual(referencesOnDisk, ['1', '2', '4']);
  const textOf = note => findOoxmlElements(note, ns, 't')
    .flatMap(run => run.children.filter(child => child.kind === 'text').map(child => child.value)).join('');
  const footnotes = nodes('word/footnotes.xml', 'footnote');
  assert.ok(footnotes.every(note => idOf(note) !== '3' && !textOf(note).includes('Temporary calibration note')));
  assert.deepEqual(footnotes.filter(note => idOf(note) === '4').map(textOf), [retainedText]);
  const endnotes = nodes('word/endnotes.xml', 'endnote');
  assert.deepEqual(endnotes.filter(note => idOf(note) === '1').map(textOf), [endText]);
  await reopenSavedOffice(name, paper);
  await verifyPage();
  await hit('Follow the retained note reference', marker('footnote', '4'));
  assert.equal(await evaluate('document.activeElement.dataset.wordNoteBack'), 'footnote:4');
  await hit('Return to the exact retained reference', backlink('footnote', '4'));
  assert.equal(await evaluate('document.activeElement.dataset.wordNoteRef'), 'footnote:4');
  await scroll(noteBodies + ' [data-word-note-separator="continuation-separator"]');
  await shot('docx-12-note-ast-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples,'k193-continuation.json'),JSON.stringify(phases,null,2));
    copyFileSync(file, join(savedChecklistSamples, 'docx-12-notes-ast-reopened.docx'));
  }
  await toggleMax(false);
  await resize(1280, 900);
  passed('DOCX-E205', 'DOCX-E206', 'DOCX-C023', 'DOCX-R017', 'DOCX-R416', 'DOCX-R045', 'DOCX-R046', 'DOCX-V016', 'DOCX-V109');
}
