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
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { relayPageStoryFixture, strictPageStoryFixture } from './docx-page-story-cases.mjs';

const cases = [
  { name: relayPageStoryFixture, family: 'transitional', part: 'word/document.xml', sectionCount: 2,
    text: 'Relay Cabinet Service Record', prefix: 'Relay', color: '#000000', next: 'This record documents relay cabinet checks' },
  { name: strictPageStoryFixture, family: 'strict', part: 'brief.xml', sectionCount: 1,
    text: 'Canal Service Notice', prefix: 'Canal', color: undefined, next: 'Inspection window: east canal' },
];
export const evidenceFixtures = cases.map(({ name }) => name);
const paragraphId = 'word:para:E0000000';
const editedColor = '#C45130';
const renderedColor = 'rgb(196, 81, 48)';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');

export async function checkDocxEvidence({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate,
  until, hit, passed, shot, toggleMax, resize, project, savedChecklistSamples, host, tree }) {
  const module = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)).href);
  const [{ readOoxmlArchive }, { parseDocxDocumentAst }] = await Promise.all([
    module('document/dist/opc/opc/package.js'), module('growth.document.docx/dist/engine/docxRuntime/parser/document.js'),
  ]);
  const sourceCommit = () => execFileSync('git', ['rev-parse', 'HEAD'], { encoding: 'utf8' }).trim();
  const build = {
    commit: sourceCommit(),
    treeLockSha256: hash(readFileSync(join(tree, 'tree-lock.json'))),
    node: process.version,
    entry: [process.execPath, ...process.argv.slice(1)],
    environment: Object.fromEntries(['MOKREW_DOCUMENT_CHECKLIST', 'MOKREW_DOCX_SCENARIO', 'MOKREW_TEST1_DIR',
      'MOKREW_TEST_SCREENSHOTS', 'MOKREW_CHECKLIST_SAVED'].map(key => [key, process.env[key]])),
  };
  const report = { build, stages: [] };
  const stageIds = ['DOCX-V503', 'DOCX-V504', 'DOCX-V505', 'DOCX-V506', 'DOCX-V507'];
  const native = (name, bytes) => parseDocxDocumentAst(readOoxmlArchive(bytes), name);
  const visiblePaper = '.document-body .office-page[data-document-page="1"]';
  const dispatch = (name, parameters) => host.runtime.dispatch(name, parameters);
  const selection = async id => (await dispatch('document.preview', { id, view: 'word-agent-ast',
    selector: { scope: 'paragraph', id: paragraphId } })).content.word;
  const currentRun = run => ({ text: run.text, color: run.color ?? null });
  async function rendered(expected) {
    let result;
    const selector = visiblePaper + ' [data-paragraph=' + JSON.stringify(paragraphId) + ']';
    try {
      await until(async () => {
        result = await evaluate(`(() => {
          const node = document.querySelector(${JSON.stringify(selector)});
          if (!node) return null;
          const spans = [...node.querySelectorAll('span')];
          const first = spans.find(span => span.textContent === ${JSON.stringify(expected.prefix)}
            && getComputedStyle(span).color === ${JSON.stringify(renderedColor)});
          if (!first) return { text: node.innerText, spans: spans.slice(0, 10).map(span => [span.textContent, getComputedStyle(span).color]) };
          const run = first.getBoundingClientRect();
          const page = node.closest('.office-page').getBoundingClientRect();
          return { text: node.innerText.trim(), first: first.textContent, color: getComputedStyle(first).color,
            run: { x: run.x, y: run.y, width: run.width, height: run.height }, page: { x: page.x, y: page.y, width: page.width, height: page.height } };
        })()`);
        return result?.text === expected.text && result?.first === expected.prefix && result?.color === renderedColor
          && result?.run?.width > 0 && result?.run?.height > 0;
      }, 'the actual Word page paints the first AST run in the edited color');
    } catch (error) {
      throw new Error(`Word paint verification failed on ${expected.name} (${JSON.stringify(result)})`, { cause: error });
    }
    assert.ok(result.run.x >= result.page.x && result.run.y >= result.page.y);
    assert.ok(result.run.x + result.run.width <= result.page.x + result.page.width);
    assert.ok(result.run.y + result.run.height <= result.page.y + result.page.height);
    return result;
  }

  await resize(1600, 1000);
  for (const fixture of cases) {
    const file = join(project, fixture.name);
    const input = readFileSync(file);
    const initial = native(fixture.name, input);
    const title = initial.word.blocks[0];
    assert.deepEqual([initial.container.documentPart, initial.word.documentFamily, initial.word.sections.length,
      title.id, title.text, title.runs[0].color],
    [fixture.part, fixture.family, fixture.sectionCount, paragraphId, fixture.text, fixture.color]);
    assert.ok(initial.word.blocks[1].text.startsWith(fixture.next));
    const parser = { part: initial.container.documentPart, family: initial.word.documentFamily, sections: initial.word.sections.length,
      node: title.id, text: title.text, originalColor: title.runs[0].color ?? null };
    const command = { kind: 'word.setRunFormat', paragraphId, startOffset: 0, endOffset: fixture.prefix.length,
      format: { color: editedColor } };

    await openOffice(fixture.name, visiblePaper);
    const id = await activeDocument();
    const original = await selection(id);
    assert.equal(original.text, title.text);
    assert.equal(original.runs[0].color, title.runs[0].color);
    await hit('edit the Word sample for evidence', 'button.document-mode[aria-label="编辑"]');
    await until(async () => (await dispatch('document.status', { id })).mode === 'edit', 'confirm native edit mode');
    const receipt = await dispatch('document.command', { id, command });
    const pending = await selection(id);
    const expected = [{ text: fixture.prefix, color: editedColor }, { text: fixture.text.slice(fixture.prefix.length), color: fixture.color ?? null }];
    assert.deepEqual(pending.runs.map(currentRun), expected);
    assert.notDeepEqual(pending.runs.map(currentRun), original.runs.map(currentRun));
    assert.deepEqual(readFileSync(file), input, 'the unsaved edit is an AST change');
    const paint = await rendered(fixture);
    const prefix = fixture.name.slice(0, 7);
    await shot(prefix + '-ast-evidence-edited');

    await saveDocument();
    const saved = readFileSync(file);
    assert.notDeepEqual(saved, input);
    const originalParts = readOoxmlArchive(input);
    const writtenParts = readOoxmlArchive(saved);
    assert.deepEqual([...writtenParts.keys()].sort(), [...originalParts.keys()].sort());
    assert.deepEqual([...writtenParts].filter(([name, bytes]) => !Buffer.from(bytes).equals(originalParts.get(name)))
      .map(([name]) => name), [fixture.part]);

    await reopenSavedOffice(fixture.name, visiblePaper);
    const reopenedId = await activeDocument();
    assert.notEqual(reopenedId, id);
    const reopened = await selection(reopenedId);
    const parsedBytes = native(fixture.name, saved);
    assert.deepEqual(parsedBytes.word.blocks[0].runs.map(currentRun), expected);
    assert.deepEqual(reopened.runs.map(currentRun), expected);
    assert.equal(reopened.id, pending.id);
    assert.equal(reopened.text, pending.text);
    await rendered(fixture);
    await shot(prefix + '-ast-evidence-reopened');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      writeFileSync(join(savedChecklistSamples, fixture.name), saved);
    }
    report.stages.push({
      fixture: '__echoink_document_fixtures__/docx/' + fixture.name,
      inputSha256: hash(input), parser, editor: { command, receipt, before: original.runs.map(currentRun), after: pending.runs.map(currentRun) },
      renderer: { ...paint, screenshots: ['desktop-' + prefix + '-ast-evidence-edited.png', 'desktop-' + prefix + '-ast-evidence-reopened.png'] },
      compiler: { savedSha256: hash(saved), changedParts: [fixture.part] },
      reopen: { id: reopenedId, initialId: id, node: reopened.id, expected, fromParser: parsedBytes.word.blocks[0].runs.map(currentRun),
        fromRendererDocument: reopened.runs.map(currentRun) },
    });
    await toggleMax(false);
  }
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'verification-stages.json'), JSON.stringify(report, null, 2) + '\n');
  passed(...stageIds);
}
