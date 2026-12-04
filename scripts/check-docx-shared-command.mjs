import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { createDocxDocumentSession as readNative } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { sharedCommandFixtures, fullText, selectedText, wordFormatCommand } from './docx-shared-command-cases.mjs';

const fixtures = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'docx');
const [sample] = sharedCommandFixtures;
const output = process.argv[3] && resolve(process.argv[3]);

test('DOCX-E025 uses the same revisioned native Word model for editor and tool commands', async () => {
  const temporary = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-word-command-')));
  const project = join(temporary, 'Project');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(temporary, 'Home');
  const target = join(project, sample);
  copyFileSync(join(fixtures, sample), target);
  const tree = new RunningTree(join(temporary, 'runtime'));
  try {
    const workspace = await tree.dispatch('workspace.add', { name: 'Word testing project', path: project });
    const scope = { workspace: workspace.id };
    const { id } = await tree.dispatch('document.open', { ...scope, path: target });
    await tree.dispatch('document.mode', { id, edit: true });
    const initial = await tree.dispatch('document.preview', { id });
    const paragraph = initial.content.word.blocks.find(block => block.text === fullText);
    await tree.dispatch('document.command', { id, revision: initial.document.revision, command: wordFormatCommand(paragraph.id, { bold: true }) });

    async function toolRead() {
      let reply = await tree.dispatch('tool.invoke', { ...scope, name: 'document_read', input: { id } });
      if (reply.detailResource) reply = JSON.parse(tree.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true);
      return JSON.parse(reply.text);
    }
    const bold = await toolRead();
    assert.equal(bold.document.id, id);
    assert.equal(bold.content.word.blocks.find(block => block.id === paragraph.id).runs.find(run => run.text === selectedText).bold, true);

    const revision = bold.document.revision;
    const operation = { ...scope, name: 'document_edit', input: { id, revision, command: wordFormatCommand(paragraph.id, { italic: true }) } };
    await assert.rejects(tree.dispatch('tool.invoke', { ...operation, input: { id, command: {} } }), /有效的 kind/u);
    const changed = await tree.dispatch('tool.invoke', operation);
    assert.equal(changed.value.id, id);
    assert.equal(changed.value.cursor, 2);
    const current = await tree.dispatch('document.preview', { id });
    const actual = current.content.word.blocks.find(block => block.id === paragraph.id).runs.find(run => run.text === selectedText);
    assert.equal(actual.bold, true);
    assert.equal(actual.italic, true);
    assert.equal(current.document.revision, revision + 1);
    await assert.rejects(tree.dispatch('tool.invoke', operation), /读取当前文档版本/u);

    await tree.dispatch('document.save', { id });
    const bytes = readFileSync(target);
    const reopened = readNative(sample, bytes);
    const selected = reopened.ast().word.blocks.find(block => block.text === fullText).runs.find(run => run.text === selectedText);
    assert.ok(selected.bold && selected.italic);
    assert.match(reopened.readPart('word/document.xml').toString(), /<w:rPr><w:b\/><w:bCs\/><w:i\/><w:iCs\/><\/w:rPr><w:t>Pilot valve/u);
    assert.equal((await reopened.validateSchema()).issueCount, 0);
    if (output) {
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, 'docx-83-native-agent-editor.docx'), bytes);
    }
  } finally {
    await tree.close();
    rmSync(temporary, { recursive: true, force: true });
  }
});
