import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { createDocxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const name = 'docx-22-relay-cabinet-stories.docx';
const fixtures = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'docx');
const output = process.argv[3] && resolve(process.argv[3]);

test('DOCX agent reads scoped live AST selections and writes the same selections through save and reopen', async () => {
  const temporary = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-docx-agent-read-')));
  const project = join(temporary, 'Project');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(temporary, 'Home');
  const target = join(project, name);
  copyFileSync(join(fixtures, name), target);
  const original = readFileSync(target);
  const tree = new RunningTree(join(temporary, 'runtime'));
  try {
    const workspace = await tree.dispatch('workspace.add', { name: 'Relay cabinet', path: project });
    const scope = { workspace: workspace.id };
    const open = () => tree.dispatch('document.open', { ...scope, path: target });
    let { id } = await open();
    await tree.dispatch('document.mode', { id, edit: true });
    const invoke = async (tool, input) => {
      let reply = await tree.dispatch('tool.invoke', { ...scope, name: tool, input: { id, ...input } });
      if (reply.detailResource) reply = JSON.parse(tree.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true);
      return JSON.parse(reply.text);
    };
    const read = word => invoke('document_read', word === undefined ? {} : { word });
    const overview = await read({ scope: 'overview', limit: 1 });
    assert.equal(overview.document.id, id);
    assert.equal(overview.content.kind, 'docx.ast-selection');
    assert.equal(overview.content.word.total, 2);
    assert.equal(overview.content.word.items[0].id, 'word:section:0');
    assert.equal(overview.content.word.nextOffset, 1);
    assert.deepEqual(Object.keys(overview.content).sort(), ['kind', 'word']);
    const second = (await read({ scope: 'overview', offset: overview.content.word.nextOffset })).content.word.items[0];
    assert.equal(second.id, 'word:section:1');
    assert.equal(second.footers[0].inherited, true);
    assert.match(second.footers[0].preview, /Service records/);

    const outline = (await read({ scope: 'outline', limit: 1 })).content.word;
    assert.equal(outline.items[0].preview, 'Inspection Overview');
    assert.equal(outline.items[0].sectionId, 'word:section:0');
    const nextHeading = (await read({ scope: 'outline', offset: outline.nextOffset, limit: 1 })).content.word.items[0];
    assert.equal(nextHeading.preview, 'Scope');
    assert.notEqual(outline.items[0].id, nextHeading.id);

    const body = (await read({ scope: 'body', limit: 1 })).content.word;
    const originalHeading = (await read({ scope: 'paragraph', id: outline.items[0].id })).content.word;
    assert.equal(originalHeading.text, outline.items[0].preview);
    const section = (await read({ scope: 'section', id: second.id })).content.word;
    assert.equal(section.section.id, second.id);
    const table = section.items.find(block => block.type === 'table');
    assert.ok(table?.id);
    const grid = (await read({ scope: 'table', id: table.id, limit: 1 })).content.word;
    assert.equal(grid.table.id, table.id);
    assert.ok(grid.total > 1);
    assert.equal(grid.nextOffset, 1);
    const [cell, neighbor] = grid.items[0].cells;
    assert.equal(cell.column, 1);
    assert.equal(neighbor.column, 2);
    const cellView = (await read({ scope: 'cell', id: cell.id })).content.word;
    assert.equal(cellView.sectionId, second.id);
    assert.equal(cellView.cellId, cell.id);
    const paragraphId = cellView.items[0].id;
    const targetText = 'Lock 😀 before [ref].';
    await tree.dispatch('document.command', { id, revision: overview.document.revision, command: {
      kind: 'word.setParagraph', paragraphId, runs: [{ text: targetText }],
    } });
    assert.deepEqual(readFileSync(target), original);

    const match = await read({ scope: 'search', query: '[REF]' });
    assert.equal(match.document.revision, overview.document.revision + 1);
    assert.equal(match.content.word.items.length, 1);
    const hit = match.content.word.items[0];
    assert.deepEqual({ paragraphId: hit.paragraphId, cellId: hit.cellId, tableId: hit.tableId },
      { paragraphId, cellId: cell.id, tableId: table.id });
    assert.equal(targetText.slice(hit.startOffset, hit.endOffset), '[ref]');
    const firstChunk = (await read({ scope: 'paragraph', id: paragraphId, limit: 6 })).content.word;
    assert.equal(firstChunk.text, 'Lock ');
    assert.equal(firstChunk.nextOffset, 5);
    const emoji = (await read({ scope: 'paragraph', id: paragraphId, offset: firstChunk.nextOffset, limit: 2 })).content.word;
    assert.equal(emoji.text, '😀');
    assert.equal(emoji.nextOffset, 7);
    assert.equal(emoji.runs[0].startOffset, 5);
    assert.equal(emoji.runs[0].endOffset, 7);
    assert.notEqual(emoji.runs[0].italic, true);
    await assert.rejects(read({ scope: 'paragraph', id: paragraphId, offset: 6 }), /位于字符中间/u);

    const command = { kind: 'document.batch', commands: [
      { kind: 'word.setRunFormat', paragraphId, startOffset: hit.startOffset, endOffset: hit.endOffset, format: { italic: true } },
      { kind: 'word.mergeTableCells', tableId: table.id, startCellId: cell.id, endCellId: neighbor.id },
    ] };
    await assert.rejects(invoke('document_edit', { revision: overview.document.revision, command }), /读取当前文档版本/u);
    await invoke('document_edit', { revision: match.document.revision, command });
    const current = await read({ scope: 'paragraph', id: paragraphId });
    assert.equal(current.document.revision, match.document.revision + 1);
    assert.equal(current.content.word.runs.find(run => run.text === '[ref]').italic, true);
    const column = (await read({ scope: 'table', id: table.id, column: 2, limit: 1 })).content.word;
    assert.deepEqual(column.items[0].cells.map(item => [item.id, item.column, item.colSpan]), [[cell.id, 1, 2]]);
    await assert.rejects(read({ scope: 'cell', id: neighbor.id }), /当前 Word AST 中没有 cell 节点/u);
    await assert.rejects(invoke('document_edit', { revision: current.document.revision, command: {
      kind: 'word.setTableCellProperties', tableId: table.id, cellId: neighbor.id, properties: { verticalAlign: 'center' },
    } }), /DOCX table cell was not found/u);
    const preview = await tree.dispatch('document.preview', { id });
    const previewTable = preview.content.word.blocks.find(block => block.id === table.id);
    assert.equal(preview.document.revision, current.document.revision);
    assert.equal(previewTable.rows[0].cells[0].blocks[0].runs.find(run => run.text === '[ref]').italic, true);
    const full = await read();
    assert.equal(full.content.word.blocks[0].id, body.items[0].id);
    assert.equal(full.document.revision, current.document.revision);

    await tree.dispatch('document.save', { id });
    const bytes = readFileSync(target);
    const savedParts = unzipSync(bytes);
    const sourceParts = unzipSync(original);
    assert.deepEqual(savedParts[second.footers[0].partPath], sourceParts[second.footers[0].partPath]);
    const originalSchema = await createDocxDocumentSession(name, original).validateSchema();
    const savedSchema = await createDocxDocumentSession(name, bytes).validateSchema();
    assert.deepEqual(savedSchema.issues, originalSchema.issues);
    const beforeClose = id;
    await tree.dispatch('document.discard', { id });
    ({ id } = await open());
    assert.notEqual(id, beforeClose);
    const reopened = await read({ scope: 'paragraph', id: paragraphId });
    assert.equal(reopened.document.id, id);
    assert.equal(reopened.content.word.text, targetText);
    assert.equal(reopened.content.word.runs.find(run => run.text === '[ref]').italic, true);
    if (output) {
      mkdirSync(output, { recursive: true });
      copyFileSync(target, join(output, 'docx-22-agent-selection-saved-reopened.docx'));
    }
  } finally {
    await tree.close();
    rmSync(temporary, { recursive: true, force: true });
  }
});
