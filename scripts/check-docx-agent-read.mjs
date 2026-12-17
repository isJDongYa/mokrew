import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { readOfficeSelection } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/reference-selection.js';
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
    assert.deepEqual(overview.source, { kind: 'session', id, revision: overview.document.revision });
    const cursor = overview.content.word.nextCursor;
    assert.ok(cursor);
    const next = await read({ scope: 'overview', cursor, limit: 1 });
    assert.equal(next.content.word.items[0].id, 'word:section:1');
    await assert.rejects(read({ scope: 'outline', cursor }), /续读/u);
    await assert.rejects(read({ scope: 'overview', cursor, offset: 1 }), /续读/u);
    const savedRead = async word => {
      let reply = await tree.dispatch('tool.invoke', { ...scope, name: 'document_read', input: { path: target, word } });
      if (reply.detailResource) reply = JSON.parse(tree.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true);
      return JSON.parse(reply.text);
    };
    await assert.rejects(savedRead({ scope: 'overview', cursor }), /续读/u);
    const regions = await read({ scope: 'stories' });
    assert.ok(regions.content.word.items.length > 1);
    assert.equal(overview.content.kind, 'docx.ast-selection');
    assert.equal(overview.content.word.total, 2);
    assert.equal(overview.content.word.items[0].id, 'word:section:0');
    assert.equal(overview.content.word.nextOffset, 1);
    assert.deepEqual(Object.keys(overview.content).sort(), ['kind', 'word']);
    const second = (await read({ scope: 'overview', offset: overview.content.word.nextOffset })).content.word.items[0];
    assert.equal(second.id, 'word:section:1');
    assert.equal(second.footers[0].inherited, true);
    assert.match(second.footers[0].preview, /Service records/);

    const sourcePage = await read({ scope: 'package', limit: 1 });
    assert.equal(sourcePage.document.revision, overview.document.revision);
    assert.equal(sourcePage.content.word.standard.profile, 'transitional');
    assert.equal(sourcePage.content.word.nextOffset, 1);
    const sourcePart = (await read({ scope: 'package', id: 'word/document.xml' })).content.word;
    assert.equal(sourcePart.part.representation, 'xml-ast');
    assert.deepEqual(sourcePart.items, []);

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
    await assert.rejects(read({ scope: 'overview', cursor }), /续读/u);
    const persisted = await savedRead({ scope: 'paragraph', id: paragraphId });
    assert.equal(persisted.source.kind, 'saved');
    assert.ok(persisted.source.version);
    assert.notEqual(persisted.content.word.text, targetText);
    assert.equal((await read({ scope: 'paragraph', id: paragraphId })).content.word.text, targetText);
    assert.deepEqual(readFileSync(target), original);
    const reference = (anchor,materialize=true) => readOfficeSelection(async request=>{
      assert.equal(request.view,'word-reference-selection');
      return (await tree.dispatch('document.preview',{id,...request})).content;
    },{format:'docx',...anchor},materialize);
    const span = (from,to)=>({start:{paragraphId,offset:from},end:{paragraphId,offset:to}});
    assert.equal(await reference(span(0,targetText.length)),targetText);
    assert.equal(await reference(span(5,7)),'😀');
    await assert.rejects(reference(span(5,6)),/选区已失效/);
    assert.equal(await reference({nodes:[cell.id],tableId:table.id}),targetText);
    assert.equal(await reference(span(0,targetText.length),false),undefined);
    await assert.rejects(reference({nodes:['absent']}),/选区已失效/);
    await assert.rejects(invoke('document_read',{view:'workbench'}),/word|AST/);
    await assert.rejects(invoke('document_read',{word:{scope:'body'},pdf:{scope:'overview'}}),/格式一致/);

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

    const format = { italic: true, underlineStyle: 'double', underlineColor: '#0070C0', highlightName: 'yellow',
      capitalization: 'small-caps', characterSpacing: 1.5, kerning: 9, scaling: 85, position: -2 };
    function checkAppearance(word) {
      const reference = word.runs.find(run => run.text === '[ref]');
      for (const [key, expected] of Object.entries(format)) assert.equal(reference[key], expected, key);
      assert.equal(word.runs.find(run => run.text.includes('Lock')).underlineColor, undefined);
    }
    const command = { kind: 'document.batch', commands: [
      { kind: 'word.setRunFormat', paragraphId, startOffset: hit.startOffset, endOffset: hit.endOffset, format },
      { kind: 'word.mergeTableCells', tableId: table.id, startCellId: cell.id, endCellId: neighbor.id },
    ] };
    await assert.rejects(invoke('document_edit', { revision: overview.document.revision, command }), /读取当前文档版本/u);
    const write = { revision: match.document.revision, command, requestId: 'format-and-merge-once' };
    const receipt = await invoke('document_edit', write);
    assert.deepEqual(await invoke('document_edit', write), receipt);
    assert.equal(receipt.change.requestId, write.requestId);
    assert.equal(receipt.change.baseRevision, write.revision);
    assert.equal(receipt.change.origin, 'agent');
    assert.ok(receipt.change.changedParts.includes('word/document.xml'));
    await assert.rejects(invoke('document_edit', { ...write, command:command.commands[0] }), /请求 ID/u);
    const current = await read({ scope: 'paragraph', id: paragraphId });
    assert.equal(current.document.revision, match.document.revision + 1);
    checkAppearance(current.content.word);
    const column = (await read({ scope: 'table', id: table.id, column: 2, limit: 1 })).content.word;
    assert.deepEqual(column.items[0].cells.map(item => [item.id, item.column, item.colSpan]), [[cell.id, 1, 2]]);
    await assert.rejects(read({ scope: 'cell', id: neighbor.id }), /当前 Word AST 中没有 cell 节点/u);
    await assert.rejects(invoke('document_edit', { revision: current.document.revision, command: {
      kind: 'word.setTableCellProperties', tableId: table.id, cellId: neighbor.id, properties: { verticalAlign: 'center' },
    } }), /DOCX table cell was not found/u);
    const preview = await tree.dispatch('document.preview', { id });
    const previewTable = preview.content.word.blocks.find(block => block.id === table.id);
    assert.equal(preview.document.revision, current.document.revision);
    checkAppearance(previewTable.rows[0].cells[0].blocks[0]);
    const full = await read();
    assert.equal(full.content.word.blocks[0].id, body.items[0].id);
    const [liveOverview, liveOutline] = await Promise.all([read({scope:'overview'}),read({scope:'outline'})]);
    assert.equal(full.content.word.partial,true);
    assert.equal(full.content.word.scope,'overview');
    assert.deepEqual(full.content.word.sections,liveOverview.content.word.items);
    assert.deepEqual(full.content.word.outline,liveOutline.content.word.items);
    assert.equal(full.content.word.blockCount,preview.content.word.blocks.length);
    assert.equal(full.content.word.sections.length,preview.content.word.sections.length);
    assert.equal(full.content.word.blocks[0].text,preview.content.word.blocks[0].text);
    assert.deepEqual(full.source,liveOverview.source);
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
    checkAppearance(reopened.content.word);
    if (output) {
      mkdirSync(output, { recursive: true });
      copyFileSync(target, join(output, 'docx-22-agent-selection-saved-reopened.docx'));
    }
  } finally {
    await tree.close();
    rmSync(temporary, { recursive: true, force: true });
  }
});

test('DOCX agent locates six sets of AST objects and edits and reopens them by revision', async () => {
  const temporary = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-docx-agent-objects-')));
  const project = join(temporary, 'Project');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(temporary, 'Home');
  const tree = new RunningTree(join(temporary, 'runtime'));
  try {
    const workspace = (await tree.dispatch('workspace.add', { name: 'Word objects', path: project })).id;
    const cases = [
      { name: 'docx-45-pressure-trends-during-drawdown.docx', scope: 'charts', select: item => item.drawingId === '11',
        edit(item) { return { kind: 'word.updateChart', drawingId: item.id, title: 'Pressure check by Agent' }; },
        checkBefore(view) {
          assert.equal(view.items[0].valueFormula, "'Review Data'!$B$2:$B$4");
          assert.deepEqual(view.items[0].values, [42, 39, 52]);
          assert.equal(view.nextOffset, 1);
          assert.equal(view.chart.workbook.kind, 'embedded');
        },
        checkAfter: view => assert.equal(view.chart.title, 'Pressure check by Agent') },
      { name: 'docx-76-xml-control-mapping.docx', scope: 'controls', select: item => item.title === 'Dispatch reference',
        edit(item) { return { kind: 'word.updateContentControl', contentControlId: item.id, value: 'Agent dispatch 76' }; },
        checkBefore: view => assert.equal(view.control.binding.xpath, '/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]'),
        checkAfter(view) {
          assert.equal(view.control.text, 'Agent dispatch 76');
          assert.equal(view.control.binding.value, 'Agent dispatch 76');
        } },
      { name: 'docx-18-named-style-inheritance.docx', scope: 'styles', select: item => item.id === 'TransferNote',
        edit(item) { return { kind: 'word.updateStyle', styleId: item.id, basedOn: 'ReleaseBase', runFormat: { color: '#23536A' } }; },
        checkBefore: view => assert.notEqual(view.style.basedOn, 'ReleaseBase'),
        checkAfter(view) {
          assert.equal(view.style.basedOn, 'ReleaseBase');
          assert.equal(view.style.runFormat.color, '#23536A');
        } },
      { name: 'docx-55-canal-operation-smartart.docx', scope: 'diagrams', limit: 8, select: item => item.drawingId === '1',
        edit(item, view) { return { kind: 'word.updateDiagram', drawingId: item.id,
          nodes: [{ id: view.items.find(node => node.text === 'Gate review').id, text: 'Gate checked' }] }; },
        checkBefore(view) {
          const gate = view.items.find(node => node.text === 'Gate review');
          assert.equal(gate.parentId, view.items.find(node => node.type === 'document').id);
          assert.equal(gate.order, 1);
        },
        checkAfter: view => assert.ok(view.items.some(node => node.text === 'Gate checked' && node.order === 1)) },
      { name: 'docx-27-spillway-relay-comment-threads.docx', scope: 'comments', limit: 8, select: item => item.id === '42',
        edit(item) { return { kind: 'word.replyComment', commentId: item.id, author: 'Agent Reviewer', text: 'Reviewed via AST.' }; },
        checkBefore: view => assert.ok(view.items.some(reply => reply.id === '43' && reply.replyToCommentId === '42')),
        checkAfter: view => assert.ok(view.items.some(reply => reply.text === 'Reviewed via AST.' && reply.replyToCommentId === '42')) },
      { name: 'docx-65-mail-merge-letters.docx', scope: 'fields', select: item => item.instruction === 'MERGEFIELD Recipient',
        edit(item) { return { kind: 'word.updateField', fieldId: item.id, instruction: 'MERGEFIELD Family' }; },
        checkBefore(view) {
          assert.equal(view.field.representation, 'simple');
          assert.equal(view.field.result, 'Previous recipient');
          assert.ok(view.field.paragraphId);
        },
        checkAfter: view => assert.equal(view.field.instruction, 'MERGEFIELD Family') },
    ];
    for (const entry of cases) {
      const path = join(project, entry.name);
      const original = readFileSync(join(fixtures, entry.name));
      copyFileSync(join(fixtures, entry.name), path);
      const open = () => tree.dispatch('document.open', { workspace, path });
      let { id } = await open();
      await tree.dispatch('document.mode', { id, edit: true });
      const invoke = async (name, args) => {
        let reply = await tree.dispatch('tool.invoke', { workspace, name, input: { id, ...args } });
        if (reply.detailResource) reply = JSON.parse(tree.resources.bytes(reply.detailResource).toString());
        assert.equal(reply.ok, true);
        return JSON.parse(reply.text);
      };
      const read = selectors => invoke('document_read', { word: { scope: entry.scope, ...selectors } });
      let offset = 0;
      let summary;
      while (offset !== undefined && !summary) {
        const { content } = await read({ offset, limit: 8 });
        summary = content.word.items.find(entry.select);
        offset = content.word.nextOffset;
      }
      assert.ok(summary?.id, entry.name);
      const before = await read({ id: summary.id, limit: entry.limit ?? 1 });
      entry.checkBefore(before.content.word);
      await invoke('document_edit', { revision: before.document.revision, command: entry.edit(summary, before.content.word) });
      const after = await read({ id: summary.id, limit: entry.limit ?? 1 });
      assert.equal(after.document.revision, before.document.revision + 1);
      entry.checkAfter(after.content.word);
      assert.deepEqual(readFileSync(path), original);
      await tree.dispatch('document.save', { id });
      await tree.dispatch('document.discard', { id });
      ({ id } = await open());
      entry.checkAfter((await read({ id: summary.id, limit: entry.limit ?? 1 })).content.word);
      if (output) {
        mkdirSync(output, { recursive: true });
        copyFileSync(path, join(output, 'agent-' + entry.name));
      }
    }
  } finally {
    await tree.close();
    rmSync(temporary, { recursive: true, force: true });
  }
});
