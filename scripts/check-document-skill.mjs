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
import { installed } from './document-check.mjs';
// Exercise skill_read and the guide examples through the real model-call path.
// Only the streaming model is scripted. All files are disposable fixture copies.
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
const { RunningTree } = await installed('tree/dist/startup.js');

const fixtures = {
  docx: 'arch07-D417-d1983d44.docx', xlsx: 'arch07-X417-73b932fb.xlsx',
  pptx: 'arch07-P417-8c10f25f.pptx', pdf: 'arch07-R417-6664a25f.pdf',
};
const source = resolve(process.env.MOKREW_TEST1_DIR ?? process.argv[2] ?? '../../test_echo_code/test1', '__echoink_document_fixtures__');
const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-document-skill-')));
const work = join(root, 'workspace');
mkdirSync(work);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = work;
const call = (name, input) => ({ name, input });

function* workflow(format, path, includeIndex) {
  if (includeIndex) {
    const entry = yield call('skill_read', { id: 'document' });
    assert.ok(entry.includes(format + '/guide.md'));
  }
  const guide = yield call('skill_read', { id: 'document', path: format + '/guide.md' });
  const [read, edit] = [...guide.matchAll(/```json\n(.*?)\n```/gsu)].map(match => JSON.parse(match[1]));
  const { id } = yield call('document_open', { path });
  read.id = edit.id = id;
  if (format === 'xlsx') {
    const { content } = yield call('document_read', { id });
    read.xlsx.sheetId = edit.command.sheet = content.xlsx.items.find(item => item.name === 'Data').id;
  }
  const { document, content } = yield call('document_read', read);
  assert.equal(document.id, id);
  edit.revision = document.revision;
  if (format === 'docx') {
    const hit = content.word.items.find(item => item.prefix === 'ALPHA ');
    assert.equal(hit.replacementCandidate, true);
    const range = edit.command.ranges[0];
    range.paragraphId = hit.paragraphId;
    for (const key of Object.keys(range)) assert.deepEqual(range[key], hit[key]);
    const paragraph = yield call('document_read', { id, word: { scope: 'paragraph', id: hit.paragraphId } });
    assert.equal(paragraph.content.word.text, 'ALPHA 417');
    read.word.query = edit.command.replacement;
  } else if (format === 'xlsx') {
    assert.equal(content.xlsx.cell.value, 417);
    assert.ok(content.xlsx.precondition.locator);
    edit.command.preconditions = [content.xlsx.precondition];
    delete read.xlsx.locator;
  } else if (format === 'pptx') {
    const { slide, shapes } = content.pptx;
    const shape = shapes.items.find(item => item.name === 'Native marker');
    assert.equal(shape.text, 'ALPHA 417');
    edit.command.slideId = slide.slideId;
    edit.command.shapeId = shape.shapeId;
    const dry = yield call('document_edit', { ...edit, dryRun: true, checkQuality: true });
    assert.ok(dry.preflight);
    assert.equal(dry.revision, document.revision);
  } else {
    const title = content.items.find(item => item.text === 'ALPHA 417');
    assert.ok(title.editing.actions.some(action => action.edit.operation === edit.edit.operation));
    edit.edit.target = title.editTarget;
    assert.ok(edit.edit.target.nodeId);
    const preview = yield call('document_edit', { ...edit, previewOnly: true });
    assert.equal(preview.content.canCompile, true);
    assert.equal(preview.document.revision, document.revision);
    assert.ok(preview.content.changes.some(change => change.nodeId === edit.edit.target.nodeId));
    delete read.pdf.editHints;
  }
  const original = readFileSync(path);
  yield call('document_edit', edit);
  const live = yield call('document_read', read);
  assert.ok(live.document.revision > edit.revision);
  assert.equal(live.document.dirty, true);
  assert.deepEqual(readFileSync(path), original);
  const saved = yield call('document_save', { id, revision: live.document.revision });
  assert.equal(saved.path, path);
  assert.equal(saved.dirty, false);
  assert.ok(!readFileSync(path).equals(original));
  delete read.id;
  read.path = saved.path;
  if (format === 'xlsx') {
    const disk = yield call('document_read', { path: saved.path });
    read.xlsx.sheetId = disk.content.xlsx.items.find(item => item.name === 'Data').id;
    const dependent = yield call('document_read', { path, xlsx: { ...read.xlsx, cell: 'C1' } });
    assert.equal(dependent.content.xlsx.cell.value, (4172 + 1) * 2);
  }
  const disk = yield call('document_read', read);
  for (const { content: view } of [live, disk]) {
    if (format === 'docx') assert.ok(view.word.items.some(hit => hit.text === '4172' && hit.prefix === 'ALPHA '));
    if (format === 'xlsx') assert.equal(view.xlsx.cell.value, 4172);
    if (format === 'pptx') assert.ok(view.pptx.shapes.items.some(item => item.text === 'ALPHA 4172'));
    if (format === 'pdf') assert.ok(view.items.some(item => item.text === 'ALPHA 4172'));
  }
}

let plan, fixed, failure, finished, last;
const steps = [];
function next(body) {
  if (!body.tools?.length || failure) return;
  const current = { system: body.messages[0], tools: body.tools };
  fixed ??= current;
  assert.deepEqual(current, fixed);
  const message = body.messages.at(-1);
  let value;
  if (message.role === 'tool') {
    const result = JSON.parse(message.content);
    assert.equal(result.ok, true, last + ' ' + result.text);
    assert.ok(!result.detailResource, 'expected an inline response to ' + last);
    value = last === 'skill_read' ? result.text : JSON.parse(result.text);
  }
  const action = plan.next(value);
  finished = action.done;
  if (finished) return;
  const { name, input } = action.value;
  assert.ok(body.tools.some(tool => tool.function.name === name));
  steps.push(name);
  last = name;
  return { index: 0, id: 'call-' + steps.length, type: 'function', function: { name, arguments: JSON.stringify(input) } };
}
const server = createServer(async (request, response) => {
  let tool;
  try {
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    tool = next(JSON.parse(Buffer.concat(chunks).toString()));
  } catch (error) {
    failure = error;
  }
  response.writeHead(200, { 'content-type': 'text/event-stream' });
  const frames = [{ delta: tool ? { tool_calls: [tool] } : { content: 'done' } },
    { delta: {}, finish_reason: tool ? 'tool_calls' : 'stop' }];
  response.end(frames.map(choice => 'data: ' + JSON.stringify({ choices: [choice] }) + '\n\n').join('') + 'data: [DONE]\n\n');
});
const app = new RunningTree(join(root, 'state'));
try {
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  const workspace = (await app.dispatch('workspace.add', { path: work })).id;
  await app.dispatch('provider.set', { id: 'fixture', protocol: 'openai-chat',
    url: 'http://127.0.0.1:' + server.address().port + '/v1', key: 'fixture',
    customModels: [
      { id: 'small', contextWindow: 32768, outputLimit: 8192 },
      { id: 'wide', contextWindow: 131072, outputLimit: 32768 },
    ] });
  for (const modelId of ['small', 'wide']) {
    await app.dispatch('model.use', { provider: 'fixture', modelId });
    for (const [format, file] of Object.entries(fixtures)) {
      const path = join(work, modelId + '.' + format);
      copyFileSync(join(source, format, file), path);
      const { id } = await app.dispatch('session.new', { name: 'Check ' + format, permissionMode: 'full', language: 'zh-CN', workspace });
      plan = workflow(format, path, modelId === 'wide');
      steps.length = 0;
      finished = false;
      const { requestId } = await app.dispatch('message.send', { session: id, workspace, text: '修改文档中的 417 并保存核验。' });
      const { turn } = await app.dispatch('message.wait', { requestId });
      if (failure) throw failure;
      assert.equal(turn.status, 'complete', modelId + ' ' + format + ' after ' + steps.join(', '));
      assert.ok(finished, 'incomplete ' + format + ' after ' + steps.join(', '));
      console.log(JSON.stringify({ modelId, format, file, steps, status: turn.status, estimate: turn.estimate }));
    }
  }
} finally {
  await app.close();
  server.close();
  server.closeAllConnections();
  rmSync(root, { recursive: true, force: true });
}
