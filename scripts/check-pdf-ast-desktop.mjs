import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-50-canal-native-links-bookmarks-and-text.pdf';
export const pdfAstFixtures = [fixture];
const page = '.pdf-stage[data-page="1"]:not([hidden])';
const canvas = page + ' canvas.pdf-page';
const ribbon = '.document-ribbon:not([hidden])';
const dialog = '.pdf-find-replace[open]';
const initial = 'UPPER RED TIDE LOWER';
const afterEditor = 'UPPER BLUE TIDE LOWER';
const afterAgent = 'UPPER GREEN TIDE LOWER';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';

export async function checkPdfAstDesktop(context) {
  const { host, workspace, firstChat, selectChat, rail, activeDocument, openOffice, evaluate, hit, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const path = join(project, fixture);
  const original = readFileSync(path);
  const pageSelector = number => '.pdf-stage[data-page="' + number + '"]:not([hidden])';
  const visible = (phrase, number = 1) => evaluate(`[...document.querySelectorAll(${JSON.stringify(pageSelector(number) + ' .pdf-text span')})]
    .some(run=>run.textContent===${JSON.stringify(phrase)})`);
  const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
  const raster = async (number = 1) => sha256(await evaluate(ui(pageSelector(number) + ' canvas.pdf-page') + '.toDataURL("image/png")'));
  const preview = (id, number = 1) => host.runtime.dispatch('document.preview', { id, session: firstChat.id, page: number });
  const tool = (name, input) => host.runtime.dispatch('tool.invoke', {
    name, input, workspace: workspace.id, session: firstChat.id,
  });
  const referenceRaster = async id => {
    const result = await tool('document_render', { id, page: 1 });
    assert.equal(result.ok, true, result.text);
    assert.equal(result.resources.length, 1);
    return readFileSync(host.runtime.store.resourcePath(result.resources[0]));
  };
  const astNode = async (id, nodeId) => {
    const response = await tool('document_read', { id, pdf: { scope: 'node', nodeId } });
    assert.equal(response.ok, true, response.text);
    return JSON.parse(response.text);
  };
  const textRun = (result, phrase) => {
    const run = result.content.pages[0].textItems.find(item => item.text === phrase);
    assert.equal(typeof run?.editTarget?.nodeId, 'string', 'render selects the stable AST text operation');
    return run;
  };

  await resize(1530, 970);
  const chat = '[data-session=' + JSON.stringify(firstChat.id) + '] .tree-label';
  if (!await evaluate('Boolean(' + ui(chat) + ')')) await rail('sessions');
  await until(() => evaluate('Boolean(' + ui(chat) + ')'), 'restore the first chat on the session sidebar');
  await selectChat(firstChat.id);
  if (!await evaluate('Boolean(' + ui('.file-list') + ')')) await rail('files');
  await openOffice(fixture, canvas);
  const id = await activeDocument();
  await until(() => visible(initial), 'render the original native text in reading mode');
  const readingAst = (await preview(id)).content.astRevision;
  const readingRaster = await referenceRaster(id);
  await hit('enter editing', button('编辑') + '.document-mode');
  await until(() => visible(initial), 'render the original native text in editing mode');
  assert.deepEqual((await preview(id)).content.astRevision, readingAst);
  assert.equal(sha256(await referenceRaster(id)), sha256(readingRaster));
  console.log('Checklist UI PDF-R403');
  const sourceRaster = await raster();
  const selected = textRun(await preview(id), initial).editTarget;
  const sourceNode = await astNode(id, selected.nodeId);
  assert.match(JSON.stringify(sourceNode.content.node.operands), new RegExp(initial));
  assert.equal(sourceNode.content.documentId, selected.documentId);
  assert.equal(sourceNode.content.revision, selected.revision);

  await hit('show PDF search commands', ribbon + ' [role=tab][aria-label="开始"]');
  await hit('open native text replacement', ribbon + ' ' + button('查找替换'));
  await valueOf(dialog + ' input[aria-label="查找文字"]', 'RED TIDE');
  await valueOf(dialog + ' input[aria-label="替换为"]', 'BLUE TIDE');
  await hit('preview native replacement', dialog + ' ' + button('预览替换范围'));
  await hit('select the occurrence', dialog + ' input[aria-label="确认第 1 项"]');
  await hit('commit the UI edit', dialog + ' ' + button('替换已确认项目'));
  await until(() => visible(afterEditor), 'update the unsaved page from the UI edit');
  assert.notEqual(await raster(), sourceRaster);
  assert.deepEqual(readFileSync(path), original);
  const intermediate = await astNode(id, selected.nodeId);
  assert.match(JSON.stringify(intermediate.content.node.operands), new RegExp(afterEditor));
  assert.notEqual(intermediate.content.revision, sourceNode.content.revision);
  const edit = target => tool('document_edit', { id, revision: intermediate.document.revision,
    command: { kind: 'pdf.replaceText', pageNumber: 1, target, text: afterAgent } });
  await assert.rejects(edit(selected), /revision|stale|版本|失效/iu, 'reject an obsolete AST selection with a current application revision');
  const edits = await edit(intermediate.content.node.editTarget);
  assert.equal(edits.ok, true, edits.text);
  await until(() => visible(afterAgent), 'render the unsaved Agent edit in the same viewer');
  const committedRaster = await raster();
  const committed = await astNode(id, selected.nodeId);
  assert.match(JSON.stringify(committed.content.node.operands), new RegExp(afterAgent));
  assert.equal(textRun(await preview(id), afterAgent).editTarget.nodeId, selected.nodeId);
  assert.deepEqual(readFileSync(path), original);
  const replace = (target, text) => ({ kind: 'pdf.replaceText', pageNumber: 1, target, text });
  const latest = committed.content.node.editTarget;
  await assert.rejects(tool('document_edit', { id, revision: committed.document.revision,
    command: { kind: 'document.batch', commands: [
      replace(latest, 'TEMPORARY PARTIAL EDIT'),
      replace({ ...latest, nodeId: latest.nodeId + '-invalid' }, 'UNREACHABLE'),
    ] } }), /node|selection|节点|选区/iu);
  const afterFailure = await astNode(id, selected.nodeId);
  assert.deepEqual(afterFailure, committed, 'a failed operation rolls back the entire batch and its version');
  assert.equal(await raster(), committedRaster);
  await host.runtime.dispatch('document.command', { id, session: firstChat.id, direction: 'undo' });
  await until(() => visible(afterEditor), 'undo the Agent edit on the same page');
  assert.match(JSON.stringify((await astNode(id, selected.nodeId)).content.node.operands), new RegExp(afterEditor));
  await host.runtime.dispatch('document.command', { id, session: firstChat.id, direction: 'redo' });
  await until(() => visible(afterAgent), 'redo the shared edit');
  assert.deepEqual((await astNode(id, selected.nodeId)).content, committed.content);
  const beforeSave = await referenceRaster(id);
  await shot('pdf-ast-shared-edit-before-save');

  await saveDocument();
  const saved = readFileSync(path);
  assert.deepEqual(saved.subarray(0, original.length), original);
  assert.ok(saved.length > original.length);
  await reopenSavedOffice(fixture, canvas);
  const reopenedId = await activeDocument();
  await until(() => visible(afterAgent), 'render the saved text in a new document session');
  const afterReopen = await referenceRaster(reopenedId);
  assert.equal(sha256(afterReopen), sha256(beforeSave), 'at a fixed scale, saving and reopening preserve the rendered page');
  const reopenedRun = textRun(await preview(reopenedId), afterAgent);
  const reopened = await astNode(reopenedId, reopenedRun.editTarget.nodeId);
  assert.match(JSON.stringify(reopened.content.node.operands), new RegExp(afterAgent));
  const independentText = execFileSync(process.env.MOKREW_PDF_PYTHON ?? 'python3',
    ['-c', 'import sys; from pypdf import PdfReader; print(PdfReader(sys.argv[1], strict=True).pages[0].extract_text())', path],
    { encoding: 'utf8' });
  assert.match(independentText, new RegExp(afterAgent));
  await shot('pdf-ast-shared-edit-reopened');

  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    const output = join(savedChecklistSamples, 'pdf-ast-shared-edit-reopened.pdf');
    copyFileSync(path, output);
    writeFileSync(join(savedChecklistSamples, 'pdf-ast-shared-edit-native-before-save.png'), beforeSave);
    writeFileSync(join(savedChecklistSamples, 'pdf-ast-shared-edit-native-reopened.png'), afterReopen);
    execFileSync('pdftoppm', ['-f', '1', '-l', '1', '-singlefile', '-png', output,
      join(savedChecklistSamples, 'pdf-ast-shared-edit-poppler')]);
    writeFileSync(join(savedChecklistSamples, 'pdf-ast-shared-edit-evidence.json'), JSON.stringify({
      fixture, sourceNodeId: selected.nodeId, ui: intermediate.content, agent: committed.content, reopened: reopened.content,
      rollbackPreservesSnapshot: true, undoRedoRestoresOperations: true,
      nativePageSha256: sha256(beforeSave), independentTextMatches: true,
    }, null, 2) + '\n');
  }

  if (process.env.MOKREW_PDF_AST_RACE !== '1') return;
  const racePage = 3;
  const freshText = 'UPPER FRESH TIDE LOWER';
  const oldRun = reopenedRun;
  await evaluate(`(() => {
    const originalFetch = window.fetch;
    const trace = { held:false, delivered:false, calls:[] };
    const gate = new Promise(resolve => { trace.release = resolve; });
    trace.restore = () => { trace.release(); window.fetch = originalFetch; delete window.pdfLatePreview; };
    window.pdfLatePreview = trace;
    window.fetch = async (url, options) => {
      const request = String(url).endsWith('/api/action') && typeof options?.body === 'string' && JSON.parse(options.body);
      if (request?.action?.startsWith('document.') && trace.calls.length < 16) trace.calls.push({action:request.action,id:request.args?.id,page:request.args?.page,view:request.args?.view});
      if (!trace.held && request?.action === 'document.preview' && request.args.page === ${racePage}
          && !request.args.view && request.args.id === ${JSON.stringify(reopenedId)}) {
        trace.held = true;
        const response = await originalFetch(url, { ...options, signal:undefined });
        const bytes = await response.arrayBuffer();
        const payload = JSON.parse(new TextDecoder().decode(bytes));
        trace.oldRevision = payload.result?.content?.astRevision?.revision ?? undefined;
        if (trace.oldRevision === undefined) trace.captureError = payload.error ?? Object.keys(payload.result?.content ?? {});
        await gate;
        trace.delivered = true;
        return new Response(bytes, { status:response.status, headers:response.headers });
      }
      return originalFetch(url, options);
    };
  })()`);
  try {
    await hit('reenter editing before lazy page navigation', button('编辑') + '.document-mode');
    await until(() => visible(afterAgent), 'mount the editable first page');
    await evaluate(`${ui(pageSelector(racePage))}.scrollIntoView({block:'start'})`);
    await until(() => evaluate('Number.isSafeInteger(window.pdfLatePreview?.oldRevision)'),
      'capture the previous AST in a real lazy page request').catch(async cause => {
        const trace = await evaluate('JSON.stringify(window.pdfLatePreview)');
        throw new Error('Cannot stage the stale PDF response: ' + trace, {cause});
      });
    const delayedRevision = await evaluate('window.pdfLatePreview.oldRevision');
    await evaluate(`${ui(pageSelector(1))}.scrollIntoView({block:'start'})`);
    const earlier = await preview(reopenedId);
    assert.equal(delayedRevision, oldRun.editTarget.revision);
    const outcome = await tool('document_edit', { id:reopenedId, revision:earlier.document.revision,
      command:replace(oldRun.editTarget,freshText) });
    assert.equal(outcome.ok, true, outcome.text);
    await until(() => visible(freshText), 'show the new PDF page while its earlier response is delayed');
    const freshRaster = await raster();
    const fresh = await astNode(reopenedId, oldRun.editTarget.nodeId);
    assert.notEqual(fresh.content.revision, delayedRevision);
    await evaluate(`(() => {
      window.pdfLatePreview.release();
      return new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))));
    })()`);
    assert.equal(await evaluate('window.pdfLatePreview.delivered'), true);
    assert.equal(await visible(freshText), true);
    assert.equal(await visible(afterAgent), false);
    assert.equal(await raster(), freshRaster);
    assert.deepEqual((await astNode(reopenedId, oldRun.editTarget.nodeId)).content, fresh.content);
    await shot('pdf-ast-late-render');
    if (savedChecklistSamples) {
      writeFileSync(join(savedChecklistSamples, 'pdf-ast-late-render-evidence.json'), JSON.stringify({
        fixture, delayedPage:racePage, visiblePage:1, delayedRevision, visibleRevision:fresh.content.revision, freshRaster, visibleText:freshText,
        oldResponseDelivered:true, freshRasterPreserved:true,
      }, null, 2) + '\n');
    }
    console.log('Checklist UI PDF-R407');
    await host.runtime.dispatch('document.command', { id:reopenedId, session:firstChat.id, direction:'undo' });
    await until(() => visible(afterAgent), 'restore the reopened sample after the race probe');
  } finally {
    await evaluate('window.pdfLatePreview?.restore()');
  }
}
