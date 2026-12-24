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

  await resize(1460, 980);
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
  const query = async input => {
    let response = await tool('document_read',input);
    if (response.detailResource) response = JSON.parse(host.runtime.resources.bytes(response.detailResource).toString());
    assert.equal(response.ok,true,response.text);
    return JSON.parse(response.text).content;
  };
  const capture = async (id,phrase) => {
    const response=await query({id,pdf:{scope:'text',page:1}});
    const item=response.items.find(v=>v.text===phrase);
    assert.equal(item?.editTarget?.nodeId,selected.nodeId);
    const {text,rect,userRect,transform,style,sourceCodes,glyphs}=item;
    assert.equal(glyphs.length,text.length);
    return {version:response.origin,text,rect,userRect,transform,style,sourceCodes,glyphs};
  };
  const byId = await query({id});
  const byPage = await query({id,page:1});
  const bySearch = await query({id,pdf:{scope:'search',query:'BLUE TIDE'}});
  const savedOnly = await query({path,pdf:{scope:'search',query:'RED TIDE'}});
  assert.deepEqual(byPage,byId);
  assert.equal(byId.origin.kind,'session');
  assert.equal(byId.origin.dirty,true);
  assert.ok(byId.items.some(item=>item.text===afterEditor));
  assert.equal(bySearch.items[0].parts[0].editTarget.nodeId,selected.nodeId);
  assert.equal(savedOnly.origin.kind,'saved');
  assert.equal(savedOnly.items[0].parts[0].text,'RED TIDE');
  assert.equal(savedOnly.items[0].parts[0].editTarget,undefined);
  const clip=async (source,read)=>{
    const rect=[60,200,165,244];
    const image=await tool('document_render',{...source,snapshot:read.snapshot,imageMode:'page',page:1,rect,dpi:144});
    assert.ok(image.ok,image.text);
    const {pdfImage,snapshot,origin}=image.summary;
    assert.equal(snapshot,read.snapshot);
    assert.deepEqual(origin,read.origin);
    assert.deepEqual(pdfImage.rect,rect);
    assert.deepEqual([pdfImage.width,pdfImage.height],[210,88]);
    const bytes=host.runtime.resources.bytes(image.resources[0]);
    assert.equal(sha256(bytes),pdfImage.sha256);
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pdf-ast-region-'+origin.kind+'.png'),bytes);
    return {snapshot,origin,pdfImage,ast:{revision:read.revision,documentId:read.documentId}};
  };
  const sessionRegion=await clip({id},byId);
  const savedRegion=await clip({path},savedOnly);
  assert.notEqual(sessionRegion.pdfImage.sha256,savedRegion.pdfImage.sha256);
  assert.deepEqual(readFileSync(path),original);
  const edit = target => tool('document_edit', { id, revision: intermediate.document.revision,
    edit: { operation: 'replaceText', pageNumber: 1, target, text: afterAgent } });
  let staleConflict;
  await assert.rejects(tool('document_edit',{id,revision:sourceNode.document.revision,
    edit:{operation:'replaceText',pageNumber:1,target:selected,text:afterAgent}}),error=>{
    assert.match(error.message,new RegExp('revision 为 '+intermediate.document.revision+'，请重查目标'));
    staleConflict={message:error.message,expected:sourceNode.document.revision,current:intermediate.document.revision,
      page:1,node:selected.nodeId};
    return true;
  });
  assert.equal(await visible(afterEditor),true);
  const retry=await astNode(id,selected.nodeId);
  assert.deepEqual(retry,intermediate);
  await assert.rejects(edit(selected), /revision|stale|版本|失效/iu, 'reject an obsolete AST selection with a current application revision');
  const edits = await edit(retry.content.node.editTarget);
  assert.equal(edits.ok, true, edits.text);
  await until(() => visible(afterAgent), 'render the unsaved Agent edit in the same viewer');
  const committedRaster = await raster();
  const committed = await astNode(id, selected.nodeId);
  await assert.rejects(tool('document_render',{id,snapshot:byId.snapshot,imageMode:'page',
    page:1,rect:sessionRegion.pdfImage.rect,dpi:144}),/快照/);
  assert.match(JSON.stringify(committed.content.node.operands), new RegExp(afterAgent));
  assert.equal(textRun(await preview(id), afterAgent).editTarget.nodeId, selected.nodeId);
  assert.deepEqual(readFileSync(path), original);
  const replace = (target, text) => ({ operation: 'replaceText', pageNumber: 1, target, text });
  const latest = committed.content.node.editTarget;
  await assert.rejects(tool('document_edit', { id, revision: committed.document.revision,
    edit: { operation: 'batch', edits: [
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
  const redone = (await astNode(id, selected.nodeId)).content;
  assert.ok(redone.origin.revision > committed.content.origin.revision);
  assert.notEqual(redone.snapshot,committed.content.snapshot);
  assert.deepEqual(redone,{...committed.content, origin:{...committed.content.origin, revision:redone.origin.revision},
    snapshot:redone.snapshot});
  await assert.rejects(query({id,pdf:{scope:'text',snapshot:committed.content.snapshot}}),/快照|版本/u);
  const liveGreen=await capture(id,afterAgent);
  const beforeSave = await referenceRaster(id);
  await shot('pdf-ast-shared-edit-before-save');

  await saveDocument();
  const saved = readFileSync(path);
  assert.deepEqual(saved.subarray(0, original.length), original);
  assert.ok(saved.length > original.length);
  await reopenSavedOffice(fixture, canvas);
  const reopenedId = await activeDocument();
  await until(() => visible(afterAgent), 'render the saved text in a new document session');
  const reloadedGreen=await capture(reopenedId,afterAgent);
  assert.deepEqual({...liveGreen,version:reloadedGreen.version},reloadedGreen);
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

  if (process.env.MOKREW_PDF_AST_RACE!=='1') {
    await hit('return to edit mode after reopening', button('编辑') + '.document-mode');
    const fresh=await astNode(reopenedId,reopenedRun.editTarget.nodeId);
    const updated='UPPER FRESH TIDE LOWER';
    const second=await tool('document_edit',{id:reopenedId,revision:fresh.document.revision,
      edit:replace(fresh.content.node.editTarget,updated)});
    assert.equal(second.ok,true,second.text);
    await until(()=>visible(updated),'edit a fresh AST target after reopening');
    await host.runtime.dispatch('document.command',{id:reopenedId,session:firstChat.id,direction:'undo'});
    await until(()=>visible(afterAgent),'return to saved text');
    assert.deepEqual(readFileSync(path),saved);
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    const output = join(savedChecklistSamples, 'pdf-ast-shared-edit-reopened.pdf');
    copyFileSync(path, output);
    writeFileSync(join(savedChecklistSamples, 'pdf-ast-shared-edit-native-before-save.png'), beforeSave);
    writeFileSync(join(savedChecklistSamples, 'pdf-ast-shared-edit-native-reopened.png'), afterReopen);
    execFileSync('pdftoppm', ['-f', '1', '-l', '1', '-singlefile', '-png', output,
      join(savedChecklistSamples, 'pdf-ast-shared-edit-poppler')]);
    writeFileSync(join(savedChecklistSamples, 'pdf-ast-shared-edit-evidence.json'), JSON.stringify({
      liveGreen,reloadedGreen,fixture, sourceNodeId: selected.nodeId, ui: intermediate.content, agent: committed.content, reopened: reopened.content,
      byId:byId.origin, bySearch:bySearch.items[0], savedOnly:savedOnly.items[0], redone:redone.origin,
      originalSha256:sha256(original), savedSha256:sha256(saved),
      rollbackPreservesSnapshot: true, undoRedoRestoresOperations: true,staleConflict,
      nativePageSha256: sha256(beforeSave), independentTextMatches: true,sessionRegion,savedRegion,
      freshEditUndone:process.env.MOKREW_PDF_AST_RACE!=='1',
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
      edit:replace(oldRun.editTarget,freshText) });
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
  const agentFirst='UPPER NAVY TIDE LOWER';
  const userSecond='UPPER MINT TIDE LOWER';
  const current=await astNode(reopenedId,oldRun.editTarget.nodeId);
  const attempt=await tool('document_edit',{id:reopenedId,revision:current.document.revision,
    edit:{operation:'replaceText',pageNumber:1,target:current.content.node.editTarget,text:agentFirst}});
  assert.ok(attempt.ok);
  await until(()=>visible(agentFirst),'render the first Agent edit');
  const navy=await query({id:reopenedId,pdf:{scope:'search',query:'NAVY TIDE'}});
  assert.equal(navy.items.length,1);
  assert.deepEqual(readFileSync(path),saved);
  await hit('open Start for the reverse order edit',ribbon + ' [role=tab][aria-label="开始"]');
  await hit('edit the Agent text in the viewer',ribbon + ' ' + button('查找替换'));
  await valueOf(dialog + ' input[aria-label="查找文字"]','NAVY TIDE');
  await valueOf(dialog + ' input[aria-label="替换为"]','MINT TIDE');
  await hit('preview the second edit',dialog + ' ' + button('预览替换范围'));
  await hit('confirm one occurrence',dialog + ' input[aria-label="确认第 1 项"]');
  await hit('commit after the Agent',dialog + ' ' + button('替换已确认项目'));
  await until(()=>visible(userSecond),'show the user edit after the Agent');
  const mint=await query({id:reopenedId,pdf:{scope:'search',query:'MINT TIDE'}});
  assert.equal(mint.items.length,1);
  assert.ok(mint.origin.revision>navy.origin.revision);
  assert.equal((await query({id:reopenedId,pdf:{scope:'search',query:'NAVY TIDE'}})).items.length,0);
  for(const [direction,phrase] of [['undo',agentFirst],['redo',userSecond]]) {
    await host.runtime.dispatch('document.command',{id:reopenedId,session:firstChat.id,direction});
    await until(()=>visible(phrase),'show '+direction+' in the viewer');
    assert.equal((await query({id:reopenedId,pdf:{scope:'search',query:phrase}})).items.length,1);
  }
  assert.deepEqual(readFileSync(path),saved);
  const liveMint=await capture(reopenedId,userSecond);
  const priorImage=await referenceRaster(reopenedId);
  const reverseBefore=sha256(priorImage);
  await saveDocument();
  const final=readFileSync(path);
  assert.deepEqual(final.subarray(0,saved.length),saved);
  await reopenSavedOffice(fixture,canvas);
  const finalId=await activeDocument();
  await until(()=>visible(userSecond),'reopen both edits');
  const reloadedMint=await capture(finalId,userSecond);
  assert.deepEqual({...liveMint,version:reloadedMint.version},reloadedMint);
  const finalImage=await referenceRaster(finalId);
  assert.equal(sha256(finalImage),reverseBefore);
  const verified=execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',
    ['-c','import pypdf,sys;print(pypdf.PdfReader(sys.argv[1],strict=True).pages[0].extract_text())',path],{encoding:'utf8'});
  assert.ok(verified.includes(userSecond));
  assert.ok(!verified.includes('NAVY TIDE'));
  await shot('pdf-ast-reverse-reopened');
  if (savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,'pdf-ast-reverse-reopened.pdf'));
    writeFileSync(join(savedChecklistSamples,'pdf-ast-reverse-native-before-save.png'),priorImage);
    writeFileSync(join(savedChecklistSamples,'pdf-ast-reverse-native-reopened.png'),finalImage);
    writeFileSync(join(savedChecklistSamples,'pdf-ast-reverse.json'),JSON.stringify({fixture,liveMint,reloadedMint,
      before:sha256(saved),after:sha256(final),agent:navy.items[0],ui:mint.items[0],reverseBefore,verified},null,2));
  }
}
