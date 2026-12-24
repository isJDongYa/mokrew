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
// Cross-entry checks for the 417 fixtures. The format adapter supplies real UI
// actions and scoped selectors. Only the agent lane dispatches document_edit.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

export async function checkSessionDesktop(ctx, options) {
  if (process.env.MOKREW_DOCUMENT_PROBE) {
    const probes = {
      device: () => import('./check-document-device-desktop.mjs'),
      identity: () => import('./check-document-identity-desktop.mjs'),
      read: () => import('./check-document-read-desktop.mjs'),
    };
    const selected = process.env.MOKREW_DOCUMENT_PROBE;
    assert.ok(Object.hasOwn(probes, selected), 'unknown document probe');
    assert.ok(ctx.savedChecklistSamples, 'document probes need an evidence directory');
    return (await probes[selected]()).checkSessionDesktop(ctx, options);
  }
  const {name,surface,show,manual,query,agent,initial,changed,scope={}}=options;
  const {resize,openOffice,reopenSavedOffice,activeDocument,host,project,savedChecklistSamples,
    tree,hit,shot,until,saveDocument}=ctx;
  const path=join(project,name);
  const digest=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const original=digest();
  const evidence={name,original,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),steps:[]};
  function record(step,data) {
    evidence.steps.push({step,digest:digest(),...data});
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'session.json'),JSON.stringify(evidence,null,2)+'\n');
    console.log('Session',step,data.value??'');
  }
  const recovery=process.env.MOKREW_RECOVERY_PLAY;
  if (recovery==='reopen') copyFileSync(join(savedChecklistSamples,'published.pptx'),path);
  await resize(1620,970);
  const checkInterface = /\.(docx|xlsx|pptx|pdf)$/iu.test(name);
  const viewRequests = async () => ctx.evaluate(`performance.getEntriesByType('resource')
    .map(r=>new URL(r.name).pathname).filter(p=>p.startsWith('/_ui/'))`);
  const styles = () => ctx.evaluate(`[...document.head.querySelectorAll('style[data-document-ui]')]
    .map(node=>({ format: node.dataset.documentUi, rules: node.sheet.cssRules.length }))`);
  const viewGrants = () => host.runtime.tree.seed.facts().filter(fact => fact.consumer === 'mokrew.server'
    && fact.provider?.endsWith('/ui')).map(fact => ({ provider: fact.provider, operations: fact.authority.operations }));
  if (checkInterface) {
    await ctx.evaluate(`(() => {
      performance.setResourceTimingBufferSize(8192);
      window.sessionErrors = [];
      window.addEventListener('error', e => window.sessionErrors.push(e.error?.stack || e.message));
      window.addEventListener('unhandledrejection', e => window.sessionErrors.push(e.reason?.stack || String(e.reason)));
    })()`);
    const installed = JSON.parse(readFileSync(join(tree, 'tree-lock.json'))).selection.formats;
    await until(() => ctx.evaluate('!!document.querySelector(".file-list .file-row")'), 'tree ready');
    evidence.menu = await ctx.evaluate(`(() => {
      const list = document.querySelector('.file-list');
      list.dispatchEvent(new KeyboardEvent('keydown', {key:'F10', shiftKey:true, bubbles:true}));
      const labels = [...document.querySelectorAll('[role=menuitem]')].filter(el => el.getClientRects().length)
        .map(el => el.getAttribute('aria-label') || el.textContent.trim());
      document.dispatchEvent(new KeyboardEvent('keydown', {key:'Escape', bubbles:true, cancelable:true}));
      return labels;
    })()`);
    assert.ok(evidence.menu.length, 'empty file menu');
    for (const [key, labels] of [
      ['docx', ['新建 Word 文档', 'New Word document']], ['xlsx', ['新建 Excel 工作簿', 'New Excel workbook']],
      ['pptx', ['新建演示文稿', 'New presentation']], ['pdf', ['新建 PDF', 'New PDF']], ['pdf', ['图像转 PDF', 'Images to PDF']],
    ]) assert.equal(evidence.menu.filter(label => labels.includes(label)).length, Number(installed.includes(key)),
      JSON.stringify({key, installed, menu:evidence.menu}));
    assert.deepEqual(viewGrants(), []);
    assert.deepEqual(await viewRequests(), []);
    assert.deepEqual(await styles(), []);
  }
  await openOffice(name,surface);
  let id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id,...scope});
  const workspace=ctx.workspace?.id ?? (await status()).workspaceId;
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace,...scope,name,input});
    if (result.detailResource) result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return result.value ?? JSON.parse(result.text);
  };
  const inspect=async(step,expected,disk=false)=>{
    if (!disk) await show(expected);
    const before=await status();
    const detail=await query(selector=>invoke('document_read',{...(disk?{path}:{id}),...selector}));
    const {value,reply}=detail;
    const latest=await status();
    record(step,{value,detail,status:latest});
    assert.equal(value,expected);
    assert.equal(before.historyNode,latest.historyNode);
    assert.equal(before.revision,latest.revision);
    if (!disk) {
      assert.equal(reply.document.revision,latest.revision);
      assert.equal(reply.document.id,id);
    } else {
      assert.notEqual(reply.document?.id,id);
      const origin=reply.content.origin?.kind ?? reply.source?.kind ?? reply.document?.readSource ?? reply.document?.source;
      assert.ok(['saved','file','disk'].includes(origin),'disk provenance '+origin);
    }
    return detail;
  };
  const playback=async prior=>{
    const {checkShow}=await import('./check-document-slideshow-recovery.mjs');
    return checkShow(ctx,options,{id,workspace,scope,host,path,status,prior,owner:host.runtime.tree.startById('mokrew.documents')});
  };
  if (recovery==='reopen') return playback();
  await show(initial);
  await hit('start editing the open sample','button.document-mode[aria-label="编辑"]');
  await until(async()=> (await status()).mode==='edit','enter edit mode');
  const start=await status();
  const prior=await inspect('original',initial);
  // Observe the real binding's native transaction, retaining provider identity
  // and all production validation. The observer never applies a second edit.
  const format=start.format;
  if (checkInterface) {
    const prefix = '/_ui/document-' + format + '/';
    const requests = await viewRequests();
    const grants = viewGrants();
    assert.ok(requests.includes(prefix + 'index.js'), JSON.stringify(requests));
    assert.ok(requests.includes('/_ui/documents/index.js'));
    assert.ok(requests.includes('/_ui/documents/document-view.js'));
    assert.ok(requests.every(url => url.startsWith(prefix) || url.startsWith('/_ui/documents/')), 'another format UI was loaded');
    assert.deepEqual([...grants].sort((a, b) => a.provider.localeCompare(b.provider)), [
      { provider:'mokrew.document.' + format + '/ui', operations:['script'] },
      { provider:'mokrew.documents/ui', operations:['script'] },
    ]);
    assert.ok(requests.includes(prefix + 'controls.css.js'));
    const mounted = await styles();
    assert.equal(mounted.length, 1);
    assert.equal(mounted[0].format, format);
    assert.ok(mounted[0].rules > 0);
    // Exercise concurrent ownership against the active window and its real
    // module cache. A cancelled load must not leave an extra reference.
    const shared = await ctx.evaluate(`(async () => {
      const {documentInterface} = await import('/_ui/documents/document-interface.js');
      const peer = documentInterface(document);
      const format = ${JSON.stringify(format)};
      const head = () => document.head.querySelectorAll('style[data-document-ui]');
      const original = head()[0];
      const same = () => head().length === 1 && head()[0] === original;
      const abort = new AbortController();
      const pending = peer.attach(format, abort.signal);
      abort.abort();
      await pending;
      let cancelled = false;
      try { peer.get(format) } catch { cancelled = true }
      const signal = new AbortController().signal;
      const late = peer.attach(format, signal);
      peer.detach();
      await late;
      let detached = false;
      try { peer.get(format) } catch { detached = true }
      await peer.attach(format, signal);
      const reused = peer.get(format).stylesheet === original.textContent && same();
      peer.detach();
      peer.detach();
      return { cancelled, detached, reused, retained: same() };
    })()`);
    assert.deepEqual(shared, { cancelled: true, detached: true, reused: true, retained: true });
    evidence.view = { requests, grants, styles: mounted, shared };
  }
  const provider=host.runtime.tree.startById('mokrew.document.'+format);
  const owner=host.runtime.tree.startById('mokrew.documents');
  const observe=async (actor,invoke)=>{
    const prior=await status();
    const before=provider.get(id).native.ast();
    const disk=digest();
    const output=await invoke();
    await until(async()=> (await status()).dirty,'one native '+actor+' transaction');
    const current=await status();
    const after=provider.get(id).native.ast();
    const entry=owner.store.read().documents.find(item=>item.id===id);
    const command=entry.history[current.cursor-1];
    const event={actor,command,changedRoot:before!==after,prior:prior.revision,next:current.revision,
      cursor:current.cursor,node:current.historyNode,disk,unchangedFile:disk===digest()};
    record(actor+'-transaction',{events:[event]});
    assert.ok(command);
    assert.equal(current.cursor,prior.cursor+1);
    assert.equal(current.revision,prior.revision+1);
    assert.equal(event.changedRoot,true);
    assert.equal(event.unchangedFile,true);
    return output;
  };
  await observe('ui',()=>manual(prior));
  if (recovery==='publish') return playback(prior);
  if (process.env.MOKREW_CHECK_PUBLICATION==='1') {
    const {checkPublication}=await import('./check-document-publication-desktop.mjs');
    return checkPublication(ctx,options,{id,scope,workspace,format,owner,provider,invoke,status,path,record,digest,original,prior});
  }
  await until(async()=> (await status()).dirty,'manual change has reached the live AST');
  const edited=await inspect('ui-live',changed);
  assert.equal((await status()).cursor,start.cursor+1);
  await inspect('disk-control',initial,true);
  assert.equal(digest(),original);
  await shot('session-manual-live');
  const history=async(undo,step)=>{
    const label=undo?'撤销':'重做';
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await until(async()=> (await status()).cursor===start.cursor+(undo?0:1),step+' history');
    return inspect(step,undo?initial:changed);
  };
  await history(true,'ui-undo');
  await history(false,'ui-redo');
  const target=await history(true,'undo-before-agent');
  await options.beforeAgent?.(target);
  const input={id,revision:target.reply.document.revision,requestId:'session-417',command:agent(target)};
  const receipt=await observe('agent',()=>invoke('document_edit',input));
  record('agent-commit',{input,receipt});
  await options.afterAgent?.(target);
  const live=await inspect('agent-live',changed);
  if (format!=='pdf' && process.env.MOKREW_CHECK_REVIEW==='1') {
    // Compare the native and tool entry points on a dirty root. These generic
    // targets exercise isolation only; recipient compatibility needs real files.
    const base={platform:'macos',version:'unmeasured',language:'zh-CN',fonts:'device',purpose:'display'};
    const review={stage:'save',targets:[{...base,product:'fixture-a'},{...base,product:'fixture-b'}]};
    const before=await status();
    const panel=await host.runtime.dispatch('document.preview',{id,...scope,view:'document-compatibility',review,revision:before.revision});
    const active=await invoke('document_read',{id,review});
    const saved=await invoke('document_read',{path,review});
    assert.deepEqual(JSON.parse(JSON.stringify(panel.content)),JSON.parse(JSON.stringify(active.content)));
    assert.equal(active.content.origin.revision,before.revision);
    assert.equal(active.content.origin.source,'active');
    assert.equal(saved.content.origin.source,'saved');
    assert.notEqual(active.content.origin.binding,saved.content.origin.binding);
    assert.equal(active.content.results.length,2);
    assert.notEqual(active.content.results[0].key,active.content.results[1].key);
    assert.equal((await status()).revision,before.revision);
    assert.equal((await status()).historyNode,before.historyNode);
    assert.equal(digest(),original);
    record('review',{panel:panel.content,active:active.content,saved:saved.content});
    if (process.env.MOKREW_CHECK_REVIEW_DIALOG==='1') {
      await hit('open the file menu','.document-ribbon:not([hidden]) .office-file-menu');
      await hit('open compatibility check','[role=menuitem][aria-label="兼容性检查"]');
      const count=n=>ctx.evaluate('document.querySelectorAll(".office-review[open] .office-review-results section").length==='+n);
      const expected=active.content.targets?.length||1;
      await until(()=>count(expected),'automatic save findings');
      assert.equal(await ctx.evaluate('document.querySelectorAll(".office-review[open] input, .office-review[open] select").length'),0);
      assert.equal(await ctx.evaluate('document.querySelectorAll(".office-review[open] footer button").length'),1);
      await hit('repeat read only review','.office-review[open] footer button');
      await until(()=>count(expected),'refresh all save findings');
      const text=await ctx.evaluate('document.querySelector(".office-review").innerText');
      assert.match(text,/普通保存/);
      assert.doesNotMatch(text,/副本|批准/);
      for(const receiver of active.content.targets??[]) assert.ok(text.includes(receiver.product+' '+receiver.version));
      await shot('session-review');
      await hit('close check','.office-review header button');
      await until(()=>ctx.evaluate('!document.querySelector(".office-review[open]")'),'close review');
      assert.equal((await status()).historyNode,before.historyNode);
      assert.equal(digest(),original);
      record('review-dialog',{text});
    }
  }
  assert.equal((await status()).cursor,start.cursor+1);
  if (options.compare) options.compare(edited,live);
  assert.equal(digest(),original);
  await shot('session-agent-live');
  await history(true,'agent-undo');
  await history(false,'agent-redo');
  await saveDocument();
  assert.notEqual(digest(),original);
  assert.equal((await status()).dirty,false);
  await reopenSavedOffice(name,surface,checkInterface ? async () => {
    assert.deepEqual(await styles(), []);
    evidence.view.unmounted = true;
  } : undefined);
  const next=await activeDocument();
  assert.notEqual(next,id);
  id=next;
  await inspect('reopen',changed);
  await shot('session-reopened');
  if (checkInterface) {
    assert.deepEqual(viewGrants(), evidence.view.grants);
    assert.deepEqual(await styles(), evidence.view.styles);
    const requests = await viewRequests();
    assert.deepEqual(requests, evidence.view.requests, 'reopening the same panel should reuse static code');
    evidence.view.reopened = true;
    evidence.errors = await ctx.evaluate('window.sessionErrors');
    assert.deepEqual(evidence.errors, []);
  }
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,name));
  record('verified',{output:digest()});
}
