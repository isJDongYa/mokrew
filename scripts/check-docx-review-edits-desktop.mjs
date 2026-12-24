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
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const reviewSource = 'docx-25-relief-valve-review.docx';
const batchSource = 'docx-26-tide-gate-revision-batches.docx';
const comparisonSource = 'docx-28-auxiliary-relay-original.docx';
const comparisonRevision = 'docx-28-auxiliary-relay-revised.docx';

const plainReview='docx-01-operations-handbook.docx';
export const comparisonPair=[comparisonSource,comparisonRevision];
export const reviewEditFixtures = [reviewSource, batchSource, comparisonSource, comparisonRevision, plainReview];

async function reopenReviewCopy({ host, workspace, project, savedChecklistSamples }, id, name, copyName) {
  const path = join(project, copyName);
  copyFileSync(join(project, name), path);
  const opened = await host.runtime.dispatch('document.open', { workspace: workspace.id, path });
  assert.notEqual(opened.id, id);
  const { word } = (await host.runtime.dispatch('document.preview', { id: opened.id })).content;
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, copyName));
  return word;
}

export async function checkDocxReviewEdits(context) {
  await checkDocxRevisionColors(context);
  await checkDocxRevisionBatches(context);
  await checkDocxComparison(context);
}

// DOCX-25 revision review and individual native resolutions.
export async function checkDocxRevisionColors({ openOffice, activeDocument, saveDocument, evaluate, until, shot,
  passed, hit, toggleMax, resize, project, savedChecklistSamples, host, call, mouseClick, ui, waitForForm, workspace }) {
  const name = reviewSource;
  const surface = '.document-body';
  const contents = () => evaluate(`${ui(surface)}.textContent`);
  const marker = id => `[data-word-revision="${id}"]`;
  const menu = label => `[role=menuitem][aria-label="${label}"]`;
  const displayMode = '[aria-label="修订显示"]';
  const reviewTab = '[role=tab][aria-label="审阅"]';
  const projected = mode => until(() => evaluate(`
    ${ui(surface)}?.dataset.wordReviewMode === ${JSON.stringify(mode)}
    && Boolean(${ui(surface + ' .office-page[data-document-page="2"]')})`), 'the two-page ' + mode + ' DOCX projection has mounted');
  const chooseMode = async (label, mode) => {
    const control = await evaluate(`(() => {
      const node = [...document.querySelectorAll(${JSON.stringify(displayMode + ':not(:disabled)')})].find(item => item.offsetWidth > 0);
      return node?.closest('.document-reading-controls') ? '.document-reading-controls' : '.document-ribbon';
    })()`);
    await mouseClick(control + ' ' + displayMode + ':not(:disabled)');
    await hit('display ' + mode, menu(label));
    await projected(mode);
  };
  const paragraphText = value => evaluate(`Array.from(${ui(surface)}.querySelectorAll('[data-paragraph]')).some(node =>
    node.textContent === ${JSON.stringify(value)})`);
  const scope = { host, workspace, project, savedChecklistSamples };
  await resize(1536, 960);
  await openOffice(name, '.office-page');
  const id = await activeDocument();
  const state = async () => (await host.runtime.dispatch('document.preview', { id })).content.word;
  const reviewIdentity = revisions => revisions.filter(item => ['410', '411', '417'].includes(item.id))
    .map(({ id, type, author, paragraphId }) => [id, type, author, paragraphId]);
  const [deletionIdentity, insertionIdentity, formatIdentity] = reviewIdentity((await state()).revisions);
  assert.deepEqual(deletionIdentity.slice(0, 3), ['410', 'delete', 'Marta Chen']);
  assert.deepEqual(insertionIdentity.slice(0, 3), ['411', 'insert', 'Luis Reed']);
  assert.deepEqual(formatIdentity.slice(0, 3), ['417', 'run-format', 'Marta Chen']);
  assert.ok(deletionIdentity[3] && insertionIdentity[3] && formatIdentity[3]);
  await projected('markup');
  await chooseMode('最终稿', 'final');
  assert.equal(await paragraphText('Joined instruction begins and ends at the isolation seal.'), true);
  assert.ok((await contents()).includes('Midday window 11:45') && !(await contents()).includes('Dawn window'));
  assert.ok((await contents()).includes('Added downstream inspection') && !(await contents()).includes('Retired bypass entry'));
  assert.equal(await evaluate(`${ui('p[data-paragraph]')}?.closest('.office-page')?.dataset.documentPage`), '1');
  passed('DOCX-R061');

  await chooseMode('原稿', 'original');
  assert.equal(await paragraphText('Route instruction begins and ends beside the status lamp.'), true);
  assert.ok((await contents()).includes('Dawn window 06:10') && !(await contents()).includes('Midday window'));
  assert.ok((await contents()).includes('Retired bypass entry') && !(await contents()).includes('Added downstream inspection'));
  passed('DOCX-R062');

  await chooseMode('标记视图', 'markup');
  const stableText = await contents();
  const css = selector => evaluate(`(() => {
    const mark = ${ui(selector)};
    const css = getComputedStyle(mark);
    return { visible: mark.dataset.wordRevisionVisible, color: css.color, decoration: css.textDecorationLine, caption: mark.title };
  })()`);
  const deletion = await css(marker('410'));
  const insertion = await css(marker('411'));
  assert.match(deletion.decoration, /line-through/u);
  assert.match(insertion.decoration, /underline/u);
  assert.match(deletion.caption, /Marta Chen/u);
  assert.match(insertion.caption, /Luis Reed/u);
  assert.equal(await evaluate(`${ui(marker('412'))}?.parentElement.textContent.trim()`), 'Joined instruction begins');
  assert.equal(await evaluate(`${ui(marker('413'))}?.closest('tr').textContent.includes('Added downstream inspection')`), true);
  assert.equal(await evaluate(`${ui(marker('417'))}?.textContent`), 'signal plate');
  passed('DOCX-R063');
  assert.notEqual(deletion.color, insertion.color);
  await hit('switch DOCX to edit mode', 'button.document-mode[aria-label="编辑"]');
  await hit('show Word review ribbon', reviewTab);
  const authors = '.office-word-review-authors';
  const showAuthors = async () => {
    if (!(await evaluate(`Boolean(${ui(authors)})`))) {
      await hit('open per-author marking controls', 'button[aria-label="修订作者"]:not(:disabled)');
    }
    await until(() => evaluate(`Boolean(${ui(authors + ' input[type="checkbox"]')})`), 'author checklist is ready');
  };
  await showAuthors();
  const marta = `${ui(authors)}.querySelectorAll('label')`;
  await evaluate(`Array.from(${marta}).find(label => label.textContent === 'Marta Chen').querySelector('input').click()`);
  assert.equal((await css(marker('410'))).visible, 'false');
  assert.equal((await css(marker('412'))).visible, 'false');
  assert.equal((await css(marker('411'))).visible, 'true');
  assert.equal(await contents(), stableText);
  await shot('checklist-docx-25-revision-author-hidden');
  await showAuthors();
  await evaluate(`Array.from(${marta}).find(label => label.textContent === 'Marta Chen').querySelector('input').click()`);
  await showAuthors();
  const color = authors + ' input[aria-label="Marta Chen · 标记颜色"]';
  await evaluate(`(() => {
    const input = ${ui(color)};
    input.value = '#7032a1';
    input.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  assert.equal((await css(marker('410'))).color, 'rgb(112, 50, 161)');
  assert.equal((await css(marker('412'))).color, 'rgb(112, 50, 161)');
  assert.equal((await css(marker('411'))).color, insertion.color);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  await until(() => evaluate('!document.querySelector(".office-word-review-authors")'), 'the author pane closes before switching revision display');
  await chooseMode('最终稿', 'final');
  await chooseMode('标记视图', 'markup');
  assert.equal((await css(marker('410'))).color, 'rgb(112, 50, 161)');
  assert.equal((await css(marker('411'))).color, insertion.color);
  await shot('checklist-docx-25-revision-author-color');

  const tracking = 'button[aria-label="修订"][aria-pressed]';
  await hit('enable Word tracking for a later edit', tracking + '[aria-pressed="false"]');
  await until(async () => (await state()).trackChanges && await evaluate(`Boolean(${ui(tracking + '[aria-pressed="true"]')})`),
    'file settings and ribbon both confirm change tracking');
  const point = await evaluate(`(() => {
    const line = [...${ui(surface)}.querySelectorAll('p[data-word-paper-text]')].find(node => node.textContent === 'Log each verified reading.');
    line.scrollIntoView({ block: 'center', inline: 'nearest' });
    const text = line.querySelector('span').firstChild;
    const caret = new Range();
    caret.setStart(text, text.length - 1); caret.collapse(true);
    const rect = caret.getBoundingClientRect();
    return { x: rect.left + .1, y: rect.top + rect.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
  await call('Input.insertText', { text: ' daily' });
  const inserted = async () => (await state()).revisions.some(item => item.type === 'insert' && item.text === ' daily')
    && await evaluate(`Array.from(${ui(surface)}.querySelectorAll('[data-word-revision]')).some(mark => mark.textContent === ' daily')`);
  await until(inserted, 'paper typing paints a native tracked insertion');
  await hit('undo tracked paper typing', '.office-quick-actions button[aria-label="撤销"]');
  await until(async () => !(await state()).revisions.some(item => item.type === 'insert' && item.text === ' daily')
    && await evaluate(`!Array.from(${ui(surface)}.querySelectorAll('[data-word-revision]')).some(mark => mark.textContent === ' daily')
      && Boolean(document.querySelector('.office-quick-actions button[aria-label="重做"]:enabled'))`),
  'undo removes the tracked insertion from both the document and paper and enables redo');
  await hit('redo tracked paper typing', '.office-quick-actions button[aria-label="重做"]');
  await until(inserted, 'redo restores the same native tracked insertion');
  passed('DOCX-E252');

  async function resolve(label, revisionId, targetId) {
    await until(() => evaluate(`Boolean(${ui(marker(targetId))})`), 'the exact revision is selectable');
    await evaluate(`${ui(marker(targetId))}.scrollIntoView({ block: 'center' })`);
    await mouseClick(marker(targetId));
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    await hit('open ' + label, `button[aria-label="${label}"]:not(:disabled)`);
    const form = '.form-popover';
    const select = form + ' select[aria-label="修订"]';
    await until(() => evaluate(`Boolean(${ui(select)})`), 'individual revision form');
    assert.equal(await evaluate(`${ui(select)}.value`), revisionId);
    await hit('apply ' + label, form + ' button[type="submit"]');
    await waitForForm();
    await until(async () => !(await state()).revisions.some(item => item.id === revisionId)
      && await evaluate(`!${ui(marker(revisionId))}`), 'the exact revision disappears from the native document and the page');
  }
  await resolve('接受修订', '411', '411');
  assert.ok((await state()).revisions.some(item => item.id === '410'));
  assert.ok((await contents()).includes('Midday window 11:45'));
  passed('DOCX-E253');
  await resolve('拒绝修订', '410', '410');
  assert.ok((await contents()).includes('Dawn window 06:10') && (await contents()).includes('Midday window 11:45'));
  passed('DOCX-E254');
  await saveDocument();
  const saved = await reopenReviewCopy(scope, id, name, 'docx-25-desktop-review.docx');
  assert.deepEqual(reviewIdentity(saved.revisions), [formatIdentity]);
  assert.equal(saved.comments[0].text, 'Keep the signed card with the inspection photographs.');
  assert.ok(saved.revisions.some(item => item.type === 'insert' && item.text === ' daily'));
  passed('DOCX-P419', 'DOCX-E250', 'DOCX-E251');
  await shot('checklist-docx-review-modes');
  await toggleMax(false);
  await resize(1280, 900);
}

// DOCX-26 author batches, source selections and paired moves.
export async function checkDocxRevisionBatches({ mouseClick, openOffice, activeDocument, saveDocument, evaluate, until, shot,
  passed, hit, toggleMax, resize, project, savedChecklistSamples, host, ui, workspace }) {
  const name = batchSource;
  const surface = '.document-body';
  const marker = id => `[data-word-revision="${id}"]:not([data-word-revision-badge])`;
  const menu = label => `[role=menuitem][aria-label="${label}"]`;
  const action = label => `button[aria-label="${label}"]:not(:disabled)`;
  const reviewTab = '[role=tab][aria-label="审阅"]';
  const group = id => `[data-word-move-group="${id}"]`;
  await resize(1536, 960);
  await openOffice(name, '.office-page[data-document-page="2"]');
  if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="编辑"]') + ')')) {
    await hit('edit the tracked DOCX', 'button.document-mode[aria-label="编辑"]');
  }
  await hit('open the review ribbon', reviewTab);
  const rejectSelected = 'button[aria-label="拒绝选区修订"]';
  await until(() => evaluate(`Boolean(${ui(rejectSelected + ':disabled')})`),
    'the selection-specific action is disabled without a native revision range');
  const id = await activeDocument();
  const state = async () => (await host.runtime.dispatch('document.preview', { id })).content.word;
  const pending = async () => (await state()).revisions.map(item => item.id).sort();
  const initial = ['610','611','612','613','614','621','623','632','637'];
  assert.deepEqual(await pending(), initial);
  const status = () => host.runtime.dispatch('document.status', { id });
  const scope = { host, workspace, project, savedChecklistSamples };
  const saveReview = async (copyName, ids) => {
    await saveDocument();
    const word = await reopenReviewCopy(scope, id, name, copyName);
    assert.deepEqual(word.revisions.map(item => item.id).sort(), ids);
    assert.equal(word.comments[0].text, 'Match this card to the calibration record before filing.');
    return word;
  };
  const ready = (ids, evidence, description) => until(async () => JSON.stringify(await pending()) === JSON.stringify(ids)
    && await evaluate(evidence), description);
  const undo = async () => {
    await hit('undo one native revision action', '.office-quick-actions ' + action('撤销'));
    await ready(initial, 'Boolean(' + ui(marker('610')) + ') && Boolean(' + ui(marker('613')) + ')'
      + ' && Boolean(' + ui(marker('623')) + ')', 'one undo restores all source marks and the second page');
  };

  const beforeAuthor = (await status()).revision;
  const authorRemainder = ['611', '613', '614', '632', '637'];
  await hit('list the exact revision authors and logical counts', action('按作者接受修订'));
  await until(() => evaluate('Boolean(' + ui(menu('marta chen · 1')) + ')'), 'case-distinct authors are independent');
  await hit('accept the three changes by Marta Chen', menu('Marta Chen · 3'));
  await ready(authorRemainder, '!' + ui(marker('610')) + ' && !' + ui(marker('621')),
    'author accept removes only the exact author and both sides of her move');
  assert.equal((await status()).revision, beforeAuthor + 1);
  assert.equal((await state()).comments[0].text, 'Match this card to the calibration record before filing.');
  await saveReview('docx-26-author-accepted.docx', authorRemainder);
  await shot('checklist-docx-26-author-batch-accepted');
  passed('DOCX-E255');
  await undo();

  const firstSelector = marker('611');
  const lastSelector = marker('613');
  await evaluate(`(() => {
    const first = ${ui(firstSelector)};
    const last = ${ui(lastSelector)};
    const selection = window.getSelection();
    selection.setBaseAndExtent(last.firstChild, 8, first.firstChild, 0);
    const bounds = first.getBoundingClientRect();
    first.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, button: 0, clientX: bounds.x + 1, clientY: bounds.y + 1 }));
  })()`);
  const beforeSelection = (await status()).revision;
  const selectionRemainder = ['610', '614', '621', '623', '632', '637'];
  await hit('show the changes intersecting a reversed two-paragraph selection', rejectSelected + ':not(:disabled)');
  await hit('reject the three intersecting revisions', menu('拒绝 3 条修订'));
  await ready(selectionRemainder, '!' + ui(marker('611')) + ' && !' + ui(marker('613')) + ' && Boolean(' + ui(marker('610')) + ')',
    'touching the previous mark leaves it pending and partially selected text is restored as whole changes');
  assert.equal((await status()).revision, beforeSelection + 1);
  assert.ok((await evaluate(ui(surface) + '.textContent')).includes('Use the west access door.'));
  const afterSelection = await saveReview('docx-26-selection-rejected.docx', selectionRemainder);
  assert.ok(afterSelection.blocks.some(item => item.type === 'paragraph' && item.text.includes('Use the west access door.')));
  await shot('checklist-docx-26-selection-revisions-rejected');
  passed('DOCX-E256', 'DOCX-U011');
  await undo();

  const chooseMove = async (revision, label) => {
    await clickWordRibbon({evaluate,mouseClick,until},action('成组处理移动'));
    await hit('choose tracked move '+revision+' '+label,group(revision)+' '+action(label));
  };
  async function navigate(side, page, revision) {
    await chooseMove('632', side === 'source' ? '定位移动来源' : '定位移动目标');
    const match = marker(revision) + '[data-word-revision-located]';
    await until(() => evaluate(`${ui(match)}?.closest('[data-document-page]')?.dataset.documentPage === ${JSON.stringify(page)}`),
      'the tracked move location is highlighted on page ' + page);
  }
  await navigate('source', '1', '632');
  await navigate('destination', '2', '637');
  await chooseMove('621', '接受整组移动');
  await ready(['610','611','612','613','614','632','637'], '!' + ui(marker('621')) + ' && !' + ui(marker('623')),
    'accepting the inline move removes source and destination marks together');
  await chooseMove('632', '拒绝整组移动');
  await ready(['610','611','612','613','614'], '!' + ui(marker('632')) + ' && !' + ui(marker('637')),
    'rejecting the paragraph move restores only its source wording');
  const paragraph = text => (stateValue => stateValue.blocks.filter(item => item.type === 'paragraph' && item.text.includes(text)));
  assert.equal(paragraph('the counterweight transfer')(await state()).length, 1);
  assert.equal(paragraph('Photograph the handwheel')(await state()).length, 1);
  const loaded = await saveReview('docx-26-desktop-moves.docx', ['610', '611', '612', '613', '614']);
  const data = readFileSync(join(project, name));
  const xml = Buffer.from(unzipSync(data)['word/document.xml']).toString();
  assert.doesNotMatch(xml, /<w:move(?:From|To)/u);
  assert.equal(loaded.revisions.filter(item => item.pairedRevisionId).length, 0);
  assert.equal(paragraph('the counterweight transfer')(loaded).length, 1);
  assert.equal(paragraph('Photograph the handwheel')(loaded).length, 1);
  await shot('checklist-docx-26-revision-batches');
  passed('DOCX-E257');
  await toggleMax(false);
  await resize(1280, 900);
}

// DOCX-28 compare independent snapshots and merge only the chosen differences.
export async function checkDocxComparisonReport(context){
  return checkDocxComparison({...context,reportOnly:true});
}

export async function checkDocxComparison({ nativeTool, reportOnly=false, reopenSavedOffice, call, openOffice, activeDocument, saveDocument, evaluate, until, shot, passed, mouseClick,
  hit, toggleMax, resize, project, savedChecklistSamples, host, ui, valueOf, workspace, waitForFolder, pickerRow,
  pickerButton }) {
  const source = comparisonSource;
  const revised = comparisonRevision;
  const sourceBytes = readFileSync(join(project, source));
  const revisedBytes = readFileSync(join(project, revised));
  const dialog = '.word-compare-dialog[open]';
  const change = id => dialog + ' [data-word-compare-change="word-change-' + id + '"]';
  const action = title => 'button[aria-label="' + title + '"]';
  const expected = ['text', 'text', 'insert-paragraph', 'delete-paragraph', 'run-format', 'paragraph-format', 'text'];
  const compareItem='[role=menuitem][aria-label="比较…"]';
  const ribbonMenu=async()=>{
    await clickWordRibbon({evaluate,mouseClick,until},action('比较')+'[aria-haspopup=menu]');
    await until(()=>evaluate('Boolean('+ui(compareItem)+')'),'compare menu');
    const labels=await evaluate('Array.from(document.querySelectorAll(".menu [role=menuitem]"),n=>[n.ariaLabel,n.disabled])');
    assert.deepEqual(labels,[['比较…',false],['显示源文档',true]]);
  };
  const changes = () => evaluate(`Array.from(document.querySelectorAll('${dialog} [data-word-compare-change]'), item => item.dataset.kind)`);
  const choose = async (toolbar,cancel=false) => {
    if(nativeTool)await nativeTool('比较…');
    else if(toolbar==='.office-ribbon-body'){
      await ribbonMenu();
      await mouseClick(compareItem);
    }else await hit('open the Word comparison source picker', toolbar + ' ' + action('比对 DOCX'));
    await waitForFolder(project);
    const candidate = pickerRow(join(project, revised));
    await until(() => evaluate(`Boolean(${candidate})`), 'the revised DOCX is available in the workspace');
    await evaluate(`${candidate}.click(); ${pickerButton('确认')}.click()`);
    const prompt=dialog+' .word-compare-warning:not([hidden])';
    await until(()=>evaluate('!!'+ui(prompt)),'existing revisions are treated as accepted for comparison');
    assert.deepEqual(await changes(),[]);
    if(cancel){
      await shot('top-235-existing-changes');
      await hit('cancel comparison without accepting revisions',prompt+' '+action('取消'));
      await until(()=>evaluate('!'+ui(dialog)),'return without comparing');
      assert.deepEqual(readFileSync(join(project,source)),sourceBytes);
      assert.deepEqual(readFileSync(join(project,revised)),revisedBytes);
      return;
    }
    await hit('compare projected final versions only',prompt+' '+action('继续比较'));
    await until(async () => JSON.stringify(await changes()) === JSON.stringify(expected), 'the Word comparison shows seven independent changes');
    const layout=dialog+' select[aria-label="结果视图"]';
    assert.equal(await evaluate('document.querySelectorAll(".word-compare-source").length'),2);
    assert.ok(await evaluate('document.querySelector(".word-compare-combined").textContent.includes("08:15")'));
    const prefix=toolbar==='.document-reading-controls'?'top-235-':'top-235-edit-';
    const mark=()=>evaluate('Array.from(document.querySelectorAll(".word-compare-combined [data-active=true]"),e=>[e.localName,e.textContent])');
    for(const [index,[direction,tag,term]] of [['下一处差异','del','07:30'],['下一处差异','ins','08:15'],['上一处差异','del','07:30']].entries()){
      await hit('comparison navigation '+(index+1),dialog+' '+action(direction));
      assert.deepEqual(await mark(),[[tag,term]]);
      await shot(prefix+'step-'+(index+1));
    }
    await shot(prefix+'three-views');
    if(toolbar==='.office-ribbon-body'){
      const choice=dialog+' select[aria-label="显示源文档"]';
      for(const [key,files] of [['original',[source]],['revision',[revised]],['none',[]],['both',[source,revised]]]){
        await valueOf(choice,key);
        const shown=await evaluate('Array.from(document.querySelectorAll(".word-compare-columns span")).filter(e=>e.getClientRects().length).map(e=>e.textContent)');
        assert.equal(shown.length,files.length);
        files.forEach((f,i)=>assert.ok(shown[i].includes(f)));
        assert.equal(await evaluate('Array.from(document.querySelectorAll(".word-compare-source")).filter(n=>n.getClientRects().length).length'),files.length);
        assert.deepEqual(await mark(),[['del','07:30']]);
        await hit('retained change when switching source visibility',dialog+' '+action('下一处差异'));
        assert.deepEqual(await mark(),[['ins','08:15']]);
        await shot(prefix+key);
        await hit('return to the deletion in the same change',dialog+' '+action('上一处差异'));
      }
    }
    await valueOf(layout,'parallel');
    assert.equal(await evaluate('document.querySelectorAll(".word-compare-source").length'),0);
    await valueOf(layout,'result');
  };
  await resize(1536, 960);
  if(!reportOnly){
    const before=readFileSync(join(project,plainReview));
    await openOffice(plainReview,'.office-page');
    if(await evaluate('Boolean('+ui('.document-mode[aria-label="编辑"]')+')'))
      await hit('edit the local handbook','.document-mode[aria-label="编辑"]');
    await hit('open review before comparing','[role="tab"][aria-label="审阅"]');
    await ribbonMenu();
    await shot('top-235-disabled');
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await until(()=>evaluate('!'+ui(compareItem)),'dismiss comparison menu');
    assert.deepEqual(readFileSync(join(project,plainReview)),before);
    await toggleMax(false);
  }
  await openOffice(source, '.office-page[data-document-page="2"]');
  if(nativeTool){
    if(await evaluate('Boolean('+ui('.document-mode[aria-label="编辑"]')+')'))
      await hit('edit the local source','.document-mode[aria-label="编辑"]');
  }else if (await evaluate('Boolean(' + ui('.document-mode[aria-label="只读"]') + ')')) await hit('show the original in the reader', '.document-mode[aria-label="只读"]');
  if(!reportOnly)await choose('.document-reading-controls',true);
  await choose('.document-reading-controls');
  const id = await activeDocument();
  const more=dialog+' '+action('更多');
  await hit('show individual comparison options',more);
  const option=name=>dialog+' .word-compare-options input[name="'+name+'"]';
  assert.equal(await evaluate(ui(option('insertions'))+'.disabled'),true);
  for (const key of ['insertions','tables','comments','notes','boxes','matchCase','fields','stories'])
    assert.equal(await evaluate(ui(option(key))+'.checked'),true);
  await hit('exclude the table without losing text changes',option('tables'));
  assert.deepEqual(await changes(),expected.slice(0,-1));
  assert.equal(await evaluate('document.querySelectorAll(".word-compare-excerpts mark").length>0'),true);
  await shot('top-235-filter-table');
  if(reportOnly){
    await hit('generate a new DOCX report from the six visible changes',dialog+' '+action('新建差异报告'));
    const body='.document-body .office-page';
    const report=()=>evaluate('Array.from(document.querySelectorAll("'+body+' p[data-word-paper-text]"),n=>n.innerText).join("\\n")');
    await until(async()=>await activeDocument()!==id && (await report()).includes('文档比较'),'show new comparison report');
    const text=await report();
    assert.ok(text.includes('07:30')&&text.includes('08:15')&&text.includes('blue')&&text.includes('green'),text);
    assert.ok(text.includes(source)&&text.includes(revised)&&!text.includes('SR-18')&&!text.includes('SR-27'));
    await hit('undo comparison report generation','.office-quick-actions '+action('撤销')+':enabled');
    await until(async()=>!(await report()).trim(),'new draft is blank after undo');
    await hit('redo comparison report generation','.office-quick-actions '+action('重做')+':enabled');
    await until(async()=>await report()===text,'redo restores only the filtered report');
    assert.deepEqual(readFileSync(join(project,source)),sourceBytes);
    assert.deepEqual(readFileSync(join(project,revised)),revisedBytes);
    await shot('top-235-new-report');
    const reportLines=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.word.blocks.map(p=>p.text);
    const contents=await reportLines();
    const base='DOCX-T235-comparison';
    await hit('open file menu for report','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('save comparison report separately','[role=menuitem][aria-label="另存为"]');
    await waitForFolder(project);
    await evaluate('document.querySelector(".path-picker[open] .path-picker-details input").select()');
    await call('Input.insertText',{text:base});
    await hit('save a new comparison file','.path-picker[open] .path-picker-accept:enabled');
    const fileName=base+'.docx';
    await until(()=>evaluate('!!document.querySelector(\'.tab button.title[aria-label="'+fileName+'"]\')'),'report tab now points to a file');
    await reopenSavedOffice(fileName,body);
    assert.deepEqual(await reportLines(),contents,'saved AST retains all paragraphs and their order');
    const visible=await evaluate('Array.from(document.querySelectorAll(".document-body .office-page"),n=>n.textContent).join("")');
    assert.ok(visible.includes('07:30')&&visible.includes('08:15')&&visible.includes('blue')&&visible.includes('green')&&!visible.includes('SR-27'),visible);
    assert.deepEqual(readFileSync(join(project,source)),sourceBytes);
    assert.deepEqual(readFileSync(join(project,revised)),revisedBytes);
    if(savedChecklistSamples)copyFileSync(join(project,fileName),join(savedChecklistSamples,fileName));
    await shot('top-235-report-reopened');
    passed('DOCX-T235-report');
    return;
  }
  await hit('restore the table and its merge address',option('tables'));
  assert.deepEqual(await changes(),expected);
  await hit('collapse individual comparison options',more);
  const located = () => evaluate(`Array.from(document.querySelectorAll('${dialog} mark[data-active="true"]'), mark => mark.textContent)`);
  await hit('locate the second difference in the same paragraph', change(2) + ' [data-word-compare-locate]');
  assert.deepEqual(await located(), ['blue', 'green']);
  await hit('locate the changed value in the two-page Word table', change(7) + ' [data-word-compare-locate]');
  assert.deepEqual(await located(), ['SR-18', 'SR-27']);
  const swap = dialog+' '+action('互换原稿与修订稿');
  const verifyOrder = async (left,right) => {
    await until(async () => (await changes()).length === expected.length, 'compare with swapped AST inputs');
    const names=await evaluate('Array.from(document.querySelectorAll("'+dialog+' .word-compare-columns span"),n=>n.textContent)');
    assert.ok(names[0].includes(left) && names[1].includes(right));
  };
  await hit('swap original and revised snapshots',swap);
  await verifyOrder(revised,source);
  await hit('second difference in reverse order',change(2)+' [data-word-compare-locate]');
  assert.deepEqual(await located(),['green','blue']);
  await hit('previous in reversed order',dialog+' '+action('上一处差异'));
  assert.notDeepEqual(await located(),['green','blue']);
  await hit('next in reversed order',dialog+' '+action('下一处差异'));
  assert.deepEqual(await located(),['green','blue']);
  await shot('top-235-reversed');
  await hit('swap both snapshots back',swap);
  await verifyOrder(source,revised);
  const filter = dialog+' select[aria-label="差异类型"]';
  await valueOf(filter,'format');
  assert.deepEqual(await changes(),['run-format','paragraph-format']);
  await shot('docx-format-differences');
  await valueOf(filter,'text');
  assert.deepEqual(await changes(),expected.filter(kind=>!kind.includes('format')));
  await valueOf(filter,'all');
  const unit = dialog + ' select[aria-label="比对粒度"]';
  await valueOf(unit, 'character');
  await until(async () => (await changes()).length > expected.length, 'character comparison splits the word-level differences');
  await valueOf(unit, 'word');
  await until(async () => (await changes()).length === expected.length, 'word grouping restores exact terminology changes');
  assert.equal(await evaluate(`${ui(dialog + ' ' + action('合并所选差异'))}.disabled`), true);
  assert.deepEqual(readFileSync(join(project, source)), sourceBytes);
  assert.deepEqual(readFileSync(join(project, revised)), revisedBytes);
  await shot('checklist-docx-28-compare');
  await hit('close the read-only Word comparison', dialog + ' ' + action('关闭比对'));
  await until(async () => await evaluate(`!document.querySelector('${dialog}')`), 'comparison has closed');
  assert.deepEqual(readFileSync(join(project, source)), sourceBytes);
  assert.deepEqual(readFileSync(join(project, revised)), revisedBytes);
  await shot('top-235-closed');
  passed('DOCX-E258');

  await hit('edit the original DOCX to select changes for merge', '.document-mode[aria-label="编辑"]');
  await hit('switch to the review ribbon', '[role="tab"][aria-label="审阅"]');
  await choose('.office-ribbon-body');
  await hit('close from review without merging', dialog + ' ' + action('关闭比对'));
  await until(async()=>await evaluate('!'+ui(dialog)),'return from review comparison');
  assert.deepEqual(readFileSync(join(project,source)),sourceBytes);
  assert.deepEqual(readFileSync(join(project,revised)),revisedBytes);
  passed('UI-T235','UI-L095','UI-L096');
  await choose('.office-ribbon-body');
  await hit('select one change before switching', change(1) + ' input[type="checkbox"]');
  await hit('swap from edit mode',swap);
  await verifyOrder(revised,source);
  assert.ok(await evaluate(ui(dialog+' '+action('合并所选差异'))+'.disabled'));
  assert.ok(await evaluate(ui(change(1)+' input[type=checkbox]')+'.disabled'));
  await hit('return to the open source',swap);
  await verifyOrder(source,revised);
  assert.equal(await evaluate(ui(change(1)+' input[type=checkbox]')+'.checked'),false);
  await hit('select only the new time', change(1) + ' input[type="checkbox"]');
  await hit('select only the changed character format', change(5) + ' input[type="checkbox"]');
  assert.equal(await evaluate(`document.querySelectorAll('${dialog} [data-word-compare-change] input:checked').length`), 2);
  await hit('merge only the two selected DOCX differences', dialog + ' ' + action('合并所选差异') + ':not(:disabled)');
  const word = async () => (await host.runtime.dispatch('document.preview', { id })).content.word;
  const schedule = word => word.blocks.find(block => block.id === 'word:para:28A00005');
  await until(async () => !(await evaluate(`Boolean(${ui(dialog)})`)) && schedule(await word()).text.includes('08:15, then file the blue'),
    'merged time refreshes the original Word preview and the unselected color stays blue');
  const content = await word();
  const emphasis = content.blocks.find(block => block.id === 'word:para:28A0000C').runs.find(run => run.text === 'Incoming operator initials');
  assert.ok(emphasis.bold && emphasis.italic);
  assert.deepEqual(content.revisions.map(revision => [revision.id, revision.author]), [['278', 'Dara Voss']]);
  assert.equal(content.blocks.find(block => block.type === 'table').rows[1].cells[1].blocks[0].text, 'SR-18');
  await hit('undo the selected merge', '.office-quick-actions ' + action('撤销') + ':not(:disabled)');
  await until(async () => schedule(await word()).text.includes('07:30, then file the blue'), 'one undo restores the original time and format');
  await hit('redo the exact native merge', '.office-quick-actions ' + action('重做') + ':not(:disabled)');
  await until(async () => schedule(await word()).text.includes('08:15, then file the blue'), 'native redo reapplies the same chosen differences');
  await saveDocument();
  const saved = await reopenReviewCopy({ host, workspace, project, savedChecklistSamples }, id, source, 'docx-28-desktop-saved.docx');
  assert.match(schedule(saved).text, /08:15, then file the blue/u);
  assert.ok(saved.blocks.find(block => block.id === 'word:para:28A0000C').runs.some(run =>
    run.text === 'Incoming operator initials' && run.bold && run.italic));
  assert.deepEqual(saved.revisions.map(revision => [revision.id, revision.author]), [['278', 'Dara Voss']]);
  assert.deepEqual(readFileSync(join(project, revised)), revisedBytes);
  await shot('checklist-docx-28-merge');
  await reopenSavedOffice(source,'.office-page[data-document-page="2"]');
  const cold=(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.word;
  assert.equal(schedule(cold).text,schedule(saved).text);
  assert.deepEqual(cold.revisions.map(r=>[r.id,r.author]),[['278','Dara Voss']]);
  assert.equal(cold.blocks.find(b=>b.type==='table').rows[1].cells[1].blocks[0].text,'SR-18');
  assert.ok(cold.blocks.find(b=>b.id==='word:para:28A0000C').runs.some(r=>
    r.text==='Incoming operator initials'&&r.bold&&r.italic));
  assert.deepEqual(readFileSync(join(project,revised)),revisedBytes);
  await shot('checklist-docx-28-merge-reopened');
  passed('DOCX-E259');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkDocxTrackedMove({ openOffice, activeDocument, saveDocument, reopenSavedOffice, evaluate,
  until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, host, ui }) {
  const surface = '.document-body .office-page[data-document-page="2"]';
  const source = 'word:para:00000136';
  const destination = 'word:para:0000013C';
  const text = 'inspection instructions';
  const author = 'Jules March';
  const offset = 'The next two '.length;
  const targetOffset = 'The remaining '.length;
  const textAt = paragraph => evaluate(ui('[data-paragraph=' + JSON.stringify(paragraph) + ']') + '?.textContent');
  await resize(1536, 960);
  await openOffice(batchSource, surface);
  const id = await activeDocument();
  await hit('edit the original Word source', 'button.document-mode[aria-label="编辑"]');
  await hit('open the Review ribbon', '[role=tab][aria-label="审阅"]');
  await hit('enable native revision tracking', 'button[aria-label="修订"][aria-pressed="false"]');
  const state = id => host.runtime.dispatch('document.preview', { id }).then(result => result.content.word);
  await until(async () => (await state(id)).trackChanges, 'the AST enables native revision tracking');
  assert.equal((await textAt(source)).slice(offset, offset + text.length), text);
  await host.runtime.dispatch('document.command', { id, command: {
    kind: 'word.moveText', startParagraphId: source, startOffset: offset, endParagraphId: source,
    endOffset: offset + text.length, targetParagraphId: destination, targetOffset, revisionAuthor: author,
  } });
  const pair = async id => {
    const revisions = (await state(id)).revisions.filter(item => item.author === author);
    assert.equal(revisions.length, 2);
    const from = revisions.find(item => item.type === 'move-from');
    const to = revisions.find(item => item.type === 'move-to');
    assert.equal(from.paragraphId, source);
    assert.equal(to.paragraphId, destination);
    assert.equal(from.text, text);
    assert.equal(to.text, text);
    assert.equal(from.pairedRevisionId, to.id);
    assert.equal(to.pairedRevisionId, from.id);
    assert.equal(from.moveName, to.moveName);
    assert.ok(from.moveName);
    return { from, to };
  };
  const { from, to } = await pair(id);
  const marker = revisionId => '.document-body [data-word-revision=' + JSON.stringify(revisionId) + ']:not([data-word-revision-badge])';
  const painted = () => evaluate(`${ui(marker(from.id))}?.textContent === ${JSON.stringify(text)}
    && ${ui(marker(to.id))}?.textContent === ${JSON.stringify(text)}`);
  await until(painted, 'both newly authored tracked ranges appear on the Word canvases');
  await saveDocument();
  const path = join(project, batchSource);
  const xml = Buffer.from(unzipSync(readFileSync(path))['word/document.xml']).toString();
  for (const side of ['From', 'To']) {
    const marker = new RegExp('<w:move' + side + 'RangeStart\\b[^>]*w:id="([0-9]+)"[^>]*w:name="' + from.moveName + '"[^>]*/>', 'u');
    const range = marker.exec(xml);
    assert.ok(range, 'the compiled package contains the named ' + side + ' range');
    assert.match(xml, new RegExp('<w:move' + side + 'RangeEnd\\b[^>]*w:id="' + range[1] + '"', 'u'));
  }
  await reopenSavedOffice(batchSource, surface);
  assert.deepEqual(await pair(await activeDocument()), { from, to });
  await until(painted, 'the original and destination revisions render after opening the compiled package');
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'docx-26-new-paired-move-reopened.docx'));
  await shot('docx-26-new-paired-move-reopened');
  passed('DOCX-C026');
  await toggleMax(false);
  await resize(1280, 900);
}
