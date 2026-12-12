import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { strFromU8, unzipSync } from 'fflate';
import { useMacInput } from './check-pdf-ime-desktop.mjs';

const source = 'docx-46-cedar-well-input-clipboard.docx';
const stories = 'docx-22-relay-cabinet-stories.docx';
const authoredPage = 'docx-42-northbank-inspection-reader.docx';
const linkedBoxes = 'docx-71-spillway-textbox-dispatch.docx';
const repeatedTable = 'docx-03-repeated-table-headers.docx';
export const paperVisualFixtures = [source, stories];
export const paperLocaleFixtures = ['docx-66-cedar-well-trilingual-wrapping.docx'];
export const paperCollectedRangeFixtures = ['docx-84-basin-noncontinuous-copy-source.docx'];
export const paperThemeFixtures = [authoredPage];
export const paperColorPaletteFixtures = ['docx-73-south-reach-theme-schemes.docx'];
export const paperStyleGalleryFixtures = ['docx-18-named-style-inheritance.docx'];
export const paperGridlineFixtures = ['docx-95-transitional-print-handover.docx'];
export const paperLinkedBoxFixtures = [linkedBoxes];
export const paperExistingBoxFixtures = ['docx-98-wps-vendor-text-box.docx'];
export const paperTableScrollFixtures = [repeatedTable];
export const paperPictureFixtures = ['docx-23-valve-marker-pictures.docx'];
export const paperFloatingFixtures = ['docx-24-gantry-clearance-anchors.docx'];
export const paperKeyboardFixtures = [source, ...paperFloatingFixtures];
export const paperInspectorFixtures = [source, ...paperFloatingFixtures];
export const paperFloatingMoveFixtures = [...paperFloatingFixtures, 'docx-97-basin-native-groups.docx'];
export const paperFloatingEdgeFixtures = [source, ...paperFloatingFixtures];
export const paperObjectPaneFixtures = [...paperFloatingFixtures, 'mokrew-docx-visual-locked-picture-anchor-20261210-01.docx'];
export const paperShapeAdjustmentFixtures = ['docx-92-basin-shape-guides.docx'];
export const paperConnectorFixtures = ['mokrew-docx-visual-native-connector-20261210-01.docx'];
export const paperShapeHitFixtures = ['docx-97-basin-native-groups.docx', ...paperConnectorFixtures];
export const paperInlineObjectFixtures = [...paperPictureFixtures, 'docx-07-fields-drawing-math.docx'];
export const paperInlineEquationFixtures = ['docx-33-reservoir-flow-equations.docx', 'mokrew-docx-visual-protected-equation-20261211-01.docx'];
export const paperEquationSlotFixtures = [paperInlineEquationFixtures[0]];
export const paperInlineRangeFixtures = [...paperPictureFixtures, 'docx-52-caption-note-register.docx', 'docx-27-spillway-relay-comment-threads.docx'];
export { proofingFixtures as paperSpellingFixtures } from './check-docx-proofing-desktop.mjs';
export const paperHyperlinkFixtures = ['docx-16-character-formatting.docx'];
export const paperNoteFixtures = ['docx-12-footnotes-across-pages.docx', 'docx-52-caption-note-register.docx'];
export const paperWritingDirectionFixtures = ['docx-04-multilingual-formatting.docx', 'docx-53-cedar-well-east-asian-typography.docx'];
export const paperWordSelectionFixtures = [source, paperWritingDirectionFixtures[0], paperHyperlinkFixtures[0]];
export const paperTripleFixtures = [source, paperHyperlinkFixtures[0], paperPictureFixtures[0]];
export const paperHeadingTreeFixtures = ['docx-51-heading-contents.docx'];
export const paperListFixtures = ['docx-19-operating-procedures-numbering.docx'];
export const paperFormattingMarkFixtures = ['docx-38-intake-typography-log.docx', 'docx-02-mixed-sections.docx'];
export const paperGlyphHitFixtures = [paperFormattingMarkFixtures[0]];
export const paperSectionColumnFixtures = ['docx-10-section-columns-and-breaks.docx'];
export const paperParagraphSurfaceFixtures = ['docx-17-paragraph-surfaces-and-tabs.docx'];
export const paperContentWidgetFixtures = ['docx-39-west-reach-calibration-release.docx', 'docx-43-east-canal-shift-register.docx'];
export const paperOverlayThemeFixtures = [paperPictureFixtures[0], paperContentWidgetFixtures[0]];
export const paperFieldMarkFixtures = ['docx-07-fields-drawing-math.docx', paperContentWidgetFixtures[0]];
export const paperBookmarkFixtures = [paperFieldMarkFixtures[0], 'mokrew-docx-visual-missing-bookmark-20261211-01.docx'];
export const paperPlaceholderFixtures = ['mokrew-docx-visual-placeholder-20261210-01.docx'];
export const paperReviewNavigationFixtures = ['docx-25-relief-valve-review.docx', 'docx-27-spillway-relay-comment-threads.docx'];
export const paperCommentCardFixtures = [paperReviewNavigationFixtures[1]];
export const paperPermissionFixtures = ['docx-54-editable-ranges.docx'];
export const paperCleanupFixtures = [source, ...paperPictureFixtures];
const empty = 'docx-86-empty-paper.docx';
const tableIme = 'docx-21-valve-handover-table-layout.docx';
export const paperSelectionBandFixtures = [source, tableIme];
export const paperShortcutFixtures = [source, tableIme];
export const paperMacImeFixtures = [source, empty, tableIme, paperContentWidgetFixtures[0], linkedBoxes];
export const paperTableHandleFixtures = [tableIme];
export const paperTableMoveScopeFixtures = [repeatedTable, 'docx-02-mixed-sections.docx'];
export const paperFloatingTableMoveFixtures = ['docx-68-south-reach-grid-and-floating-table.docx'];
export const paperTableBandFixtures = [tableIme, repeatedTable];
export const paperBandSelectionFixtures = [repeatedTable, 'docx-29-gate-signal-handoff-accessible-order.docx'];
export const paperCellEditingFixtures = [tableIme, repeatedTable, 'docx-20-reservoir-table-register.docx'];
export const paperTouchFixtures = [source, tableIme];
export const paperGeometryFixtures = [source, tableIme];
export const paperToolbarTargetFixtures = [source, tableIme, paperPictureFixtures[0], paperExistingBoxFixtures[0], stories];
export const paperLongFixture = ['docx-32-river-gate-asset-register.docx'];
export const paperNestedTableFixtures = ['docx-20-reservoir-table-register.docx'];
export const paperTableInsertFixtures = [tableIme, repeatedTable];
export const paperStoryFixtures = [stories, empty];
const paper = '.document-body .office-page';
const paragraph = id => paper + ' p[data-paragraph="word:para:000046' + id + '"]';
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';

function driver(context) {
  const { evaluate, call, ui, until, openOffice, mouseClick, activeDocument, host } = context;
  const observe = selector => until(() => evaluate('Boolean(' + ui(selector) + ')'), selector);
  const scenario = async name => {
    await openOffice(name, '.office-page');
    if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="编辑"]') + ')')) await mouseClick('button.document-mode[aria-label="编辑"]');
    await observe(ribbon);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const clickGlyph = async (selector, offset, clicks = [1]) => {
    const point = await evaluate(`(() => {
      const node = ${ui(selector)};
      node.scrollIntoView({ block: 'center', inline: 'nearest' });
      const iterator = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
      let target = iterator.nextNode(), offset = ${offset};
      while (target && target.length < offset) { offset -= target.length; target = iterator.nextNode(); }
      const range = new Range();
      range.setStart(target, offset); range.collapse(true);
      const surface = node.closest('.document-body');
      let rect = range.getBoundingClientRect();
      if (surface) {
        const viewport = surface.getBoundingClientRect();
        if (rect.top < viewport.top + 8 || rect.bottom > viewport.bottom - 8) {
          surface.scrollTop += rect.top - (viewport.top + viewport.height / 2);
          rect = range.getBoundingClientRect();
        }
      }
      return {x: rect.left + Math.max(.1, rect.width / 2), y: rect.top + rect.height / 2};
    })()`);
    for (const clickCount of clicks) {
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount });
    }
    return point;
  };
  const typing = text => call('Input.insertText', { text });
  const press = async (key, code, keyCode, modifiers = 0) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code, windowsVirtualKeyCode: keyCode, modifiers });
  };
  const text = selector => evaluate(`[...document.querySelectorAll(${JSON.stringify(selector)})].map(node => node.textContent).join('')`);
  const expect = (selector, expected) => until(async () => await text(selector) === expected, 'correct paper text at ' + selector);
  const cursor = () => evaluate(`(() => {
    const selection = getSelection();
    const node = selection.focusNode;
    const owner = (node instanceof Element ? node : node?.parentElement)?.closest('[data-paragraph]');
    if (!owner || !selection.isCollapsed) return;
    const prefix = new Range();
    prefix.selectNodeContents(owner);
    prefix.setEnd(selection.focusNode, selection.focusOffset);
    return {
      id: owner.dataset.paragraph,
      offset: Number(owner.dataset.wordFragmentStart ?? 0) + prefix.toString().length,
      page: Number(owner.closest('[data-document-page]')?.dataset.documentPage),
      visible: owner.getBoundingClientRect().top < innerHeight,
    };
  })()`);
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const history = async label => {
    const target = action(label) + ':not(:disabled)';
    await observe(target);
    await mouseClick(target);
  };
  const record = (name, filename, data) => {
    if (!context.savedChecklistSamples) return;
    writeFileSync(join(context.savedChecklistSamples, name + '.json'), JSON.stringify(data, null, 2) + '\n');
    if (filename) copyFileSync(join(context.project, filename), join(context.savedChecklistSamples, filename));
  };
  return { observe, scenario, clickGlyph, typing, press, text, expect, cursor, status, history, record };
}

export async function checkDocxPaperContextMenu(context) {
  const { call, evaluate, mouseClick, resize, shot, project, passed, until, ui } = context;
  const { scenario, clickGlyph, observe, press, status, record } = driver(context);
  const file = join(project, source);
  const initial = readFileSync(file);
  const plain = () => evaluate('getSelection().toString()');
  const measure = async (selector, offset) => evaluate(`(() => {
    const paragraph = ${ui(selector)};
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    let node = walker.nextNode(), at = ${offset};
    while (at > node.length) { at -= node.length; node = walker.nextNode() }
    const range = new Range();
    range.setStart(node, at);
    range.collapse(true);
    const box = range.getBoundingClientRect();
    return { x: box.left + .25, y: box.top + box.height / 2 };
  })()`);
  const contextAt = async point => {
    await call('Input.dispatchMouseEvent', {type:'mousePressed', ...point, button:'right', buttons:2, clickCount:1});
    await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...point, button:'right', clickCount:1});
  };
  const item = label => '.menu [role=menuitem][aria-label=' + JSON.stringify(label) + ']';
  const first = paragraph('02'), next = paragraph('03');
  await resize(1450, 900);
  await scenario(source);
  const baseline = (await status()).cursor;
  const inside = await clickGlyph(first, 9, [1, 2]);
  await until(async () => await plain() === 'bravo', 'the first native word is selected');
  await contextAt(inside);
  await observe(item('复制') + ' .shortcut');
  assert.equal(await plain(), 'bravo');
  const key = await evaluate(ui(item('复制') + ' .shortcut') + '.textContent');
  assert.equal(key, process.platform === 'darwin' ? '⌘C' : 'Ctrl+C');
  await press('Escape', 'Escape', 27);
  const outside = await measure(next, 15);
  await contextAt(outside);
  await until(async () => await plain() !== 'bravo', 'right-click outside an existing range moves to the new paragraph');
  const moved = await evaluate(`(() => {
    const selection = getSelection();
    return { text: selection.toString(), owner: selection.focusNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph };
  })()`);
  assert.equal(moved.owner, 'word:para:00004603');
  await press('Escape', 'Escape', 27);
  const from = await measure(first, 1);
  const to = await measure(next, 20);
  await call('Input.dispatchMouseEvent', {type:'mousePressed', ...from, button:'left', buttons:1, clickCount:1});
  await call('Input.dispatchMouseEvent', {type:'mouseMoved', ...to, button:'left', buttons:1});
  await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...to, button:'left', clickCount:1});
  const before = await plain();
  assert.match(before, /bravo[\s\S]*Break here/u);
  await contextAt(await measure(next, 9));
  const disabled = item('剪切') + ':disabled';
  await observe(disabled + '[aria-description]');
  const limitation = await evaluate(ui(disabled) + '.getAttribute("aria-description")');
  assert.match(limitation, /同一段/u);
  await observe('.menu [role=separator]');
  await observe(item('文字格式') + '[aria-haspopup="menu"] .icon[style*="chevron-right"]');
  assert.equal(await plain(), before);
  await shot('docx-context-disabled-scope-shortcut-and-submenu');
  assert.equal((await status()).cursor, baseline);
  assert.deepEqual(readFileSync(file), initial);
  record('paper-context-targets', undefined, { source, inside, outside, key, moved, limitation, before });
  passed('DOCX-UI-021-native-context-targets-shortcut-and-disabled-explanation');
}

export async function checkDocxPaperCollectedRanges(context) {
  const [fixture] = paperCollectedRangeFixtures;
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, until, passed, ui } = context;
  const { scenario, clickGlyph, observe, press, status, history, text, expect, record } = driver(context);
  const a = paper + ' p[data-paragraph="word:para:00008402"]';
  const b = paper + ' p[data-paragraph="word:para:00008404"]';
  const opener = action('复制选区');
  const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
  const selected = () => evaluate('[...CSS.highlights.get("word-copy-selection") ?? []].map(range => range.toString())');
  const collect = async (selector, phrase) => {
    const original = await text(selector);
    const offset = original.indexOf(phrase);
    assert.ok(offset >= 0);
    await clickGlyph(selector, offset + 2, [1, 2]);
    await until(() => evaluate('getSelection().toString() === ' + JSON.stringify(phrase)), 'the user selects ' + phrase + ' on the real paper');
    await mouseClick(opener);
    await mouseClick(menu('收集当前选区'));
  };
  const two = async () => { await collect(b, 'Back'); await collect(a, 'Cold'); assert.deepEqual(await selected(), ['Cold', 'Back']) };
  const bold = selector => evaluate(`[...${ui(selector)}.querySelectorAll('.word-run')]
    .filter(node => ['Cold', 'Back'].includes(node.textContent)).some(node => Number(getComputedStyle(node).fontWeight) >= 600)`);
  await resize(1550, 945);
  await scenario(fixture);
  await mouseClick(ribbon + ' [role=tab][aria-label="审阅"]');
  const initial = (await status()).cursor;
  const before = [await text(a), await text(b)];
  await two();
  await mouseClick(opener);
  const hidden = menu('矩形文本选区') + ':disabled[aria-description]';
  await observe(hidden);
  const availability = await evaluate(ui(hidden) + '.getAttribute("aria-description")');
  assert.match(availability, /逐段收集/u);
  await shot('docx-noncontinuous-paper-ranges-and-rectangle-explanation');
  await mouseClick(menu('加粗已收集选区') + ':not(:disabled)');
  await until(async () => await bold(a) && await bold(b), 'both disjoint selected words adopt bold in one operation');
  assert.equal((await status()).cursor, initial + 1);
  await history('撤销');
  await until(async () => !await bold(a) && !await bold(b), 'one undo restores both previously unbold words');
  await history('重做');
  await until(async () => await bold(a) && await bold(b), 'one redo restores both formatting edits');
  await two();
  await mouseClick(opener);
  await mouseClick(menu('删除已收集选区') + ':not(:disabled)');
  const after = [before[0].replace('Cold', ''), before[1].replace('Back', '')];
  await expect(a, after[0]); await expect(b, after[1]);
  assert.equal((await status()).cursor, initial + 2);
  await history('撤销');
  await expect(a, before[0]); await expect(b, before[1]);
  await until(async () => await bold(a) && await bold(b), 'undo restores both deleted words with their formats');
  await history('重做');
  await expect(a, after[0]); await expect(b, after[1]);
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  const part = strFromU8(archive['word/document.xml']);
  assert.doesNotMatch(part, /Cold gates|Back finish/u);
  assert.match(part, /gates|finish/u);
  await reopenSavedOffice(fixture, a);
  await expect(a, after[0]); await expect(b, after[1]);
  await shot('docx-collected-deletion-native-reopened');
  record('paper-collected-ranges', fixture, { fixture, before, after, availability });
  passed('DOCX-035-noncontiguous-native-delete-format-history-and-rectangle-availability');
}

export async function checkDocxPaperLocale(context) {
  const [fixture] = paperLocaleFixtures;
  const { call, evaluate, hit, mouseClick, resize, shot, valueOf, project, until, openOffice, toggleMax, passed } = context;
  const { scenario, observe, press, status, record } = driver(context);
  const original = readFileSync(join(project, fixture));
  const capture = button => evaluate(`(() => {
    const label = document.querySelector(${JSON.stringify(button)});
    const bounds = label.getBoundingClientRect();
    const style = getComputedStyle(label);
    const glyph = label.querySelector('.icon')?.getBoundingClientRect();
    const runs = [...document.querySelectorAll('.office-page .word-run')].filter(node => /[\\p{Script=Arabic}]/u.test(node.textContent));
    return { label: label.getAttribute('aria-label'), bounds: bounds.toJSON(), ink: style.fontFamily,
      glyph: glyph?.toJSON(), language: document.documentElement.lang,
      arabic: runs.map(node => {
        const authored = getComputedStyle(node);
        const page = node.closest('.office-page');
        return { text: node.textContent, height: node.getBoundingClientRect().height, size: authored.fontSize,
          scale: page.getBoundingClientRect().width / page.offsetWidth, direction: authored.direction, font: authored.fontFamily };
      }) };
  })()`);
  const configure = async (from, language) => {
    await mouseClick('#activity [data-rail-view="account"]');
    await mouseClick('.management-home button[aria-label=' + JSON.stringify(from === 'en-US' ? 'Settings' : '设置') + ']');
    const chooser = 'select[aria-label=' + JSON.stringify(from === 'en-US' ? 'Language' : '语言') + ']';
    await valueOf(chooser, language);
    await mouseClick('.management-footer .primary-button');
    await until(() => evaluate('document.documentElement.lang === ' + JSON.stringify(language)), 'the selected language is active');
    await mouseClick('.management-header button:last-of-type');
  };
  const edit = async label => {
    await toggleMax(false);
    const files = '#activity [data-rail-view="files"]';
    if (!await evaluate(`document.querySelector(${JSON.stringify(files)})?.getAttribute('aria-pressed') === 'true'`)) {
      await hit('open the isolated fixture file tree after changing locale', files);
    }
    await openOffice(fixture, '.office-page');
    const control = 'button.document-mode[aria-label=' + JSON.stringify(label) + ']';
    if (await evaluate(`Boolean(document.querySelector(${JSON.stringify(control)}))`)) await mouseClick(control);
    await observe(ribbon);
  };
  await resize(850, 910);
  await scenario(fixture);
  await call('Page.enable');
  await evaluate('document.fonts.ready.then(() => true)');
  const baseline = (await status()).cursor;
  const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const find = label => '.document-ribbon button[aria-label=' + JSON.stringify(label) + ']';
  const zh = await capture(tab('开始'));
  const nativeRuns = state => state.arabic.map(({ text, size, direction, font }) => ({ text, size, direction, font }));
  assert.ok(zh.arabic.length > 0);
  await configure('zh-CN', 'en-US');
  await edit('Edit');
  await observe(tab('Home')).catch(async error => {
    console.error(await evaluate(`({language: document.documentElement.lang, mode: document.querySelector('button.document-mode')?.getAttribute('aria-label'),
      tabs: [...document.querySelectorAll('.document-ribbon [role=tab]')].map(node => node.getAttribute('aria-label')),
      commands: [...document.querySelectorAll('.document-ribbon .office-ribbon-head button')].slice(-4).map(node => node.getAttribute('aria-label'))})`));
    await shot('docx-workbench-ribbon-locale-diagnostic');
    throw error;
  });
  const en = await capture(tab('Home'));
  assert.deepEqual(nativeRuns(en), nativeRuns(zh));
  assert.ok(Math.abs(en.bounds.height - zh.bounds.height) < 1);
  const search = await capture(find('Find commands'));
  await mouseClick(find('Find commands'));
  await observe('.office-command-search');
  await call('Input.insertText', { text: 'Advanced Find' });
  const menu = '.office-command-search button[aria-label="Advanced find"]';
  await observe(menu);
  const prompt = await capture(menu);
  assert.ok(prompt.bounds.x >= 0 && prompt.bounds.right <= 850);
  assert.ok(search.glyph?.width > 0 && search.glyph.width < search.bounds.width);
  await mouseClick(menu);
  const dialog = '.word-advanced-find[open]';
  const field = dialog + ' input[aria-label="Find what"]';
  await observe(field);
  const term = en.arabic[0].text.match(/[\p{Script=Arabic}\p{M}]+/u)[0];
  await call('Input.insertText', { text: term });
  const value = await evaluate(`(() => {
    const input = document.querySelector(${JSON.stringify(field)});
    return { text: input.value, direction: getComputedStyle(input).direction, height: input.getBoundingClientRect().height };
  })()`);
  assert.equal(value.text, term);
  assert.equal(value.direction, 'rtl');
  await mouseClick(dialog + ' .primary-button');
  await observe(dialog + ' [role=option] [dir=auto]');
  const result = await evaluate(`(() => {
    const text = document.querySelector(${JSON.stringify(dialog + ' [role=option] [dir=auto]')});
    return { text: text.textContent, direction: getComputedStyle(text).direction,
      clipped: text.scrollWidth > text.clientWidth };
  })()`);
  assert.ok(result.text.includes(term));
  await shot('docx-trilingual-english-rtl-search');
  await press('Escape', 'Escape', 27);
  await shot('docx-trilingual-english-workbench');
  await press('Escape', 'Escape', 27);
  await configure('en-US', 'zh-CN');
  await edit('编辑');
  await observe(tab('开始'));
  const restored = await capture(tab('开始'));
  assert.deepEqual(nativeRuns(restored), nativeRuns(zh));
  assert.equal((await status()).cursor, baseline);
  assert.deepEqual(readFileSync(join(project, fixture)), original);
  await shot('docx-trilingual-chinese-workbench');
  record('paper-workbench-locale', undefined, { fixture, zh, en, restored, search, prompt, query: value, result });
  passed('DOCX-UI-033-native-rtl-and-localized-narrow-toolbar');
}

export async function checkDocxPaperHint(context) {
  const { call, evaluate, mousePoint, mouseClick, resize, shot, until, passed, ui } = context;
  const { scenario, status, record } = driver(context);
  const save = '.office-quick-actions button[aria-label="保存"]';
  const hint = '.workbench-hint[role=tooltip]';
  await resize(1280, 860);
  await scenario(source);
  const before = (await status()).cursor;
  const position = await mousePoint(save);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 670, y: 367 });
  const started = Date.now();
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...position });
  const result = await until(() => evaluate(`(() => {
    const entry = ${ui(hint)};
    if (!entry?.getClientRects().length) return;
    const rect = entry.getBoundingClientRect();
    if (rect.top < 0 || rect.bottom > innerHeight || rect.left < 0 || rect.right > innerWidth) return;
    return { label:entry.textContent, hint:rect.toJSON(), anchor:${ui(save)}.getBoundingClientRect().toJSON() };
  })()`), 'the localized shortcut tooltip opens near the button within the viewport');
  const elapsed = Date.now() - started;
  assert.ok(elapsed >= 300, 'the tooltip observes a hover delay');
  assert.match(result.label, process.platform === 'darwin' ? /保存.*⌘S/u : /保存.*Ctrl.*S/u);
  assert.ok(Math.abs(result.hint.top - result.anchor.bottom) < 24);
  await shot('docx-save-shortcut-tooltip');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 670, y: 367 });
  await until(() => evaluate('!' + ui(hint)), 'leaving the command dismisses its tooltip');
  assert.equal((await status()).cursor, before);
  record('paper-command-tooltip', undefined, { source, position, elapsed, ...result });
  passed('DOCX-UI-023-delayed-command-tooltip-with-native-shortcut');
}

export async function checkDocxPaperStatusTools(context) {
  const { evaluate, mouseClick, resize, saveDocument, reopenSavedOffice, shot, project, until, passed, ui } = context;
  const { scenario, clickGlyph, cursor, status, history, observe, record } = driver(context);
  const line = paragraph('03');
  const dirty = '.word-dirty-status';
  const page = '.word-page-status';
  const count = '.word-count-status';
  const language = 'button.word-proofing-status';
  const aria = selector => evaluate(ui(selector) + '?.getAttribute("aria-pressed")');
  const active = name => observe(action(name) + '[aria-pressed="true"]');
  const native = () => strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  await resize(1500, 945);
  await scenario(source);
  await clickGlyph(line, 8);
  const initial = (await status()).cursor;
  const original = await cursor();
  const pre = await evaluate(`[${ui(page)}.textContent, ${ui(count)}.textContent, ${ui(language)}.textContent]`);
  assert.match(pre[0], /第 1 \/ \d+/u);
  assert.match(pre[1], /\d+/u);
  assert.ok(pre[2]);
  assert.equal(await aria(action('左对齐')), 'true');
  await mouseClick(action('居中'));
  await active('居中');
  assert.equal(await aria(action('左对齐')), 'false');
  await observe(dirty + ':not([hidden])');
  assert.equal((await status()).cursor, initial + 1);
  assert.deepEqual(await cursor(), original);
  await mouseClick(action('项目符号'));
  await active('项目符号');
  await observe(line + ' .word-list-marker');
  await mouseClick(action('编号'));
  await active('编号');
  assert.equal(await aria(action('项目符号')), 'false');
  assert.equal((await status()).cursor, initial + 3);
  await history('撤销');
  await active('项目符号');
  await history('撤销');
  await until(() => evaluate('!' + ui(line + ' .word-list-marker')), 'undo removes the original list assignment');
  await history('撤销');
  await active('左对齐');
  await observe(dirty + '[hidden]');
  await history('重做');
  await active('居中');
  await history('重做');
  await active('项目符号');
  await history('重做');
  await active('编号');
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  const grid = action('表格网格线');
  await mouseClick(grid);
  await active('表格网格线');
  await mouseClick(grid);
  await observe(grid + '[aria-pressed="false"]');
  assert.equal((await status()).cursor, initial + 3);
  await evaluate(`(() => {
    const indicator = ${ui(dirty)};
    globalThis.wordSaveObserved = [];
    const observer = new MutationObserver(() => wordSaveObserved.push({shown:!indicator.hidden,
      saving:indicator.hasAttribute('data-word-saving'), label:indicator.textContent}));
    observer.observe(indicator, {attributes:true,childList:true});
  })()`);
  await saveDocument();
  const saved = await evaluate('globalThis.wordSaveObserved');
  assert.ok(saved.some(state => state.shown && state.saving && state.label.includes('正在保存')));
  assert.ok(saved.some(state => !state.shown && !state.saving));
  assert.deepEqual(await cursor(), original);
  const part = native().match(/<w:p\b[^>]*w14:paraId="00004603"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(part, /<w:jc w:val="center"/u);
  assert.match(part, /<w:numPr>/u);
  await reopenSavedOffice(source, line);
  assert.equal(await evaluate(ui(line) + '.style.textAlign'), 'center');
  await observe(line + ' .word-list-marker');
  await shot('docx-alignment-numbering-status-reopened');
  record('paper-status-and-toggles', source, { source, pre, original, saved, part });
  passed('DOCX-UI-016-format-and-view-toggle-states-and-history', 'DOCX-UI-032-visible-save-progress-and-status');
}

export async function checkDocxPaperPasteSplit(context) {
  const { evaluate, resize, ui, until, mouseClick, shot, saveDocument, reopenSavedOffice, project, passed } = context;
  const { scenario, clickGlyph, press, expect, text, cursor, status, history, record, observe } = driver(context);
  const main = action('粘贴'), arrow = action('粘贴选项');
  const line = paragraph('10');
  const keepPlain = '.menu [role=menuitem][aria-label="仅保留文本"]';
  const setClipboard = label => evaluate(`navigator.clipboard.write([new ClipboardItem({
    'text/plain': new Blob([${JSON.stringify(label)}], {type: 'text/plain'}),
    'text/html': new Blob([${JSON.stringify('<b style="font-family:Georgia;color:#8b1266">' + label + '</b>')}], {type: 'text/html'})
  })]).then(() => true)`);
  await resize(1450, 940);
  await scenario(source);
  const original = await text(line);
  await clickGlyph(line, 3);
  const origin = await cursor();
  const baseline = (await status()).cursor;
  await mouseClick(arrow + ':not(:disabled)');
  await observe(keepPlain);
  assert.equal(await evaluate(ui(arrow) + '.getAttribute("aria-expanded")'), 'true');
  assert.equal(await evaluate(ui(main) + '.getAttribute("aria-expanded")'), null);
  assert.equal((await status()).cursor, baseline);
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('document.activeElement === ' + ui(arrow) + ' && document.activeElement.getAttribute("aria-expanded") === "false"'),
    'Escape closes only the split menu and restores its arrow focus');
  await setClipboard('First clip ');
  await mouseClick(arrow);
  await mouseClick(keepPlain);
  const first = original.slice(0, origin.offset) + 'First clip ' + original.slice(origin.offset);
  await expect(line, first);
  await until(async () => (await status()).cursor === baseline + 1, 'choosing one paste mode updates history once');
  await clickGlyph(line, first.length);
  const secondOrigin = await cursor();
  await setClipboard('Second clip ');
  await mouseClick(arrow);
  await until(() => evaluate('Boolean(' + ui(keepPlain) + '?.querySelector(\'.icon[style*="check.svg"]\'))'),
    'the arrow menu marks its last selected paste mode');
  await shot('docx-paste-split-current-mode');
  await press('Escape', 'Escape', 27);
  await mouseClick(main);
  const expected = first.slice(0, secondOrigin.offset) + 'Second clip ' + first.slice(secondOrigin.offset);
  await expect(line, expected);
  await until(async () => (await status()).cursor === baseline + 2, 'the primary half reuses the last mode as one commit');
  assert.equal(await evaluate(ui(line) + '.innerHTML.includes("139, 18, 102")'), false);
  await history('撤销');
  await expect(line, first);
  await history('撤销');
  await expect(line, original);
  await history('重做');
  await expect(line, first);
  await history('重做');
  await expect(line, expected);
  await saveDocument();
  const native = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml'])
    .match(/<w:p\b[^>]*w14:paraId="00004610"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(native, /First clip/u);
  assert.match(native, /Second clip/u);
  assert.doesNotMatch(native, /8b1266/iu);
  await reopenSavedOffice(source, line);
  await expect(line, expected);
  await shot('docx-paste-split-native-reopened');
  record('paper-paste-split', source, { source, origin, secondOrigin, original, expected, native });
  passed('DOCX-UI-015-split-paste-last-option-and-focus');
}

export async function checkDocxPaperRibbon(context) {
  const { evaluate, resize, until, mouseClick, shot, saveDocument, reopenSavedOffice, ui, passed } = context;
  const { scenario, clickGlyph, typing, text, expect, cursor, status, record } = driver(context);
  await resize(464, 920);
  await scenario(source);
  const mixed = paragraph('03');
  const before = await text(mixed);
  const offset = 'Break here: keep'.length;
  const location = await clickGlyph(mixed, offset);
  const measured = await until(async () => {
    const metrics = await evaluate(`(() => {
      const selectors = ['input[aria-label="字体"]', 'input[aria-label="字号"]', 'button[aria-label="加粗"]',
        'button[aria-label="左对齐"]', 'button[aria-label="粘贴"]'];
      const ribbon = ${ui(ribbon)};
      const dock = ribbon.closest('.dock').getBoundingClientRect();
      return { width: dock.width, controls: selectors.map(selector => {
        const control = ribbon.querySelector(selector);
        const rect = control?.getBoundingClientRect();
        return { selector, visible: !!control && !control.closest('[inert]') && getComputedStyle(control).visibility !== 'hidden'
          && rect.left >= dock.left && rect.right <= dock.right };
      }) };
    })()`);
    return metrics.controls.every(control => control.visible) && metrics;
  }, 'common Home commands are visible in the 416 px Dock');
  assert.equal(measured.width, 416);
  assert.equal(await evaluate(ui(action('加粗')) + '.getAttribute("aria-pressed")'), 'true');
  await shot('docx-ribbon-416px');
  const initialRevision = (await status()).revision;
  await mouseClick(action('加粗'));
  assert.equal((await status()).revision, initialRevision, 'setting typing format is not a document mutation');
  assert.equal((await cursor()).offset, offset);
  await typing('X');
  const authored = before.slice(0, offset) + 'X' + before.slice(offset);
  await expect(mixed, authored);
  const runs = () => evaluate(`[...${ui(mixed)}.children].map(run => [run.textContent, run.style.color, run.style.fontWeight])`);
  const colors = await runs();
  assert.ok(colors.some(([text, color, weight]) => text === 'X' && color === 'rgb(150, 53, 81)' && weight !== 'bold'));

  await resize(1280, 920);
  const surface = () => evaluate(`(() => {
    const page = document.querySelector('.document-body .office-page');
    const root = document.querySelector('.document-body');
    return { theme: document.documentElement.dataset.theme, paper: getComputedStyle(page).backgroundColor,
      caret: getComputedStyle(root).caretColor, x: root.scrollLeft, y: root.scrollTop };
  })()`);
  const dark = await surface();
  await shot('docx-paper-dark');
  const beforeTheme = await status();
  await chooseLightTheme(context);
  const light = await surface();
  assert.notEqual(light.paper, dark.paper);
  assert.notEqual(light.caret, dark.caret);
  assert.equal((await status()).revision, beforeTheme.revision);
  assert.deepEqual(await runs(), colors);
  await shot('docx-paper-light');
  await saveDocument();
  await reopenSavedOffice(source, mixed);
  await expect(mixed, authored);
  assert.deepEqual(await runs(), colors);
  record('paper-ribbon', source, { fixture: source, location, offset, measured, dark, light, runs: colors });
  passed('DOCX-UI-014-416px-home', 'DOCX-096-typing-format', 'DOCX-UI-038-theme-default-paper');
}

export async function checkDocxPaperToolbarTargets(context) {
  const { evaluate, mouseClick, resize, toggleMax, until, shot, project, passed, ui } = context;
  const { scenario, observe, clickGlyph, press, cursor, status, record } = driver(context);
  const [textFile, tableFile, imageFile, boxFile, headers] = paperToolbarTargetFixtures;
  const tab = id => ribbon + ' [role=tab][data-office-tab=' + JSON.stringify(id) + ']';
  const active = () => evaluate('document.querySelector(".document-ribbon [role=tab][aria-selected=true]")?.dataset.officeTab');
  const body = paper + ' p[data-word-paper-text]:not(table p,.word-page-story p)';
  const editor = '.document-body[data-word-paper-editor]';
  const untouched = paperToolbarTargetFixtures.map(name => readFileSync(join(project, name)));
  const visit = async name => { await toggleMax(false); await scenario(name) };
  const gone = id => until(() => evaluate(`!${ui(tab(id))}`), 'leaving the object removes its contextual toolbar');
  await resize(1530, 950);
  await scenario(textFile);
  await mouseClick(tab('view'));
  await clickGlyph(paragraph('02'), 3);
  assert.equal(await active(), 'view');
  await clickGlyph(paragraph('03'), 8);
  assert.equal(await active(), 'view');
  await mouseClick(action('折叠功能区'));
  await observe(action('展开功能区') + '[aria-expanded="false"]');
  await clickGlyph(paragraph('03'), 8);
  assert.equal(await active(), 'view');
  await observe(action('展开功能区') + '[aria-expanded="false"]');
  await mouseClick(action('展开功能区'));
  await observe(action('折叠功能区') + '[aria-expanded="true"]');
  const caret = await cursor();
  await evaluate(`${ui(tab('view'))}.focus()`);
  await press('ArrowLeft', 'ArrowLeft', 37);
  const keyboard = await until(() => evaluate(`(() => {
    const control = document.activeElement;
    const style = getComputedStyle(control);
    return control.matches('.document-ribbon [role=tab]:focus-visible') && {
      id: control.dataset.officeTab, focus: true, outline: style.outlineStyle, shadow: style.boxShadow,
    };
  })()`), 'keyboard focus is visibly identified on a real ribbon tab');
  assert.ok(keyboard.outline !== 'none' || keyboard.shadow !== 'none');
  await shot('docx-ribbon-keyboard-focus-on-active-tab');
  assert.equal((await status()).dirty, false);

  await visit(tableFile);
  const cell = await evaluate(`Array.from(document.querySelectorAll('.document-body td p[data-paragraph]'))
    .find(p => p.textContent === 'Primary seal check').dataset.paragraph`);
  await clickGlyph(paper + ' p[data-paragraph=' + JSON.stringify(cell) + ']', 3);
  await observe(tab('table'));
  await mouseClick(tab('table'));
  await observe(action('表格外边框'));
  await clickGlyph(body, 3);
  await gone('table');

  await visit(imageFile);
  const image = paper + ' [data-word-picture="1"]';
  await evaluate(`${ui(image)}.scrollIntoView({ block: 'center' })`);
  await mouseClick(image);
  await observe(tab('picture'));
  await observe(action('旋转图片'));
  await clickGlyph(body, 3);
  await gone('picture');
  assert.equal(await evaluate(`Boolean(${ui(image + '[data-selected]')})`), false);

  await visit(boxFile);
  const box = paper + ' .word-text-box';
  await clickGlyph(box + ' .word-text-box-paragraph', 4);
  await observe(tab('word-text-box'));
  await observe(box + '[data-word-text-edit]');
  await clickGlyph(body, 3);
  await gone('word-text-box');
  assert.equal(await evaluate(`Boolean(${ui(box + '[data-word-text-edit]')})`), false);

  await visit(headers);
  const story = paper + ' header[data-word-story="header"]';
  await clickGlyph(body, 6);
  const previous = await cursor();
  await evaluate(`${ui(story)}.scrollIntoView({ block: 'center' })`);
  await clickGlyph(story + ' p', 3, [1, 2]);
  await observe(story + '[data-word-story-active]');
  const exit = story + ' button[aria-label="关闭页眉页脚编辑"]';
  await observe(exit);
  await shot('docx-header-locally-contextual-tools');
  await mouseClick(exit);
  await observe(editor);
  await until(async () => (await cursor())?.id === previous.id && (await cursor()).offset === previous.offset,
    'leaving the story restores the real body target');
  assert.equal(await evaluate(`Boolean(${ui(exit)})`), false);
  for (const [index, name] of paperToolbarTargetFixtures.entries()) assert.deepEqual(readFileSync(join(project, name)), untouched[index]);
  record('paper-toolbar-contexts', undefined, { files: paperToolbarTargetFixtures, caret, keyboard, cell, previous });
  passed('DOCX-UI-013-ribbon-context-targets-and-manual-tab-retained', 'DOCX-UI-004-keyboard-focus-and-local-target-exit');
}

export async function checkDocxPaperVirtualSelection(context) {
  const [fixture] = paperLongFixture;
  const { call, evaluate, mouseClick, openOffice, project, resize, shot, until, ui, passed } = context;
  const { clickGlyph, observe, press, record } = driver(context);
  const page = number => paper + '[data-document-page="' + number + '"]';
  const owner = page(1) + ' p[data-paragraph="word:para:32A00001"]';
  const root = '.document-body';
  const original = readFileSync(join(project, fixture));
  const selection = () => evaluate('getSelection().toString()');
  const wheel = (at, deltaY) => call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...at, deltaX: 0, deltaY });
  await resize(1480, 960);
  await openOffice(fixture, owner);
  await observe(page(1) + '[data-word-page-assets="ready"]');
  await evaluate(`${ui(owner)}.scrollIntoView({ block: 'center' })`);
  const word = await evaluate(`(() => {
    const text = ${ui(owner)}.querySelector('.word-run').firstChild;
    const from = text.data.indexOf('register');
    const range = new Range();
    range.setStart(text, from);
    range.setEnd(text, from + 'register'.length);
    const bounds = range.getBoundingClientRect();
    return { x: bounds.left + bounds.width / 2, y: bounds.top + bounds.height / 2 };
  })()`);
  for (const clickCount of [1, 2]) {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...word, button: 'left', buttons: 1, clickCount });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...word, button: 'left', clickCount });
  }
  const selected = await until(async () => (await selection()) || undefined, 'a native reader selection on the first page');
  assert.equal(selected, 'register');
  await evaluate(`window.selectedReaderParagraph = ${ui(owner)}`);
  const gap = await evaluate(`(() => {
    const scroll = ${ui(root)};
    scroll.scrollTop += ${ui(page(1))}.getBoundingClientRect().bottom - (scroll.getBoundingClientRect().top + scroll.clientHeight / 2);
    const upper = ${ui(page(1))}.getBoundingClientRect();
    const lower = ${ui(page(2))}.getBoundingClientRect();
    const at = { x: upper.left + upper.width / 2, y: (upper.bottom + lower.top) / 2 };
    const site = document.elementFromPoint(at.x, at.y);
    return site?.closest('.document-body') && !site.closest('.office-page') && { ...at, distance: lower.top - upper.bottom };
  })()`);
  assert.ok(gap.distance > 0);
  const { distance, ...point } = gap;
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
  assert.equal(await selection(), selected);
  const previous = await evaluate(`${ui(root)}.scrollTop`);
  const delta = await evaluate(`${ui(page(80))}.getBoundingClientRect().top - ${ui(root)}.getBoundingClientRect().top`);
  await wheel(point, delta);
  const distant = await until(() => evaluate(`(() => {
    const scroll = ${ui(root)};
    const visible = Array.from(scroll.querySelectorAll('.office-page[data-document-page]')).find(node => {
      const rect = node.getBoundingClientRect();
      return rect.bottom > scroll.getBoundingClientRect().top + scroll.clientHeight * .55;
    });
    return scroll.scrollTop > ${previous} + 10000 && visible?.querySelector('[data-paragraph]') &&
      { page: Number(visible.dataset.documentPage), children: visible.childElementCount, scroll: scroll.scrollTop };
  })()`), 'native wheel scrolling mounts a distant page');
  assert.ok(distant.page > 30);
  assert.equal(await selection(), selected);
  assert.ok(await evaluate('window.selectedReaderParagraph.isConnected'));
  assert.equal(await evaluate(`Boolean(${ui(page(12) + ' [data-paragraph]')})`), false);
  await wheel(point, -distant.scroll);
  await until(() => evaluate(`${ui(root)}.scrollTop < 2`), 'return to the first page without changing the logical range');
  assert.equal(await selection(), selected);
  assert.equal(await evaluate(`window.selectedReaderParagraph === ${ui(owner)}`), true);
  await shot('docx-virtual-selection-return-to-first-page');
  await mouseClick('.document-reading-controls [aria-label="文档导航"]');
  await mouseClick('.word-navigation-tabs [aria-label="缩略图"]');
  const card = index => '.word-reader-thumbnails button[data-word-reader-thumbnail="' + index + '"]';
  await observe(card(1) + '[aria-current=page]');
  await press('Tab', 'Tab', 9);
  await until(() => evaluate(`document.activeElement === ${ui(card(1))}`), 'Tab enters the thumbnail rail at the current page');
  await press('ArrowDown', 'ArrowDown', 40);
  assert.equal(await evaluate(`document.activeElement === ${ui(card(2))} && ${ui(card(1))}.getAttribute('aria-current') === 'page'`), true);
  await press('Enter', 'Enter', 13);
  await observe(card(2) + '[aria-current=page]');
  await press('End', 'End', 35);
  assert.equal(await evaluate(`document.activeElement === ${ui(card(123))}`), true);
  await press('Enter', 'Enter', 13);
  await observe(card(123) + '[aria-current=page]');
  await shot('docx-reader-keyboard-thumbnail-navigation');
  assert.deepEqual(readFileSync(join(project, fixture)), original);
  record('paper-virtual-selection', undefined, { fixture, selected, gap: { ...point, distance }, distant, thumbnails: [1, 2, 123] });
  passed('DOCX-001-reader-page-gap-and-virtualized-selection', 'DOCX-012-keyboard-thumbnail-focus-and-page-current');
}

export async function checkDocxPaperImeProjection(context) {
  const { call, desktopPid, evaluate, project, reopenSavedOffice, saveDocument, shot, until,
    ui, valueOf, passed, savedChecklistSamples } = context;
  const { scenario, clickGlyph, press, text, expect, cursor, status, history, record } = driver(context);
  const helper = process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  assert.ok(process.platform === 'darwin' && helper);
  const line = paragraph('02');
  const zoom = '.word-zoom-controls input[data-zoom]';
  const offset = 6;
  await call('Emulation.clearDeviceMetricsOverride');
  await scenario(source);
  const original = await text(line);
  const initial = await status();
  const evidence = [];
  let expected;
  for (const scale of [100, 150]) {
    await valueOf(zoom, scale + '%');
    await until(() => evaluate(`${ui(zoom)}.value === '${scale}%'`), 'the document uses the requested zoom');
    const point = await clickGlyph(line, offset);
    assert.equal((await cursor()).offset, offset);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'right', buttons: 2, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'right', clickCount: 1 });
    const menus = '[role=menu][aria-label], .overlay-layer [role=menu]';
    const menu = await until(() => evaluate(`${ui(menus)}?.getBoundingClientRect().toJSON()`), 'a real context menu is attached to the visible glyph');
    await press('Escape', 'Escape', 27);
    assert.ok(Math.hypot(menu.left - point.x, menu.top - point.y) <= 12);
    await clickGlyph(line, offset);
    await call('Page.bringToFront');
    await useMacInput(helper, desktopPid, async send => {
      await send('compose');
      const marked = await until(() => evaluate(`(() => {
        const walker = document.createTreeWalker(${ui(line)}, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          const match = /zhong ?wen/u.exec(walker.currentNode.data);
          if (!match) continue;
          const range = new Range();
          range.setStart(walker.currentNode, match.index);
          range.setEnd(walker.currentNode, match.index + match[0].length);
          const bounds = range.getBoundingClientRect();
          return { rect: bounds.toJSON(), screenX, screenY, innerHeight, outerHeight, dpr: devicePixelRatio };
        }
      })()`), 'macOS marks the word at the scaled native caret');
      const windows = JSON.parse(await send('geometry'));
      const thisWindow = windows.filter(item => item.target).sort((a, b) => b.bounds.Width * b.bounds.Height - a.bounds.Width * a.bounds.Height)[0];
      assert.ok(thisWindow, JSON.stringify(windows));
      assert.ok(marked.dpr > 1, 'macOS publishes the candidate bounds in native Retina points');
      const origin = { x: thisWindow.bounds.X, y: thisWindow.bounds.Y + marked.outerHeight - marked.innerHeight };
      const textEdge = { x: origin.x + marked.rect.left, y: origin.y + marked.rect.bottom };
      const candidates = windows.filter(item => item !== thisWindow && item.bounds.Width > 100 && item.bounds.Height < 150)
        .sort((a, b) => Math.hypot(a.bounds.X - textEdge.x, a.bounds.Y - textEdge.y) - Math.hypot(b.bounds.X - textEdge.x, b.bounds.Y - textEdge.y));
      const candidate = candidates[0]?.bounds;
      if (savedChecklistSamples) {
        const crop = [Math.max(0, Math.floor(textEdge.x - 52)), Math.max(0, Math.floor(textEdge.y - 54)), 665, 155];
        await promisify(execFile)('/usr/sbin/screencapture', ['-x', '-R' + crop.join(','),
          join(savedChecklistSamples, 'macos-pinyin-at-' + scale + '.png')]);
      }
      evidence.push({ scale, point, menu, marked, origin, textEdge, candidate, windows });
      if (scale === 100) {
        await send('cancel');
        await expect(line, original);
        assert.equal((await status()).cursor, initial.cursor);
      } else {
        await send('confirm');
        expected = original.slice(0, offset) + '中文' + original.slice(offset);
        await expect(line, expected);
      }
    });
  }
  record('paper-ime-projection', undefined, { fixture: source, offset, evidence });
  assert.equal((await status()).cursor, initial.cursor + 1);
  await history('撤销');
  await expect(line, original);
  await history('重做');
  await expect(line, expected);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(xml, /<w:t[^>]*>中文<\/w:t>/u);
  await reopenSavedOffice(source, line);
  await expect(line, expected);
  await shot('docx-zoom-native-candidate-reopened');
  assert.ok(evidence.every(item => item.candidate), 'the system candidate window is reported for both zoom levels');
  const shifts = evidence.map(item => [item.candidate.X - item.textEdge.x, item.candidate.Y - item.textEdge.y]);
  assert.ok(Math.hypot(shifts[0][0] - shifts[1][0], shifts[0][1] - shifts[1][1]) <= 1, JSON.stringify(shifts));
  passed('DOCX-UI-001-native-IME-candidate-follows-zoomed-paper');
}

export async function checkDocxPaperInputLoad(context) {
  const [fixture] = paperLongFixture;
  const { evaluate, mouseClick, project, reopenSavedOffice, resize, saveDocument, shot, until, ui, passed } = context;
  const { scenario, clickGlyph, typing, text, expect, cursor, history, record } = driver(context);
  await resize(1490, 960);
  await scenario(fixture);
  const target = await evaluate(`Array.from(document.querySelectorAll('.office-page[data-document-page="1"] p'))
    .find(p => /^Review station RG-001/u.test(p.textContent)).dataset.paragraph`);
  const line = paper + ' p[data-paragraph=' + JSON.stringify(target) + ']';
  await clickGlyph(line, 7);
  const original = await text(line);
  const root = '.document-body[data-word-paper-editor]';
  const page = paper + '[data-document-page="1"]';
  const other = paper + '[data-document-page="80"]';
  await evaluate(`(() => {
    const surface = ${ui(root)};
    const witness = window.docxInputLoad = { surface, page: ${ui(page)}, other: ${ui(other)}, start: [], painted: [], pageMutations: [] };
    surface.addEventListener('beforeinput', event => {
      if (event.inputType === 'insertText') witness.start.push(performance.now());
    });
    new MutationObserver(records => {
      const current = ${ui(line)};
      if (current.textContent === witness.expected) {
        witness.painted.push(performance.now());
        witness.expected = undefined;
      }
      witness.pageMutations.push(records.some(record => [...record.removedNodes].some(node =>
        node instanceof Element && node.matches('.document-pages, .office-page'))));
    }).observe(surface, { childList: true, subtree: true, characterData: true });
  })()`);
  const samples = [];
  let content = original;
  for (const [index, key] of [...'QAZ'].entries()) {
    const offset = 7 + index;
    content = content.slice(0, offset) + key + content.slice(offset);
    await evaluate('docxInputLoad.expected = ' + JSON.stringify(content));
    await typing(key);
    await expect(line, content);
    await until(async () => (await cursor())?.offset === offset + 1, 'typing in the long register retains the insertion point');
    const timing = await evaluate(`(() => {
      const witness = docxInputLoad;
      return { elapsedMs: witness.painted.at(-1) - witness.start.at(-1), totalPages: ${ui(root)}.querySelectorAll('.office-page').length,
        samePage: witness.page === ${ui(page)}, sameDistantPage: witness.other === ${ui(other)},
        replacedPages: witness.pageMutations.filter(Boolean).length };
    })()`);
    assert.ok(Number.isFinite(timing.elapsedMs) && timing.totalPages > 100);
    samples.push(timing);
  }
  record('paper-input-latency', undefined, { fixture, target, samples });
  const changed = content;
  await history('撤销');
  await expect(line, changed.replace('QAZ', 'QA'));
  await history('重做');
  await expect(line, changed);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const paragraphXml = xml.match(new RegExp('<w:p\\b[^>]*w14:paraId="' + target.split(':').at(-1) + '"[^>]*>[\\s\\S]*?<\\/w:p>', 'u'))?.[0];
  const nativeText = [...paragraphXml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(match => match[1]).join('');
  assert.equal(nativeText, changed);
  await reopenSavedOffice(fixture, line);
  await expect(line, changed);
  await shot('docx-input-long-register-reopened');
  assert.ok(samples.every(item => item.samePage && item.sameDistantPage && item.replacedPages === 0), JSON.stringify(samples));
  passed('DOCX-UI-035-ordinary-input-keeps-laid-out-pages');
}

export async function checkDocxPaperLongTableGuides(context) {
  const { call, evaluate, project, reopenSavedOffice, resize, saveDocument, shot, until, ui, valueOf, passed,
    host, activeDocument } = context;
  const { scenario, press, status, history, record } = driver(context);
  const root = '.document-body[data-word-paper-editor]';
  const originalTable = paper + '[data-document-page="1"] table[data-word-table]';
  const guide = root + ' .word-column-guide[data-word-table-guide-page]:not([hidden])';
  const zoom = '.word-zoom-controls input[data-zoom]';
  await resize(1490, 960);
  await scenario(repeatedTable);
  await valueOf(zoom, '48%');
  await until(() => evaluate(`${ui(zoom)}.value === '48%'`), 'the live table spans multiple visible papers at 48 percent');
  const tableId = await evaluate(`${ui(originalTable)}.dataset.wordTable`);
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.word.blocks.find(block => block.id === tableId);
  const original = await model();
  const baseline = await status();
  const scroll = () => evaluate(`${ui(root)}.scrollTop`);
  const drag = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const position = async row => evaluate(`(() => {
    const root = ${ui(root)};
    const row = ${row};
    root.scrollTop = 0;
    const cell = ${ui(originalTable)}.rows[${row ? 0 : 2}].cells[0].getBoundingClientRect();
    const view = root.getBoundingClientRect();
    return { origin: { x: row ? (cell.left + cell.right) / 2 : cell.right - .5, y: row ? cell.bottom - .5 : (cell.top + cell.bottom) / 2 },
      bottom: view.bottom - 5 };
  })()`);
  const lines = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(guide)}), node => ({
    page: Number(node.dataset.wordTableGuidePage), x: parseFloat(node.style.left), y: parseFloat(node.style.top),
    height: parseFloat(node.style.height), width: parseFloat(node.style.width),
  }))`);
  const centre = await position(false);
  await drag('mousePressed', centre.origin, 1);
  const end = { x: centre.origin.x + 13, y: centre.bottom };
  await drag('mouseMoved', end, 1);
  const first = await until(async () => {
    const markers = await lines();
    return markers.some(item => item.page === 1) && markers.some(item => item.page >= 2) && markers;
  }, 'all visible table fragments draw the same native column reference');
  assert.ok(first.every(item => Math.abs(item.x - first[0].x) <= 1));
  const crossed = await until(async () => {
    const markers = await lines();
    const scrolled = await scroll();
    return scrolled > 205 && markers.some(item => item.page >= 2) && { markers, scrolled };
  }, 'stationary column drag continues to scroll onto the next paper');
  await shot('docx-long-grid-synchronised-vertical-guides');
  assert.equal((await status()).cursor, baseline.cursor);
  await drag('mouseReleased', end, 0);
  const accepted = await until(async () => {
    const current = await model();
    return current.columnWidths[0] > original.columnWidths[0] && current.columnWidths;
  }, 'releasing the captured reference writes one change to the logical grid');
  const settle = () => evaluate('new Promise(resolve => { let count = 4; function frame() { if (--count) requestAnimationFrame(frame); else resolve() } requestAnimationFrame(frame) })');
  await settle();
  const stopped = await scroll();
  await settle();
  assert.equal(await scroll(), stopped);
  assert.equal((await lines()).length, 0);
  assert.equal((await status()).cursor, baseline.cursor + 1);

  const row = await position(true);
  await drag('mousePressed', row.origin, 1);
  await drag('mouseMoved', { x: row.origin.x, y: row.origin.y + 9 }, 1);
  const rowGuides = await until(async () => {
    const markers = await lines();
    return markers.some(item => item.page === 1 && item.height === 1) && markers.some(item => item.page >= 2 && item.height === 1) && markers;
  }, 'the dragged source row and repeated header present the updated reference');
  const rowEnd = { x: row.origin.x, y: row.bottom };
  await drag('mouseMoved', rowEnd, 1);
  await until(async () => await scroll() > 28, 'the logical row continues to scroll without changing its target');
  await press('Escape', 'Escape', 27);
  await drag('mouseReleased', rowEnd, 0);
  await settle();
  const cancelledAt = await scroll();
  await settle();
  assert.equal(await scroll(), cancelledAt);
  assert.equal((await lines()).length, 0);
  assert.equal((await status()).cursor, baseline.cursor + 1);
  assert.equal((await model()).rows[0].height, original.rows[0].height);
  await history('撤销');
  await until(async () => (await model()).columnWidths[0] === original.columnWidths[0], 'undo restores the shared grid across pages');
  await history('重做');
  await until(async () => (await model()).columnWidths[0] === accepted[0], 'redo restores the same shared grid');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, repeatedTable)))['word/document.xml']);
  assert.ok(xml.includes('<w:gridCol w:w="' + Math.round(accepted[0] * 20) + '"'));
  await reopenSavedOffice(repeatedTable, originalTable);
  assert.deepEqual((await model()).columnWidths, accepted);
  await shot('docx-long-grid-native-width-after-reopen');
  record('paper-long-table-guides', repeatedTable, { first, crossed, stopped, rowGuides, cancelledAt, accepted });
  passed('DOCX-073-long-table-column-and-repeated-row-autoscroll');
}

export async function checkDocxPaperFloatingEdge(context) {
  const [textFile, fixture] = paperFloatingEdgeFixtures;
  const { call, evaluate, mouseClick, project, resize, shot, toggleMax, until, ui, passed } = context;
  const { scenario, observe, press, status, record } = driver(context);
  const root = '.document-body[data-word-paper-editor]';
  const drawing = paper + ' [data-word-picture="2"]';
  const title = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  const original = readFileSync(join(project, fixture));
  await resize(1440, 790);
  await scenario(textFile);
  await toggleMax(false);
  await scenario(fixture);
  const baseline = await status();
  const point = () => evaluate(`(() => {
    const object = ${ui(drawing)};
    object.scrollIntoView({ block: 'center' });
    const rect = object.getBoundingClientRect();
    const viewport = ${ui(root)}.getBoundingClientRect();
    for (let x = rect.left + 8; x < rect.right - 5; x += 4) for (let y = rect.top + 8; y < rect.bottom - 5; y += 4) {
      if (document.elementFromPoint(x, y)?.closest(${JSON.stringify(drawing)}) === object) {
        return { origin: { x, y }, edge: { x, y: viewport.bottom - 5 }, scroll: ${ui(root)}.scrollTop };
      }
    }
  })()`);
  const drag = (type, at, buttons) => call('Input.dispatchMouseEvent', { type, ...at, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const scroll = () => evaluate(`${ui(root)}.scrollTop`);
  const state = () => evaluate(`${ui(root)}.dataset.wordFloatingMoving`);
  const stable = () => evaluate('new Promise(resolve => { let count = 5; function frame() { if (--count) requestAnimationFrame(frame); else resolve() } requestAnimationFrame(frame) })');
  const move = async () => {
    const at = await point();
    assert.ok(at);
    await drag('mousePressed', at.origin, 1);
    await drag('mouseMoved', at.edge, 1);
    const moved = await until(async () => (await scroll()) > at.scroll + 36 && state(), 'holding the image at the viewport edge scrolls without extra motion');
    return { ...at, first: await scroll(), moved };
  };
  const start = await move();
  const invalid = await until(async () => await state() === 'invalid' && await scroll(), 'moving across the page gap leaves no allowed image drop');
  await shot('docx-floating-image-cross-page-limit');
  await press('Escape', 'Escape', 27);
  await drag('mouseReleased', start.edge, 0);
  await stable();
  const cancelled = await scroll();
  await stable();
  assert.equal(await scroll(), cancelled);
  assert.equal(await state(), undefined);
  assert.equal((await status()).cursor, baseline.cursor);
  const switched = await move();
  await evaluate(`${ui(title(textFile))}.focus({ preventScroll: true })`);
  await press(' ', 'Space', 32);
  await until(() => evaluate(`document.querySelector('.tab[data-active=true] button.title')?.getAttribute('aria-label') === ${JSON.stringify(textFile)}`),
    'changing file cancels the held floating gesture');
  await drag('mouseReleased', switched.edge, 0);
  await mouseClick(title(fixture));
  await observe(drawing);
  await stable();
  const returned = await scroll();
  await stable();
  assert.equal(await scroll(), returned);
  assert.equal(await state(), undefined);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.deepEqual(readFileSync(join(project, fixture)), original);
  record('paper-floating-edge', undefined, { fixture, start, invalid, cancelled, switched, returned });
  passed('DOCX-UI-011-floating-object-page-gap-and-tab-cancel', 'DOCX-078-floating-object-rejects-other-page');
}

export async function checkDocxPaperDock(context) {
  const { evaluate, call, mouseClick, resize, until, shot, saveDocument, reopenSavedOffice, passed } = context;
  const { scenario, clickGlyph, typing, text, expect, status, record } = driver(context);
  const editor = '[data-window=editor]';
  const line = paragraph('03');
  const target = 'keep';
  const openMenu = label => mouseClick(editor + ' .dock-nav-menu').then(() => mouseClick('[role=menuitem][aria-label=' + JSON.stringify(label) + ']'));
  const paint = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const selection = () => evaluate(`(() => {
    const doc = document.querySelector('.document-body');
    const selection = getSelection();
    const owner = selection.focusNode?.parentElement?.closest('[data-paragraph]');
    const box = document.querySelector(${JSON.stringify(editor)}).getBoundingClientRect();
    return { width: box.width, viewport: innerWidth, top: doc.scrollTop, paragraph: owner?.dataset.paragraph,
      selection: selection.toString(), focus: document.activeElement === doc,
      tab: document.querySelector('.document-ribbon [role=tab][aria-selected=true]')?.getAttribute('aria-label') };
  })()`);
  const separator = () => evaluate(`(() => {
    const editor = document.querySelector(${JSON.stringify(editor)});
    const bounds = editor.getBoundingClientRect();
    const own = editor.querySelector(':scope > .handle.right');
    const edge = own ?? [...document.querySelectorAll('.dock > .handle.right')].find(handle =>
      Math.abs(handle.getBoundingClientRect().left + handle.getBoundingClientRect().width / 2 - bounds.left) < 3);
    const hit = edge?.getBoundingClientRect();
    return hit && { x: hit.left + hit.width / 2 - (own ? 1 : 2), y: hit.top + hit.height / 2,
      sign: own ? 1 : -1, neighbor: own ? [...document.querySelectorAll('.dock')].find(dock => dock !== editor)?.dataset.window : edge.parentElement.dataset.window };
  })()`);
  const pointer = (type, x, y, buttons, clickCount) => call('Input.dispatchMouseEvent', { type, x, y, button: 'left', buttons,
    ...(clickCount ? { clickCount } : {}) });
  const drag = async (from, dx, preview) => {
    await pointer('mouseMoved', from.x, from.y, 0);
    await pointer('mousePressed', from.x, from.y, 1, 1);
    await pointer('mouseMoved', from.x + dx / 2, from.y, 1);
    await pointer('mouseMoved', from.x + dx, from.y, 1);
    if (preview) await preview();
    await pointer('mouseReleased', from.x + dx, from.y, 0, 1);
    await paint();
  };
  await resize(1280, 920);
  await scenario(source);
  const initial = (await status()).cursor;
  const original = await text(line);
  await clickGlyph(line, 'Break here: ke'.length, [1, 2]);
  assert.equal((await selection()).selection, target);
  await mouseClick('[role=tab][aria-label="插入"]');
  const maximized = await selection();
  assert.equal(maximized.tab, '插入');
  await openMenu('取消最大化');
  await paint();
  const restored = await selection();
  const edge = await separator();
  assert.ok(edge, 'the real split Dock separator is present');
  await drag(edge, (416 - restored.width) * edge.sign);
  const narrowInsert = await selection();
  assert.ok(Math.abs(narrowInsert.width - 416) <= 2, JSON.stringify({ edge, restored, narrowInsert }));
  for (const state of [restored, narrowInsert]) {
    assert.equal(state.selection, target, JSON.stringify(state));
    assert.equal(state.tab, maximized.tab);
    assert.ok(Math.abs(state.top - maximized.top) <= 1);
  }
  await mouseClick('[role=tab][aria-label="开始"]');
  await until(() => evaluate(`(() => {
    const limits = document.querySelector(${JSON.stringify(editor)}).getBoundingClientRect();
    const items = ['input[aria-label="字体"]', 'input[aria-label="字号"]', 'button[aria-label="加粗"]', 'button[aria-label="左对齐"]', 'button[aria-label="粘贴"]'];
    return items.every(selector => {
      const item = document.querySelector('.document-ribbon:not([hidden]) ' + selector);
      const box = item?.getBoundingClientRect();
      return box?.width > 0 && box.left >= limits.left && box.right <= limits.right;
    });
  })()`), 'common commands fit in a true 416 px editor Dock at 1280 px');
  await shot('docx-ribbon-416px-split');
  const atNarrow = await separator();
  const adjacent = await evaluate(`document.querySelector('[data-window=' + ${JSON.stringify(atNarrow.neighbor)} + ']').getBoundingClientRect().width`);
  await drag(atNarrow, (adjacent - 20) * atNarrow.sign, async () => {
    await until(() => evaluate('Boolean(document.querySelector(".fold-preview"))'), 'moving to the end previews folding the adjacent Dock');
    await shot('docx-ribbon-dock-fold-preview');
  });
  const folded = await selection();
  assert.equal(folded.selection, target);
  assert.equal(folded.tab, '开始');
  await mouseClick('#activity [data-rail-view=' + JSON.stringify(atNarrow.neighbor) + ']');
  await paint();
  const shown = await selection();
  assert.equal(shown.selection, target);
  await openMenu('最大化');
  await paint();
  const final = await selection();
  assert.equal(final.selection, target);
  assert.equal(final.tab, '开始');
  assert.ok(final.width > narrowInsert.width);
  assert.equal((await status()).cursor, initial);
  await typing('kept');
  const replacement = original.replace(target, 'kept');
  await expect(line, replacement);
  await mouseClick(action('撤销'));
  await expect(line, original);
  await mouseClick(action('重做'));
  await expect(line, replacement);
  await saveDocument();
  await reopenSavedOffice(source, line);
  await expect(line, replacement);
  record('paper-dock', source, { fixture: source, maximized, restored, narrowInsert, folded, shown, final });
  passed('DOCX-UI-014-1280px-split-dock-resize-fold-focus');
}

async function chooseWorkbenchTheme({ hit, until, evaluate }, theme) {
  await hit('open appearance settings', '#activity [data-rail-view=account]');
  await hit('open general settings', '.management-home button[aria-label="设置"]');
  const label = theme === 'light' ? '浅色' : '深色';
  await hit('choose ' + theme + ' theme', '.theme-options button[aria-label=' + JSON.stringify(label) + ']');
  await hit('apply the theme', '.management-footer .primary-button');
  await until(() => evaluate('document.documentElement.dataset.theme === ' + JSON.stringify(theme)), 'the workbench switches to ' + theme + ' mode');
  await hit('return to the same document', '.management-header button[aria-label="关闭管理中心"]');
}

const chooseLightTheme = context => chooseWorkbenchTheme(context, 'light');

export async function checkDocxPaperAuthoredTheme(context) {
  const { evaluate, mouseClick, hit, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, status, record } = driver(context);
  await resize(1600, 960);
  await scenario(authoredPage);
  await mouseClick(ribbon + ' .office-file-menu');
  await hit('open the document properties pane', '[role=menuitem][aria-label="文档属性"]');
  await observe('.office-properties:not([hidden])');
  const para = '[data-paragraph="word:para:00004206"]';
  const p = paper + ' ' + para;
  const selected = 'Selected';
  await clickGlyph(p, 3, [1, 2]);
  assert.equal(await evaluate('getSelection().toString()'), selected);
  const authored = (surface = paper) => evaluate(`(() => {
    const page = document.querySelector(${JSON.stringify(surface)});
    const node = Array.from(page.querySelector(${JSON.stringify(para)}).querySelectorAll('span'))
      .find(run => run.textContent === ${JSON.stringify(selected)});
    return { page: getComputedStyle(page).backgroundColor, run: node && [getComputedStyle(node).backgroundColor, getComputedStyle(node).color] };
  })()`);
  const controls = () => evaluate(`(() => {
    const root = document.querySelector('.document-body');
    const style = getComputedStyle(root);
    const surface = (query, attribute) => getComputedStyle(document.querySelector(query))[attribute];
    return { frame: style.backgroundColor, caret: style.caretColor,
      selection: style.getPropertyValue('--word-selection-fill'), handle: style.getPropertyValue('--word-handle-fill'),
      formControl: style.getPropertyValue('--word-control-stroke'),
      ribbon: surface('.document-ribbon', 'backgroundColor'), status: surface('.editor-status', 'color'),
      inspector: surface('.office-properties', 'backgroundColor'), inspectorBorder: surface('.office-properties', 'borderInlineStartColor'),
      scrollTop: root.scrollTop, scrollLeft: root.scrollLeft, selected: getSelection().toString() };
  })()`);
  const palette = async theme => {
    await mouseClick(action('字体颜色'));
    const panel = '.word-font-palette';
    await observe(panel);
    const result = await evaluate(`(() => {
      const menu = document.querySelector('.word-font-palette');
      const style = getComputedStyle(menu);
      const swatch = [...menu.querySelectorAll('.word-palette-swatch')].map(node => {
        const paint = getComputedStyle(node);
        return [node.getAttribute('aria-label'), paint.backgroundColor, paint.borderColor];
      });
      return { background: style.backgroundColor, border: style.borderColor, ink: style.color, swatch };
    })()`);
    await shot('docx-authored-palette-' + theme);
    await press('Escape', 'Escape', 27);
    await until(() => evaluate('!document.querySelector(".word-font-palette")'), 'the color palette dismisses without leaving a preview');
    return result;
  };
  await mouseClick(action('文字高亮'));
  await hit('mark the selected native word', '[role=menuitem][aria-label="黄色"]');
  const yellow = await until(async () => {
    const result = await authored();
    return result.run?.[0] === 'rgb(255, 255, 0)' && result;
  }, 'the authored highlight is visible in the current theme');
  assert.equal(yellow.page, 'rgb(247, 249, 243)');
  const beforeTheme = await status();
  await until(() => evaluate(`getSelection().toString() === ${JSON.stringify(selected)}`), 'the applied native highlight preserves the paper range');
  const searchColors = async theme => {
    await mouseClick(action('查找命令'));
    await observe('.office-command-search');
    await context.call('Input.insertText', { text: '高级查找' });
    await mouseClick('.office-command-search .office-command-result[aria-label="高级查找"]');
    const dialog = '.word-advanced-find[open]';
    await observe(dialog);
    await context.call('Input.insertText', { text: selected });
    await mouseClick(dialog + ' button[aria-label="查找"]');
    await observe(dialog + ' [data-word-find-result]');
    await mouseClick(dialog + ' button[aria-label="下一处匹配"]');
    const outline = '.word-find-outline span';
    await observe(outline);
    const colors = await evaluate(`(() => {
      const marker = document.querySelector(${JSON.stringify(outline)});
      const range = [...CSS.highlights.get('echo-word-find').values()][0];
      const ink = getComputedStyle(range.startContainer.parentElement);
      return { authored: ink.backgroundColor, fill: ink.getPropertyValue('--word-find-fill').trim(),
        outline: getComputedStyle(marker).borderTopColor, selection: getSelection().toString(),
        hits: CSS.highlights.get('echo-word-find-all').size };
    })()`);
    assert.equal(colors.authored, yellow.run[0]);
    assert.equal(colors.selection, selected);
    assert.ok(colors.hits >= 1);
    assert.notEqual(colors.outline, colors.authored);
    assert.equal((await status()).revision, beforeTheme.revision);
    await shot('docx-original-highlight-with-find-' + theme);
    await mouseClick(dialog + ' button[aria-label="关闭"]');
    await until(() => evaluate('!CSS.highlights.has("echo-word-find") && !CSS.highlights.has("echo-word-find-all")'
      + ' && !document.querySelector(".word-find-outline")'), 'closing search clears only its paper decorations');
    assert.deepEqual(await authored(), yellow);
    await clickGlyph(p, 3, [1, 2]);
    return colors;
  };
  const dark = await controls();
  const darkSearch = await searchColors('dark');
  await shot('docx-authored-format-dark');
  const darkPalette = await palette('dark');
  await chooseLightTheme(context);
  await observe('.office-properties:not([hidden])');
  const light = await controls();
  assert.deepEqual(await authored(), yellow);
  for (const key of ['frame', 'caret', 'selection', 'handle', 'formControl', 'ribbon', 'status', 'inspector', 'inspectorBorder']) {
    assert.notEqual(light[key], dark[key], key);
  }
  assert.equal(light.selected, dark.selected);
  assert.ok(Math.abs(light.scrollTop - dark.scrollTop) <= 1);
  assert.ok(Math.abs(light.scrollLeft - dark.scrollLeft) <= 1);
  assert.equal((await status()).revision, beforeTheme.revision);
  assert.equal((await status()).dirty, true);
  await shot('docx-authored-format-light');
  const lightSearch = await searchColors('light');
  assert.notEqual(darkSearch.fill, lightSearch.fill);
  assert.notEqual(darkSearch.outline, lightSearch.outline);
  const lightPalette = await palette('light');
  assert.deepEqual(lightPalette.swatch.map(color => color.slice(0, 2)), darkPalette.swatch.map(color => color.slice(0, 2)));
  for (const key of ['background', 'border', 'ink']) assert.notEqual(lightPalette[key], darkPalette[key], key);
  assert.notEqual(lightPalette.swatch[0][2], darkPalette.swatch[0][2]);
  assert.equal(await evaluate('getSelection().toString()'), selected);
  await mouseClick(action('撤销'));
  await until(async () => (await authored()).run?.[0] !== yellow.run[0], 'undo removes authored highlighting');
  await mouseClick(action('重做'));
  await until(async () => (await authored()).run?.[0] === yellow.run[0], 'redo restores authored highlighting');
  await saveDocument();
  const doc = strFromU8(unzipSync(readFileSync(join(project, authoredPage)))['word/document.xml']);
  assert.match(doc, /<w:background\b[^>]*w:color="F7F9F3"/u);
  assert.match(doc, /<w:highlight w:val="yellow"\/>[\s\S]*?<w:t[^>]*>Selected<\/w:t>/u);
  await reopenSavedOffice(authoredPage, p);
  assert.deepEqual(await authored(), yellow);
  await hit('open the DOCX print preview', '.document-reading-controls button[aria-label="打印预览"]');
  const print = '.word-print-preview[open] .word-print-paper';
  await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(print + ' ' + para)}))`), 'the print preview includes the authored paragraph');
  const background = '.word-print-preview[open] input[data-word-print-option="background"]';
  if (!await evaluate(`document.querySelector(${JSON.stringify(background)}).checked`)) await mouseClick(background);
  const printed = await until(async () => {
    const example = await authored(print);
    return example.page === yellow.page && example.run?.[0] === yellow.run[0] && example;
  }, 'printing with the background option preserves the original paper and run colors');
  assert.deepEqual(printed, yellow);
  assert.equal(await evaluate(`Boolean(document.querySelector(${JSON.stringify(print + ' [data-word-selected], ' + print + ' .word-picture-handles')}))`), false);
  await shot('docx-authored-format-print-preview');
  record('paper-authored-theme', authoredPage, { fixture: authoredPage, dark, light, darkPalette, lightPalette, yellow, printed });
  record('paper-search-theme', undefined, { fixture: authoredPage, darkSearch, lightSearch });
  passed('DOCX-UI-038-authored-background-highlight-and-print', 'DOCX-033-find-active-and-authored-highlight-light-dark');
}

export async function checkDocxPaperOverlayTheme(context) {
  const [drawing, form] = paperOverlayThemeFixtures;
  const { evaluate, mouseClick, resize, shot, project, toggleMax, passed, ui } = context;
  const { scenario, observe, clickGlyph, press, cursor, status, record } = driver(context);
  const paths = [drawing, form].map(name => join(project, name));
  const bytes = paths.map(path => readFileSync(path));
  const chosen = paper + ' [data-word-picture="1"]';
  const outline = chosen + ' .word-picture-surface';
  const grip = chosen + ' .word-picture-resize[data-word-resize="1,1"]';
  const visible = node => evaluate(ui(node) + '.scrollIntoView({ block: "center", inline: "nearest" })');
  const imageColors = () => evaluate(`(() => {
    const picture = ${ui(chosen)};
    const surface = getComputedStyle(${ui(outline)});
    const handle = getComputedStyle(${ui(grip)}, '::after');
    const image = picture.querySelector('img');
    return { outline: surface.outlineColor, outlineStyle: surface.outlineStyle, fill: handle.backgroundColor, border: handle.borderColor,
      color: surface.getPropertyValue('--word-object-stroke'),
      width: picture.getBoundingClientRect().width, height: picture.getBoundingClientRect().height,
      image: [image.currentSrc, image.naturalWidth, image.naturalHeight], selected: picture.hasAttribute('data-selected') };
  })()`);
  await resize(1520, 950);
  await scenario(drawing);
  await visible(chosen);
  await mouseClick(chosen);
  await observe(chosen + '[data-selected]');
  const pictureBefore = await status();
  const darkPicture = await imageColors();
  await shot('docx-object-theme-dark');
  await chooseWorkbenchTheme(context, 'light');
  const lightPicture = await imageColors();
  await shot('docx-object-theme-light');
  record('paper-object-theme', undefined, { drawing, darkPicture, lightPicture });
  assert.equal(lightPicture.selected, true);
  for (const key of ['width', 'height', 'image']) assert.deepEqual(lightPicture[key], darkPicture[key], key);
  assert.equal(darkPicture.outlineStyle, 'solid');
  assert.equal(lightPicture.outlineStyle, 'solid');
  for (const key of ['outline', 'fill', 'border']) assert.notEqual(lightPicture[key], darkPicture[key], key);
  assert.equal((await status()).revision, pictureBefore.revision);

  await toggleMax(false);
  await scenario(form);
  const field = paper + ' [data-word-fill-control][aria-label="Permit number"]';
  const design = action('控件设计模式');
  await mouseClick('[role=tab][aria-label="开发工具"]');
  await mouseClick(design);
  await observe(field + '[data-word-control-design]');
  await clickGlyph(field, 3);
  const formBefore = await status();
  const formColors = () => evaluate(`(() => {
    const field = ${ui(field)};
    const ink = getComputedStyle(field);
    const tag = getComputedStyle(field, '::before');
    return { outline: ink.outlineColor, caret: ink.caretColor, text: field.textContent, content: tag.content,
      fill: tag.backgroundColor, border: tag.borderColor, ink: tag.color };
  })()`);
  const originalCaret = await cursor();
  const lightForm = await formColors();
  await shot('docx-form-theme-light');
  await chooseWorkbenchTheme(context, 'dark');
  await observe(field + '[data-word-control-design]');
  const darkForm = await formColors();
  record('paper-form-theme', undefined, { form, lightForm, darkForm, originalCaret });
  assert.deepEqual(await cursor(), originalCaret);
  for (const key of ['text', 'content']) assert.equal(darkForm[key], lightForm[key], key);
  for (const key of ['outline', 'caret', 'fill', 'border', 'ink']) assert.notEqual(darkForm[key], lightForm[key], key);
  assert.equal((await status()).revision, formBefore.revision);
  await shot('docx-form-theme-dark');
  await mouseClick(design);
  assert.equal(await evaluate('Boolean(document.querySelector("[data-word-control-design]"))'), false);
  await press('Escape', 'Escape', 27);
  for (const [index, path] of paths.entries()) assert.deepEqual(readFileSync(path), bytes[index]);
  record('paper-overlay-theme', undefined, { drawing, form, darkPicture, lightPicture, lightForm, darkForm, originalCaret });
  passed('DOCX-UI-038-object-handles-and-control-labels-recolor-in-place');
}

export async function checkDocxPaperFieldMarks(context) {
  const [withFields, withControls] = paperFieldMarkFixtures;
  const { evaluate, mouseClick, resize, until, shot, project, toggleMax, passed, ui } = context;
  const { scenario, observe, clickGlyph, press, status, record } = driver(context);
  const fieldTag = '[data-word-field-id]:not([hidden])';
  const field = paper + ' [data-paragraph] ' + fieldTag;
  const footer = paper + ' footer.word-page-story ' + fieldTag;
  const show = action('显示域底纹');
  const scope = '.office-workspace[data-word-field-shading]';
  const mark = selector => evaluate(`getComputedStyle(${ui(selector)}).backgroundImage`);
  const bytes = name => readFileSync(join(project, name));
  const prior = paperFieldMarkFixtures.map(bytes);
  const moveTo = selector => evaluate(`${ui(selector)}.scrollIntoView({ block: 'center' })`);
  await resize(1510, 950);
  await scenario(withFields);
  const baseline = await status();
  await observe(field);
  await observe(footer);
  assert.equal(await mark(field), 'none');
  assert.equal(await mark(footer), 'none');
  await moveTo(field);
  await mouseClick(field);
  await observe(field + '[data-word-field-focused]');
  assert.match(await mark(field), /^linear-gradient/u);
  assert.equal(await mark(footer), 'none');
  const ordinary = paper + ' p[data-word-paper-text]:not(:has(' + fieldTag + '))';
  await clickGlyph(ordinary, 3);
  assert.equal(await mark(field), 'none');
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(show);
  await observe(scope);
  const dark = { body: await mark(field), footer: await mark(footer) };
  assert.match(dark.body, /^linear-gradient/u);
  assert.equal(dark.body, dark.footer);
  await shot('docx-edit-field-shading-dark');
  await chooseWorkbenchTheme(context, 'light');
  const light = { body: await mark(field), footer: await mark(footer) };
  assert.notEqual(light.body, dark.body);
  assert.equal(light.body, light.footer);
  await shot('docx-edit-field-shading-light');
  await mouseClick('button.document-mode[aria-label="只读"]');
  await until(() => evaluate(`!${ui(scope)}`), 'reading suppresses the field editing preference');
  await observe(footer);
  assert.equal(await mark(field), 'none');
  assert.equal(await mark(footer), 'none');
  await mouseClick('.document-reading-controls button[aria-label="打印预览"]');
  const print = '.word-print-preview[open] .word-print-paper ' + fieldTag;
  await observe(print);
  assert.equal(await mark(print), 'none');
  await shot('docx-field-shading-omitted-from-print');
  await press('Escape', 'Escape', 27);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.equal((await status()).dirty, false);
  assert.deepEqual(bytes(withFields), prior[0]);

  await toggleMax(false);
  await scenario(withControls);
  const control = label => paper + ' [data-word-fill-control][aria-label=' + JSON.stringify(label) + ']';
  const first = control('Permit number'), second = control('Operator instructions');
  const contents = selector => evaluate(`getComputedStyle(${ui(selector)}, '::before').content`);
  const appearance = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    const style = getComputedStyle(node);
    return { text: node.textContent, ink: style.color, background: style.backgroundColor };
  })()`);
  const original = await appearance(first);
  assert.equal(await contents(first), 'none');
  assert.equal(await contents(second), 'none');
  await clickGlyph(first, 3);
  const selected = await contents(first);
  assert.equal(selected, '"Permit number"');
  assert.equal(await contents(second), 'none');
  await clickGlyph(second, 3);
  assert.equal(await contents(first), 'none');
  assert.equal(await contents(second), '"Operator instructions"');
  await mouseClick('[role=tab][aria-label="开发工具"]');
  const design = action('控件设计模式');
  await mouseClick(design);
  await observe(first + '[data-word-control-design]');
  assert.equal(await contents(first), selected);
  await shot('docx-control-mark-design-and-focus');
  await mouseClick(design);
  await until(() => evaluate('!document.querySelector("[data-word-control-design]")'), 'disabling design removes every design label');
  assert.equal(await contents(first), 'none');
  assert.deepEqual(await appearance(first), original);
  await mouseClick('button.document-mode[aria-label="只读"]');
  await until(() => evaluate('!document.querySelector("[data-word-focused-control-label]")'), 'reading removes fill targets and their labels');
  assert.deepEqual(bytes(withControls), prior[1]);
  assert.equal((await status()).dirty, false);
  record('paper-field-control-marks', undefined, { withFields, withControls, dark, light, original, selected });
  passed('DOCX-045-focus-configured-fields-and-control-labels-nonprinting');
}

export async function checkDocxPaperColorPalette(context) {
  const [fixture] = paperColorPaletteFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, typing, status, history: visitHistory, record } = driver(context);
  const line = paper + ' p[data-paragraph="word:para:00007357"]';
  const panel = '.word-font-palette';
  const chip = panel + ' [data-word-theme-color="accent1"]';
  const target = action('字体颜色');
  await resize(1520, 960);
  await scenario(fixture);
  const original = unzipSync(readFileSync(join(project, fixture)));
  await clickGlyph(line, 3, [1, 2]);
  const selected = await evaluate('getSelection().toString()');
  assert.ok(selected.length > 1);
  const appearance = () => evaluate(`(() => {
    const paragraph = document.querySelector(${JSON.stringify(line)});
    const spans = [...paragraph.querySelectorAll('.word-run')];
    const text = spans.find(run => run.textContent === ${JSON.stringify(selected)}) ?? spans[0];
    return { ink: getComputedStyle(text).color, paper: getComputedStyle(paragraph.closest('.office-page')).backgroundColor };
  })()`);
  const authored = await appearance();
  assert.equal(authored.ink, 'rgb(43, 105, 56)');
  const before = await status();
  await mouseClick(target);
  await observe(chip);
  const at = await until(() => mousePoint(chip).catch(() => undefined), 'the authored theme swatch can be pointed at');
  const swatch = () => evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(chip)})).backgroundColor`);
  const dark = await swatch();
  assert.equal(dark, 'rgb(55, 102, 152)');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...at });
  await until(() => evaluate('CSS.highlights.has("word-color-preview")'), 'hover previews a color on the retained paper selection');
  assert.equal((await status()).cursor, before.cursor);
  await shot('docx-theme-palette-hover');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!CSS.highlights.has("word-color-preview")'), 'cancel clears the preview without changing the document');
  assert.deepEqual(await appearance(), authored);
  await chooseLightTheme(context);
  await clickGlyph(line, 3, [1, 2]);
  await mouseClick(target);
  await observe(chip);
  assert.equal(await swatch(), dark);
  await mouseClick(chip);
  const changed = await until(async () => {
    const current = await appearance();
    return current.ink === dark && current;
  }, 'selecting the document theme color applies to the chosen Word range');
  assert.equal(changed.paper, authored.paper);
  assert.equal((await status()).cursor, before.cursor + 1);
  await mouseClick(target);
  await observe(panel + ' [aria-label="#376698"]');
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(panel + ' input[type=color][aria-label="自定义字体颜色"]')})?.value`), '#376698');
  await press('Escape', 'Escape', 27);
  await mouseClick(action('撤销'));
  await until(async () => (await appearance()).ink === authored.ink, 'undo restores the authored direct color');
  await mouseClick(action('重做'));
  await until(async () => (await appearance()).ink === dark, 'redo restores the chosen theme color');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  const xml = strFromU8(archive['word/document.xml']);
  const scope = xml.match(/<w:p\b[^>]*w14:paraId="00007357"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(scope, /<w:color\b[^>]*w:val="376698"[^>]*w:themeColor="accent1"/u);
  assert.deepEqual(archive['word/theme/theme1.xml'], original['word/theme/theme1.xml']);
  await reopenSavedOffice(fixture, line);
  assert.deepEqual(await appearance(), changed);
  await shot('docx-themed-font-color-reopened');
  record('paper-font-color', fixture, { fixture, selected, authored, dark, changed, before: before.cursor });
  const resume = async () => {
    await mouseClick('button.document-mode[aria-label="编辑"]');
    await observe('.document-body[data-word-paper-editor]');
    await clickGlyph(line, 3, [1, 2]);
    assert.equal(await evaluate('getSelection().toString()'), selected);
  };
  const nativeRun = () => {
    const pack = unzipSync(readFileSync(join(project, fixture)));
    assert.deepEqual(pack['word/theme/theme1.xml'], original['word/theme/theme1.xml']);
    const paragraph = strFromU8(pack['word/document.xml']).match(/<w:p\b[^>]*w14:paraId="00007357"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
    return [...paragraph.matchAll(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/gu)]
      .find(match => match[0].includes('>' + selected + '</w:t>'))?.[0];
  };
  const hex = panel + ' input[aria-label="十六进制颜色"]';
  const setHex = async value => {
    await mouseClick(hex);
    assert.equal(await evaluate(`document.activeElement === document.querySelector(${JSON.stringify(hex)})`), true);
    const modifiers = process.platform === 'darwin' ? 4 : 2;
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers, commands: ['selectAll'] });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
    await typing(value);
    assert.equal(await evaluate(`document.querySelector(${JSON.stringify(hex)})?.value`), value);
  };
  const history = async (initial, applied) => {
    await visitHistory('撤销');
    await until(async () => (await appearance()).ink === initial.ink, 'undo restores the previous paper font color');
    await visitHistory('重做');
    await until(async () => (await appearance()).ink === applied.ink, 'redo restores the chosen paper font color');
  };
  await resume();
  await mouseClick(target);
  const pending = (await status()).cursor;
  await setHex('XYZ');
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(hex)}).getAttribute('aria-invalid')`), 'true');
  await press('Escape','Escape',27);
  assert.equal((await status()).cursor, pending);
  assert.equal(await evaluate('getSelection().toString()'), selected);
  await mouseClick(target);
  await setHex('#2266AA');
  await until(() => evaluate('CSS.highlights.has("word-color-preview")'), 'typing a hex value previews the selection without a native write');
  assert.equal((await status()).cursor, pending);
  await press('Enter','Enter',13);
  const custom = await until(async () => {
    const state = await appearance();
    return state.ink === 'rgb(34, 102, 170)' && state;
  }, 'enter applies the hex color exactly once to the original paper selection');
  assert.equal((await status()).cursor, pending + 1);
  await history(changed, custom);
  await saveDocument();
  assert.match(nativeRun(), /<w:color w:val="2266AA"\s*\/>/iu);
  await reopenSavedOffice(fixture, line);
  assert.deepEqual(await appearance(), custom);
  record('paper-custom-font-color', undefined, { fixture, custom });
  await resume();
  await mouseClick(target);
  await observe(panel + ' [aria-label="#2266AA"]');
  await mouseClick(panel + ' [aria-label="自动"]');
  await until(async () => (await appearance()).ink !== custom.ink, 'automatic color restores paper ink');
  const automatic = await appearance();
  await history(custom, automatic);
  await saveDocument();
  assert.match(nativeRun(), /<w:color w:val="auto"\s*\/>/u);
  await reopenSavedOffice(fixture, line);
  assert.deepEqual(await appearance(), automatic);
  await resume();
  await mouseClick(target);
  const clear = (await status()).cursor;
  await mouseClick(panel + ' [aria-label="无色"]');
  await until(async () => (await status()).cursor === clear + 1, 'clear removes the explicit color from the selected native run');
  const inherited = await appearance();
  await visitHistory('撤销');
  await until(async () => (await status()).cursor === clear, 'undo restores automatic as an explicit color');
  await visitHistory('重做');
  await until(async () => (await status()).cursor === clear + 1, 'redo clears explicit color with no other changes');
  await saveDocument();
  assert.doesNotMatch(nativeRun(), /<w:color/u);
  await reopenSavedOffice(fixture, line);
  assert.deepEqual(await appearance(), inherited);
  await shot('docx-custom-color-cleared-reopened');
  record('paper-font-color-options', fixture, { fixture, selected, changed, custom, automatic, inherited });
  passed('DOCX-UI-019-authored-theme-swatches-hover-and-native-roundtrip', 'DOCX-UI-005-color-menu-retains-range');
}

export async function checkDocxPaperAuthoredTyping(context) {
  const [fixture] = paperStyleGalleryFixtures;
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, until, passed, host, activeDocument } = context;
  const { scenario, clickGlyph, typing, press, text, expect, cursor, status, history, record } = driver(context);
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.blocks;
  const source = unzipSync(readFileSync(join(project, fixture)));
  await resize(1536, 950);
  await scenario(fixture);
  const paragraphId = await evaluate(`[...document.querySelectorAll('.office-page p[data-paragraph]')].find(node =>
    node.textContent.startsWith('Transfer entry')).dataset.paragraph`);
  const line = paper + ' p[data-paragraph=' + JSON.stringify(paragraphId) + ']';
  const original = await text(line);
  const begin = (await status()).cursor;
  const formatAt = phrase => evaluate(`(() => {
    const paragraph = document.querySelector(${JSON.stringify(line)});
    const text = [...paragraph.querySelectorAll('span')].find(node => node.textContent.includes(${JSON.stringify(phrase)}));
    const style = getComputedStyle(text), block = getComputedStyle(paragraph);
    return { size: style.fontSize, color: style.color, weight: style.fontWeight, italic: style.fontStyle, family: style.fontFamily,
      spacing: style.letterSpacing, highlighter: style.backgroundColor, line: block.lineHeight, alignment: block.textAlign };
  })()`);
  const toolbar = () => evaluate(`(() => {
    const root = document.querySelector('.document-ribbon');
    return { font: root.querySelector('[aria-label="字体"]').value, size: root.querySelector('[aria-label="字号"]').value,
      bold: root.querySelector('[aria-label="加粗"]').getAttribute('aria-pressed') };
  })()`);
  const paint = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const operation = async (before, after, write) => {
    await write();
    await expect(line, after);
    await paint();
    await mouseClick(action('撤销'));
    await expect(line, before);
    await paint();
    await mouseClick(action('重做'));
    await expect(line, after);
    await paint();
  };
  const normal = await formatAt('Transfer entry');
  const rich = await formatAt('reference reading');
  assert.equal(rich.weight, '700');
  assert.equal(rich.italic, 'italic');
  assert.equal(rich.color, 'rgb(173, 49, 49)');
  assert.notEqual(normal.size, rich.size);
  await clickGlyph(line, 4);
  await paint();
  const ordinaryTools = await toolbar();
  await shot('docx-authored-typing-before');
  const first = original.slice(0, 4) + 'PLAIN' + original.slice(4);
  await operation(original, first, () => typing('PLAIN'));
  assert.deepEqual(await formatAt('PLAIN'), normal);
  const second = first.replace('reference', 'GAUGE');
  await clickGlyph(line, first.indexOf('reference') + 3, [1, 2]);
  assert.equal(await evaluate('getSelection().toString()'), 'reference');
  await operation(first, second, () => typing('GAUGE'));
  assert.deepEqual(await formatAt('GAUGE'), rich);
  await clickGlyph(line, second.indexOf('GAUGE') + 2);
  await paint();
  const richTools = await toolbar();
  assert.equal(richTools.size, '21');
  assert.equal(richTools.bold, 'true');
  assert.notEqual(ordinaryTools.size, richTools.size);
  const edge = second.indexOf('GAUGE');
  await clickGlyph(line, edge);
  await paint();
  const edgeTools = await toolbar();
  const cursorBefore = await cursor();
  const previous = (await status()).cursor;
  await mouseClick(action('加粗'));
  assert.equal((await status()).cursor, previous);
  assert.equal((await cursor()).offset, cursorBefore.offset);
  const third = second.slice(0, edge) + 'EDGE' + second.slice(edge);
  await operation(second, third, () => typing('EDGE'));
  const edgeFormat = await formatAt('EDGE');
  assert.notEqual(edgeFormat.weight === '700', edgeTools.bold === 'true');
  assert.deepEqual(await formatAt('GAUGE'), rich);
  await shot('docx-authored-typing-mixed-runs');
  await clickGlyph(line, third.length);
  await press('Enter', 'Enter', 13);
  const blank = await until(async () => {
    const point = await cursor();
    return point && point.id !== paragraphId && point.offset === 0 && point;
  }, 'Enter creates an empty following paragraph and moves the insertion caret to it');
  const following = paper + ' p[data-paragraph=' + JSON.stringify(blank.id) + ']';
  const inspectNext = async () => (await model()).find(block => block.id === blank.id);
  assert.equal((await inspectNext()).styleId, 'Normal');
  await paint();
  const emptyTools = await toolbar();
  assert.notEqual(emptyTools.size, richTools.size);
  await history('撤销');
  await until(async () => !(await inspectNext()), 'undo removes the new paragraph without changing the original run formatting');
  await paint();
  await history('重做');
  await until(async () => (await inspectNext())?.styleId === 'Normal', 'redo restores the next style on the new paragraph');
  await until(async () => (await cursor())?.id === blank.id, 'redo restores the insertion caret in the following paragraph');
  await typing('Next style check');
  await expect(following, 'Next style check');
  await paint();
  await mouseClick(action('撤销'));
  await expect(following, '');
  await paint();
  await mouseClick(action('重做'));
  await expect(following, 'Next style check');
  assert.equal((await status()).cursor, begin + 5);
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, fixture)));
  for (const part of Object.keys(source).filter(part => part !== 'word/document.xml')) assert.deepEqual(saved[part], source[part]);
  const xml = strFromU8(saved['word/document.xml']);
  const rebuilt = [...xml.matchAll(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/gu)].map(match => match[0]);
  const replacement = rebuilt.find(run => /<w:t[^>]*>GAUGE(?: reading)?<\/w:t>/u.test(run));
  assert.match(replacement, /<w:rStyle w:val="ReadingEmphasis"\s*\/>/u);
  assert.match(xml, /<w:pStyle w:val="Normal"\s*\/>[\s\S]*?<w:t[^>]*>Next style check<\/w:t>/u);
  await reopenSavedOffice(fixture, line);
  await expect(line, third);
  await expect(following, 'Next style check');
  assert.deepEqual(await formatAt('GAUGE'), rich);
  assert.deepEqual(await formatAt('PLAIN'), normal);
  assert.deepEqual(await formatAt('EDGE'), edgeFormat);
  await shot('docx-authored-typing-reopened');
  record('paper-authored-typing', fixture, { fixture, paragraphId, normal, rich, edgeFormat, ordinaryTools, richTools, edgeTools, emptyTools });
  passed('DOCX-095-authored-style-boundaries-and-native-roundtrip', 'DOCX-096-typing-format-and-style-next');
}

export async function checkDocxPaperFontCombo(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, until, shot, saveDocument, reopenSavedOffice, project, passed, ui } = context;
  const { scenario, observe, clickGlyph, press, typing, status, history, record } = driver(context);
  const line = paragraph('03');
  const font = ribbon + ' input[aria-label="字体"]';
  const size = ribbon + ' input[aria-label="字号"]';
  const pane = '.word-font-combo-menu';
  const search = pane + ' input[aria-label="筛选字体"]';
  const number = pane + ' input[aria-label="输入字号"]';
  const preview = pane + ' .word-font-combo-preview';
  const file = join(project, source);
  const sets = () => evaluate(`(() => {
    const p = ${ui(line)};
    const index = p.textContent.indexOf('keep');
    const covers = offset => {
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const node = walker.currentNode;
        if (offset < node.length) {
          const { fontFamily, fontSize, fontWeight, color } = getComputedStyle(node.parentElement);
          return { fontFamily, fontSize, fontWeight, color };
        }
        offset -= node.length;
      }
    };
    return { first: covers(1), selected: covers(index), next: covers(index + 5) };
  })()`);
  const sameSelection = () => until(() => evaluate('getSelection().toString() === "keep"'), 'the format popup retains the original paper range');
  const replace = async value => {
    const modifiers = process.platform === 'darwin' ? 4 : 2;
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers, commands: ['selectAll'] });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
    await typing(value);
  };
  await resize(464, 920);
  await scenario(source);
  const existing = unzipSync(readFileSync(file));
  await clickGlyph(line, 'Break here: kee'.length, [1, 2]);
  await sameSelection();
  const before = await sets();
  const baseline = await status();
  await mouseClick(font);
  await observe(search);
  const popup = await evaluate(`(() => {
    const rect = ${ui(pane)}.getBoundingClientRect();
    return { left: rect.left, right: rect.right, bottom: rect.bottom, width: innerWidth, height: innerHeight };
  })()`);
  assert.ok(popup.left >= 0 && popup.right <= popup.width && popup.bottom <= popup.height);
  const count = () => evaluate(`document.querySelectorAll(${JSON.stringify(pane + ' [role=option]')}).length`);
  assert.ok(await count() > 5);
  const list = pane + ' .word-font-combo-options';
  const pointOnList = await mousePoint(list);
  const viewScroll = () => evaluate(`document.querySelector('.document-body').scrollTop`);
  const paperScrollBefore = await viewScroll();
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...pointOnList, deltaX: 0, deltaY: 320 });
  const scrolled = await until(() => evaluate(`${ui(list)}.scrollTop`), 'the wheel scrolls the actual combo list');
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...pointOnList, deltaX: 0, deltaY: 260 });
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  assert.equal(await viewScroll(), paperScrollBefore);
  await typing('Geo');
  await until(async () => await count() === 1, 'typing in the font combo filters to Georgia');
  const georgia = pane + ' [role=option][aria-label="Georgia"]';
  const point = await mousePoint(georgia);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
  await until(() => evaluate(`${ui(preview)}.style.fontFamily === 'Georgia'`), 'hover previews Georgia in the selected-text sample');
  const paperHover = await until(async () => {
    const value = await sets();
    return value.selected.fontFamily.includes('Georgia') && value;
  }, 'hover previews Georgia only on the selected paper glyphs');
  assert.deepEqual({ first: paperHover.first, next: paperHover.next }, { first: before.first, next: before.next });
  assert.equal((await status()).cursor, baseline.cursor);
  await shot('docx-font-combo-filter-hover-416');
  await press('Escape', 'Escape', 27);
  await sameSelection();
  assert.deepEqual(await sets(), before);
  assert.equal((await status()).cursor, baseline.cursor);
  await mouseClick(font);
  await typing('Geo');
  await press('ArrowDown', 'ArrowDown', 40);
  assert.equal(await evaluate(`${ui(search)}.getAttribute('aria-activedescendant') === ${ui(georgia)}?.id`), true);
  await press('Enter', 'Enter', 13);
  const withFont = await until(async () => {
    const next = await sets();
    return next.selected.fontFamily.includes('Georgia') && next;
  }, 'Enter changes just the source paper selection to Georgia');
  await sameSelection();
  assert.deepEqual(withFont, { ...before, selected: { ...before.selected, fontFamily: withFont.selected.fontFamily } });
  assert.equal((await status()).cursor, baseline.cursor + 1);
  await mouseClick(font);
  await observe(georgia + '[aria-selected="true"]');
  await press('Escape', 'Escape', 27);
  await sameSelection();
  await mouseClick(size);
  await observe(number);
  await typing('401');
  await press('Enter', 'Enter', 13);
  await observe(number + '[aria-invalid="true"]');
  await observe(pane + ' [role=status]:not([hidden])');
  assert.equal((await status()).cursor, baseline.cursor + 1);
  await replace('21.5');
  await press('Enter', 'Enter', 13);
  const formatted = await until(async () => {
    const next = await sets();
    return Math.abs(parseFloat(next.selected.fontSize) - 21.5 * 4 / 3) < .01 && next;
  }, 'the retained range renders the entered half-point size');
  assert.deepEqual(formatted, { ...withFont, selected: { ...withFont.selected, fontSize: formatted.selected.fontSize } });
  assert.equal((await status()).cursor, baseline.cursor + 2);
  const expect = value => until(async () => JSON.stringify(await sets()) === JSON.stringify(value), 'the expected paper formatting is rendered');
  await history('撤销');
  await expect(withFont);
  await history('撤销');
  await expect(before);
  await history('重做');
  await expect(withFont);
  await history('重做');
  await expect(formatted);
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['word/styles.xml'], existing['word/styles.xml']);
  const xml = strFromU8(saved['word/document.xml']);
  const textRun = [...xml.matchAll(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/gu)].find(match => match[0].includes('>keep</w:t>'))?.[0];
  assert.match(textRun, /<w:rFonts\b[^>]*w:ascii="Georgia"/u);
  assert.match(textRun, /<w:sz\s+w:val="43"/u);
  await resize(1280, 920);
  await reopenSavedOffice(source, line);
  await expect(formatted);
  await shot('docx-font-combo-reopened');
  record('paper-font-combo', source, { popup, scrolled, paperScrollBefore, before, withFont, formatted, native: textRun });
  passed('DOCX-UI-017-paper-font-combo-filter-keyboard-and-roundtrip');
}

export async function checkDocxPaperFontMacIme(context) {
  const { evaluate, call, mouseClick, resize, toggleMax, shot, until, saveDocument, reopenSavedOffice, project, desktopPid, passed, ui } = context;
  const { scenario, observe, clickGlyph, press, typing, status, text, expect, history, record } = driver(context);
  const helper = process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  assert.equal(process.platform, 'darwin');
  assert.ok(helper);
  const line = paragraph('03');
  const combo = ribbon + ' input[aria-label="字体"]';
  const search = '.word-font-combo-menu input[role=combobox]';
  const title = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  const getSelection = () => evaluate('getSelection().toString()');
  const focused = () => evaluate(`document.hasFocus() && document.activeElement === ${ui(search)}`);
  const events = () => evaluate('window.fontImeEvents');
  await resize(1400, 940);
  await scenario(stories);
  await toggleMax(false);
  await scenario(source);
  const original = await text(line);
  const baseline = await status();
  await clickGlyph(line, 'Break here: kee'.length, [1, 2]);
  assert.equal(await getSelection(), 'keep');
  await mouseClick(combo);
  await observe(search);
  await until(() => evaluate('CSS.highlights.has("word-paper-inactive")'), 'the focused toolbar input keeps the paper range highlighted');
  await evaluate(`(() => {
    const search = ${ui(search)};
    window.fontImeEvents = [];
    for (const type of ['compositionstart','compositionupdate','compositionend','keydown']) search.addEventListener(type, event =>
      fontImeEvents.push([type, event.isTrusted, event.data, event.key, event.isComposing]));
  })()`);
  await call('Page.bringToFront');
  await useMacInput(helper, desktopPid, async send => {
    await until(focused, 'macOS input starts inside the actual ribbon text field');
    await send('compose');
    await until(async () => (await events()).some(([type, trusted, data]) => type === 'compositionupdate' && trusted && data), 'the toolbar field receives real composition');
    await shot('docx-toolbar-font-native-ime');
    await send('cancel');
    await until(() => evaluate(`${ui(search)}?.value === '' && !${ui(search)}.hasAttribute('data-composing')`), 'keyboard Escape cancels the native marked text')
      .catch(async error => {
        console.error({ query: await evaluate(`${ui(search)}?.value`), focused: await focused(), events: await events() });
        throw error;
      });
    await until(focused, 'the native candidate returns focus to the toolbar field').catch(async error => {
      console.error({ active: await evaluate('document.activeElement?.outerHTML.slice(0, 300)'), events: await events() });
      throw error;
    });
    assert.equal(await evaluate(`${ui(search)}.value`), '');
    await send('compose');
    await send('confirm');
    await until(() => evaluate(`${ui(search)}.value === '中文'`), 'a native candidate goes to the toolbar search field');
    assert.equal((await status()).cursor, baseline.cursor);
    assert.equal(await text(line), original);
  });
  const handled = await events();
  await press('Escape', 'Escape', 27);
  await until(async () => await getSelection() === 'keep', 'closing the filter restores the exact logical paper target');
  assert.equal(await evaluate('CSS.highlights.has("word-paper-inactive")'), false);
  await mouseClick(combo);
  await observe(search);
  await mouseClick(title(stories));
  await until(() => evaluate(`document.querySelector('.tab[data-active=true] button.title').getAttribute('aria-label') === ${JSON.stringify(stories)}
    && !${ui(search)} && !CSS.highlights.has('word-paper-inactive')`), 'switching tabs clears the previous document’s popup and selection overlay')
    .catch(async error => {
      console.error(await evaluate(`({ active: document.querySelector('.tab[data-active=true] button.title')?.getAttribute('aria-label'),
        popup: Boolean(${ui(search)}), inactiveSelection: CSS.highlights.has('word-paper-inactive'), node: document.activeElement?.outerHTML.slice(0, 250) })`));
      throw error;
    });
  await mouseClick(title(source));
  await observe('.document-body[data-word-paper-editor]');
  await until(async () => await getSelection() === 'keep', 'the earlier paper selection returns with its document tab');
  await typing('retain');
  const written = original.replace('keep', 'retain');
  await expect(line, written);
  await history('撤销');
  await expect(line, original);
  await history('重做');
  await expect(line, written);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(xml, /<w:p\b[^>]*w14:paraId="00004603"[\s\S]*?retain/u);
  await reopenSavedOffice(source, line);
  await expect(line, written);
  await shot('docx-font-filter-preserved-paper-focus-reopened');
  record('paper-font-macos-ime', source, { original, written, events: handled });
  passed('DOCX-UI-005-toolbar-native-ime-and-paper-target-across-tabs');
}

export async function checkDocxPaperStyleGallery(context) {
  const [fixture] = paperStyleGalleryFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed,
    until, activeDocument, host } = context;
  const { scenario, clickGlyph, status, observe, press, typing, history: visitHistory, record } = driver(context);
  const file = join(project, fixture);
  const before = unzipSync(readFileSync(file));
  const prefix = ['Transfer entry', 'Unstyled dispatch'];
  const style = 'TransferNote';
  const selector = async prefix => paper + ' p[data-paragraph=' + JSON.stringify(await evaluate(`[...document.querySelectorAll('.document-body p[data-paragraph]')]
    .find(line => line.textContent.startsWith(${JSON.stringify(prefix)})).dataset.paragraph`)) + ']';
  const inspection = async () => {
    const preview = (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
    return prefix.map(text => preview.blocks.find(block => block.text?.startsWith(text))?.styleId ?? '');
  };
  const expected = values => until(async () => JSON.stringify(await inspection()) === JSON.stringify(values), 'the expected native paragraph styles are present');
  await resize(1550, 950);
  await scenario(fixture);
  const [first, last] = await Promise.all(prefix.map(selector));
  const originals = await inspection();
  assert.notEqual(originals[0], originals[1]);
  const from = await clickGlyph(first, 2);
  const to = await evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(last)}).querySelector('span').firstChild;
    const range = new Range();
    range.setStart(node, 5); range.collapse(true);
    const rect = range.getBoundingClientRect();
    return { x: rect.left + .1, y: rect.top + rect.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type:'mousePressed', ...from, button:'left', buttons:1, clickCount:1 });
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...to, button:'left', buttons:1 });
  await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...to, button:'left', clickCount:1 });
  const selected = await evaluate('getSelection().toString()');
  assert.match(selected, /Unsty/u);
  await mouseClick('[role=tab][aria-label="设计"]');
  const trigger = action('样式图库');
  const gallery = '.word-style-gallery[role="dialog"]';
  await mouseClick(trigger);
  await observe(gallery + ' .word-style-gallery-mixed');
  const baseline = (await status()).cursor;
  const visibleTiles = () => evaluate('document.querySelectorAll(".word-style-gallery [role=radio]").length');
  const visibleBefore = await visibleTiles();
  const more = gallery + ' button[aria-label="更多样式"]';
  await mouseClick(more);
  const visibleAfter = await visibleTiles();
  assert.ok(visibleAfter > visibleBefore);
  const tile = gallery + ' [data-word-paragraph-style=' + JSON.stringify(style) + ']';
  await evaluate(`document.querySelector(${JSON.stringify(tile)}).scrollIntoView({ block: 'nearest' })`);
  const tilePoint = await mousePoint(tile);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...tilePoint });
  await observe(last + ' .word-font-hover-preview');
  assert.equal((await status()).cursor, baseline);
  assert.deepEqual(await inspection(), originals);
  await shot('docx-paragraph-style-gallery-hover');
  await press('Escape','Escape',27);
  assert.equal(await evaluate('Boolean(document.querySelector(".word-style-gallery"))'), false);
  assert.equal(await evaluate('getSelection().toString()'), selected);
  await mouseClick(trigger);
  const search = gallery + ' input[aria-label="筛选段落样式"]';
  await observe(search);
  await typing('no-native-style-has-this-name');
  await until(async () => await visibleTiles() === 0, 'the gallery exposes an empty state for an unmatched style search');
  const modifier = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
    modifiers: modifier, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers: modifier });
  await typing('TransferNote');
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(search)}).value`), 'TransferNote');
  await until(async () => await visibleTiles() === 1, 'the gallery filters to the native style ID');
  await press('ArrowDown', 'ArrowDown', 40);
  await until(() => evaluate(`document.activeElement === document.querySelector(${JSON.stringify(tile)})`),
    'the physical ArrowDown key enters the filtered native style tile');
  await shot('docx-filtered-style-gallery-keyboard-focus');
  await press('Enter', 'Enter', 13);
  await expected([style, style]).catch(async error => {
    console.error('Style gallery after Enter', await inspection(), await status(), await evaluate(`({
      popup: Boolean(document.querySelector('.word-style-gallery')),
      active: document.activeElement?.outerHTML.slice(0, 300),
      selection: getSelection().toString(),
      notice: [...document.querySelectorAll('[role=alert]')].map(node => node.textContent),
    })`));
    throw error;
  });
  assert.equal((await status()).cursor, baseline + 1);
  await visitHistory('撤销');
  await expected(originals);
  await visitHistory('重做');
  await expected([style, style]);
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['word/styles.xml'], before['word/styles.xml']);
  assert.match(strFromU8(saved['word/document.xml']), /<w:pStyle w:val="TransferNote"\/>[\s\S]*?Unstyled dispatch/u);
  await reopenSavedOffice(fixture, last);
  await expected([style, style]);
  await shot('docx-paragraph-style-gallery-reopened');
  record('paper-style-gallery', fixture, { fixture, selected, visibleBefore, visibleAfter, originals, filtered: style, applied: await inspection() });
  passed('DOCX-UI-020-style-gallery-mixed-hover-and-roundtrip');
}

export async function checkDocxPaperTable(context) {
  const { evaluate, resize, mouseClick, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, text, expect, press, typing, cursor, status, record } = driver(context);
  await resize(1280, 920);
  await scenario(source);
  const line = paragraph('03');
  const before = await text(line);
  const offset = 'Break here: keep'.length;
  const point = await clickGlyph(line, offset);
  await evaluate(`(() => {
    window.docxPickerEvents = [];
    for (const type of ['pointerdown', 'pointerup', 'click', 'keydown']) document.addEventListener(type, event => {
      const button = event.target?.closest?.('button');
      docxPickerEvents.push([type, button?.getAttribute('aria-label'), event.key,
        document.querySelector('[role=tab][aria-selected=true]')?.getAttribute('aria-label'),
        Boolean(document.querySelector('.word-table-picker'))]);
    }, true);
  })()`);
  const picker = async () => {
    try { await observe('.word-table-picker [role=grid]') }
    catch (error) {
      console.error(await evaluate('window.docxPickerEvents'));
      await shot('docx-table-picker-unavailable');
      throw error;
    }
  };
  await mouseClick(ribbon + ' [role=tab][aria-label="插入"]');
  await mouseClick(action('表格'));
  const baseline = (await status()).cursor;
  await picker();
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".word-table-picker")'), 'Escape closes the table picker');
  assert.equal((await status()).cursor, baseline);
  await mouseClick(action('表格'));
  await picker();
  await press('ArrowRight', 'ArrowRight', 39);
  await press('ArrowRight', 'ArrowRight', 39);
  await press('ArrowDown', 'ArrowDown', 40);
  assert.equal(await text('.word-table-picker-size'), '2 行 × 3 列');
  await shot('docx-insert-table-grid');
  await press('Enter', 'Enter', 13);
  const first = paper + ' table[data-word-table] :is(td, th) p:first-child';
  try {
    await observe(first);
  } catch (error) {
    console.error(await evaluate(`({ focused: document.activeElement?.outerHTML.slice(0, 250),
      notice: document.querySelector('#notice')?.innerText, picker: Boolean(document.querySelector('.word-table-picker')),
      tables: document.querySelectorAll('.document-body table').length })`));
    await shot('docx-insert-table-failure');
    throw error;
  }
  const selected = await cursor();
  assert.ok(selected?.id);
  assert.equal(selected.offset, 0);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(first)}).dataset.paragraph`), selected.id);
  await typing('首格');
  const cell = paper + ' p[data-paragraph=' + JSON.stringify(selected.id) + ']';
  await expect(cell, '首格');
  await expect(line, before.slice(0, offset));
  await mouseClick(action('撤销'));
  await expect(cell, '');
  await mouseClick(action('撤销'));
  await expect(line, before);
  await mouseClick(action('重做'));
  await observe(first);
  await mouseClick(action('重做'));
  await expect(cell, '首格');
  await saveDocument();
  const doc = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  const table = doc.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/u)?.[0];
  assert.ok(table?.includes('首格'), 'the first cell value is written to the native table');
  assert.equal([...table.matchAll(/<w:tr(?=[\s>])/gu)].length, 2);
  assert.equal([...table.matchAll(/<w:gridCol(?=[\s>])/gu)].length, 3);
  assert.match(doc.slice(doc.indexOf(table) + table.length), /<w:b\/>\s*<w:color w:val="963551"\/>[\s\S]*? the bold witness/u);
  await reopenSavedOffice(source, 'table[data-word-table]');
  await expect(cell, '首格');
  await shot('docx-insert-table-reopened');
  record('paper-table', source, { fixture: source, point, offset, selected, rows: 2, columns: 3 });
  passed('DOCX-099-grid-insert-paper-focus');
}

export async function checkDocxPaperInspector(context) {
  const { call, evaluate, resize, hit, mouseClick, mousePoint, shot, saveDocument, reopenSavedOffice, toggleMax, project, passed, until, ui } = context;
  const { scenario, observe, clickGlyph, text, expect, press, typing, cursor, status, record } = driver(context);
  await resize(1280, 920);
  await scenario(source);
  const line = paragraph('03');
  const before = await text(line);
  const position = await clickGlyph(line, 'Break here: keep'.length);
  const original = await cursor();
  const baseline = (await status()).cursor;
  await mouseClick(ribbon + ' .office-file-menu');
  await hit('open DOCX properties', '[role=menuitem][aria-label="文档属性"]');
  const pane = '.office-properties:not([hidden])';
  const grip = '.word-properties-grip:not([hidden])';
  const field = pane + ' input[aria-label="段前间距"]';
  await observe(field);
  const width = () => evaluate(ui(pane) + '.getBoundingClientRect().width');
  const originalWidth = await width();
  const fold = pane + ' .word-properties-fold';
  await mouseClick(fold);
  await observe(fold + '[aria-expanded="false"]');
  assert.equal(await evaluate(ui(fold) + '.getAttribute("aria-controls")'), await evaluate(ui(pane + ' .office-side-content') + '.id'));
  const foldedWidth = await width();
  assert.ok(foldedWidth < originalWidth && await evaluate(ui(pane + ' .office-side-content') + '.hidden'));
  assert.equal((await cursor()).offset, original.offset);
  await shot('docx-properties-pane-folded');
  await mouseClick(fold);
  await observe(fold + '[aria-expanded="true"]');
  assert.equal(await width(), originalWidth);
  assert.equal((await cursor()).id, original.id);
  const start = await mousePoint(grip);
  const end = { x: start.x - 75, y: start.y };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, buttons: 1, button: 'left', clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, buttons: 1, button: 'left' });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
  const expanded = await until(async () => (await width()) >= originalWidth + 60 && width(), 'dragging the inspector divider widens it');
  assert.equal((await status()).cursor, baseline);
  assert.equal((await cursor()).offset, original.offset);
  const numberState = () => evaluate(`(() => {
    const control = ${ui(field)};
    const row = control.closest('.word-inspector-number');
    return { value: control.value, minimum: control.min, maximum: control.max,
      unit: row.querySelector('span.muted').textContent, invalid: control.getAttribute('aria-invalid') };
  })()`);
  const originalNumber = await numberState();
  assert.equal(originalNumber.minimum, '0');
  assert.equal(originalNumber.unit, 'pt');
  const fillField = async value => {
    await mouseClick(field);
    const modifiers = process.platform === 'darwin' ? 4 : 2;
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
      modifiers, commands: ['selectAll'] });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
    await typing(value);
  };
  for (const invalid of ['-1', String(Number(originalNumber.maximum) + 1)]) {
    await fillField(invalid);
    assert.equal((await numberState()).value, invalid);
    await press('Enter', 'Enter', 13);
    assert.equal((await numberState()).invalid, 'true');
    assert.equal((await status()).cursor, baseline);
    await press('Escape', 'Escape', 27);
    assert.deepEqual(await numberState(), originalNumber);
    assert.equal((await cursor()).id, original.id);
  }
  const plus = pane + ' button[aria-label="增大 段前间距"]';
  const spin = await mousePoint(plus);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...spin, buttons: 1, button: 'left', clickCount: 1 });
  const heldValue = await until(async () => {
    const shown = await numberState();
    return Number(shown.value) >= Number(originalNumber.value) + 1.5 && shown.value;
  }, 'holding the numeric increment button repeats without modifying native history');
  assert.equal((await status()).cursor, baseline);
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...spin, button: 'left', clickCount: 1 });
  await until(async () => (await status()).cursor === baseline + 1, 'releasing the stepper commits one native transaction');
  await shot('docx-properties-held-numeric-step');
  await mouseClick(action('撤销'));
  await until(async () => (await status()).cursor === baseline
    && (await numberState()).value === originalNumber.value, 'undo restores the exact numeric value after holding the stepper');
  await mouseClick(field);
  await press('ArrowUp', 'ArrowUp', 38);
  await press('Enter', 'Enter', 13);
  await until(async () => (await status()).cursor === baseline + 1, 'changing spacing commits the original paragraph');
  await until(async () => (await cursor())?.offset === original.offset, 'the caret returns to its paper position');
  assert.equal((await cursor()).id, original.id);
  await until(() => evaluate(ui(line) + '.style.marginTop === "0.5pt"'), 'the target paragraph adopts the spacing');
  await shot('docx-properties-paper-after-spacing');
  await mouseClick(pane + ' button[aria-label="关闭窗格"]');
  await until(async () => (await cursor())?.offset === original.offset
    && await evaluate('document.activeElement.matches(".document-body[data-word-paper-editor]")'), 'closing the inspector returns to the exact editing location');
  await typing('侧栏');
  const expected = before.slice(0, original.offset) + '侧栏' + before.slice(original.offset);
  await expect(line, expected);
  await mouseClick(action('撤销'));
  await expect(line, before);
  await mouseClick(action('撤销'));
  await until(() => evaluate(ui(line) + '.style.marginTop !== "0.5pt"'), 'undo restores paragraph spacing');
  await mouseClick(action('重做'));
  await until(() => evaluate(ui(line) + '.style.marginTop === "0.5pt"'), 'redo restores paragraph spacing');
  await mouseClick(action('重做'));
  await expect(line, expected);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(xml, /<w:p w14:paraId="00004603"><w:pPr>[\s\S]*?w:before="10"[\s\S]*?侧栏/u);
  await reopenSavedOffice(source, line);
  await expect(line, expected);
  assert.equal(await evaluate(ui(line) + '.style.marginTop'), '0.5pt');
  await shot('docx-properties-paper-reopened');
  record('paper-inspector', source, { fixture: source, position, original, originalWidth, expanded, originalNumber, heldValue,
    foldedWidth, spacing: '.5 pt', expected });
  const [, fixture] = paperInspectorFixtures;
  await toggleMax(false);
  await resize(1260, 620);
  await scenario(fixture);
  const picture = paper + ' [data-word-picture="2"]';
  const native = readFileSync(join(project, fixture));
  const point = await evaluate(`(() => {
    const node = ${ui(picture)};
    node.scrollIntoView({block: 'center'});
    const bounds = node.getBoundingClientRect();
    for (let x = bounds.left + 5; x < bounds.right - 5; x += 6) for (let y = bounds.top + 5; y < bounds.bottom - 5; y += 6) {
      const hit = document.elementFromPoint(x, y);
      if (hit?.closest(${JSON.stringify(picture)}) === node && !hit.closest('button')) return {x, y};
    }
  })()`);
  assert.ok(point);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, buttons: 1, button: 'left', clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
  if (!await evaluate('Boolean(' + ui(pane) + ')')) {
    await mouseClick(ribbon + ' .office-file-menu');
    await hit('open the active picture properties', '[role=menuitem][aria-label="文档属性"]');
  }
  await observe(pane + ' legend');
  const paneScroll = () => evaluate(`(() => {
    const aside = ${ui(pane)};
    return { top: aside.scrollTop, height: aside.clientHeight, available: aside.scrollHeight, title: aside.querySelector('.office-side-title').innerText,
      group: aside.querySelector('legend').textContent, paper: document.querySelector('.document-body').scrollTop,
      target: ${ui(picture)}.hasAttribute('data-selected') };
  })()`);
  const beforeScroll = await paneScroll();
  assert.match(beforeScroll.title, /属性/u);
  assert.equal(beforeScroll.group, '图片位置和尺寸');
  assert.ok(beforeScroll.available > beforeScroll.height && beforeScroll.target);
  const bounds = await evaluate(ui(pane) + '.getBoundingClientRect().toJSON()');
  const wheel = { type: 'mouseWheel', x: bounds.left + bounds.width / 2, y: bounds.top + 65, deltaX: 0, deltaY: 721 };
  await call('Input.dispatchMouseEvent', wheel);
  const afterScroll = await until(async () => {
    const details = await paneScroll();
    return details.top > beforeScroll.top && details;
  }, 'the picture property pane scrolls independently in the short window');
  await call('Input.dispatchMouseEvent', wheel);
  assert.equal((await paneScroll()).paper, beforeScroll.paper);
  assert.equal(afterScroll.title, beforeScroll.title);
  assert.ok(afterScroll.target);
  assert.deepEqual(readFileSync(join(project, fixture)), native);
  await shot('docx-properties-independent-short-window-scroll');
  record('paper-inspector-scroll', undefined, { fixture, beforeScroll, afterScroll });
  passed('DOCX-UI-005-properties-return-to-caret', 'DOCX-UI-018-numeric-limits-units-repeat-and-history', 'DOCX-UI-024-edit-fold-and-scroll-from-properties');
}

export async function checkDocxPaperTableMore(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, typing, expect, cursor, status, record } = driver(context);
  const table = paper + ' table[data-word-table]';
  const launch = async () => {
    await mouseClick(action('表格'));
    await observe('.word-table-picker [role=grid]');
  };
  await resize(1520, 960);
  await scenario(source);
  await clickGlyph(paragraph('03'), 12);
  const before = await status();
  await mouseClick(ribbon + ' [role=tab][aria-label="插入"]');
  await launch();
  const option = '.word-table-picker [aria-label="2 行 × 4 列"]';
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await mousePoint(option) });
  await until(() => evaluate('document.querySelectorAll(".word-table-picker [data-preview]").length === 8'), 'the pointer previews a 2 × 4 table');
  await mouseClick(option);
  await observe(table);
  await until(async () => (await status()).cursor === before.cursor + 1, 'mouse confirmation inserts the table');
  await mouseClick(action('撤销'));
  await until(async () => (await status()).cursor === before.cursor, 'undo the pointer-selected table');
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(table)})`), 'the pointer-selected table disappears from the paper');
  await mouseClick(action('重做'));
  await observe(table);
  await mouseClick(action('撤销'));
  await until(async () => (await status()).cursor === before.cursor, 'return to the original paper before using custom dimensions');
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(table)})`), 'the original paper is rendered before selecting a new insertion point');
  await clickGlyph(paragraph('03'), 12);
  await launch();
  const more = '.word-table-picker button[aria-label="更多行列"]';
  try { await mouseClick(more) }
  catch (error) {
    console.error(await evaluate(`(() => {
      const button = document.querySelector(${JSON.stringify(more)});
      const rect = button.getBoundingClientRect();
      return { rect: rect.toJSON(), panel: button.closest('.word-table-picker').getBoundingClientRect().toJSON(),
        target: document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2)?.outerHTML.slice(0, 260),
        visible: getComputedStyle(button).visibility, cursor: getComputedStyle(button).pointerEvents };
    })()`));
    await shot('docx-table-custom-trigger-hit-diagnostic');
    throw error;
  }
  const form = '.word-table-dimensions';
  const rows = form + ' input[aria-label="行数"]';
  const columns = form + ' input[aria-label="列数"]';
  await observe(rows);
  await mouseClick(rows);
  for (let index = 0; index < 6; index++) await press('ArrowUp', 'ArrowUp', 38);
  await mouseClick(columns);
  await press('ArrowDown', 'ArrowDown', 40);
  assert.deepEqual(await evaluate(`[${JSON.stringify(rows)}, ${JSON.stringify(columns)}]
    .map(selector => document.querySelector(selector).valueAsNumber)`), [9, 2]);
  await mouseClick(form + ' button[type=submit]');
  await observe(table);
  const selected = await until(async () => {
    const point = await cursor();
    return point?.offset === 0 && point;
  }, 'the form returns focus to the first cell of the inserted table').catch(async error => {
    console.error(await evaluate(`({ focused: document.activeElement?.outerHTML.slice(0, 270),
      selection: getSelection().toString(),
      firstCell: document.querySelector('.office-page table[data-word-table] p')?.outerHTML.slice(0, 280),
      form: document.querySelector('.word-table-dimensions')?.textContent, notice: document.querySelector('#notice')?.innerText })`));
    throw error;
  });
  const first = table + ' p[data-paragraph=' + JSON.stringify(selected.id) + ']';
  await typing('九行表');
  await expect(first, '九行表');
  await mouseClick(action('撤销'));
  await expect(first, '');
  await mouseClick(action('撤销'));
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(table)})`), 'undo removes custom table dimensions');
  await mouseClick(action('重做'));
  await observe(first);
  await mouseClick(action('重做'));
  await expect(first, '九行表');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  const native = xml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/u)?.[0];
  assert.equal([...native.matchAll(/<w:tr(?=\s|>)/gu)].length, 9);
  assert.equal([...native.matchAll(/<w:gridCol(?=\s|>)/gu)].length, 2);
  assert.match(native, /九行表/u);
  await reopenSavedOffice(source, first);
  await expect(first, '九行表');
  await shot('docx-custom-table-reopened');
  record('paper-custom-table', source, { fixture: source, selected, rows: 9, columns: 2 });
  passed('DOCX-099-mouse-grid-and-custom-dimensions');
}

export async function checkDocxPaperTableMoveScope(context) {
  const [repeated, sections] = paperTableMoveScopeFixtures;
  const { evaluate, call, resize, mousePoint, mouseClick, until, toggleMax, shot, project, passed, ui } = context;
  const { scenario, status, observe, record } = driver(context);
  const handle = '.word-table-handles:not([hidden]) [data-word-table-handle="move"]:not([hidden])';
  const ghost = '.word-table-drag-preview';
  const candidate = 'table[data-word-table]';
  const paperRoot = '.document-body';
  const event = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const frame = async label => paper + ' table[data-word-table=' + JSON.stringify(await evaluate(`[...document.querySelectorAll(${JSON.stringify(candidate)})]
    .find(table => table.textContent.includes(${JSON.stringify(label)})).dataset.wordTable`)) + ']';
  const go = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    const viewport = ${ui(paperRoot)};
    viewport.scrollTop += node.getBoundingClientRect().top - (viewport.getBoundingClientRect().top + viewport.clientHeight * .22);
  })()`);
  const perch = async selector => {
    await go(selector);
    const point = await evaluate(`(() => {
      const box = ${ui(selector)}.getBoundingClientRect();
      return { x: box.left + 34, y: box.top + 17 };
    })()`);
    await event('mouseMoved', point, 0);
    await observe(handle);
    return until(() => mousePoint(handle).catch(() => undefined), 'the visible fragment exposes its left upper table move handle');
  };
  const saved = name => readFileSync(join(project, name));
  const original = paperTableMoveScopeFixtures.map(saved);
  await resize(1536, 960);
  await scenario(repeated);
  const across = await frame('NB-001');
  const first = await perch(across);
  const continuation = across + ':has([data-word-repeated-header])';
  const next = await perch(continuation);
  const page = await evaluate(`${ui(continuation)}.closest('[data-document-page]').dataset.documentPage`);
  assert.ok(Number(page) > 1);
  const initial = await status();
  await mouseClick(handle);
  const picked = await until(() => evaluate(`(() => {
    const ids = new Set(), selected = new Set();
    for (const table of document.querySelectorAll(${JSON.stringify(across)})) {
      for (const cell of table.querySelectorAll('[data-word-cell]')) {
        ids.add(cell.dataset.wordCell);
        if (cell.hasAttribute('data-word-cell-selected')) selected.add(cell.dataset.wordCell);
      }
    }
    return ids.size === selected.size && selected.size;
  })()`), 'the continuation handle selects the entire logical table only once');
  assert.ok(picked > 350);
  assert.equal((await status()).cursor, initial.cursor);
  await shot('docx-table-move-handle-on-continuation');
  assert.deepEqual(saved(repeated), original[0]);
  record('paper-table-move-visible-fragments', undefined, { repeated, first, next, page, picked });

  await toggleMax(false);
  await scenario(sections);
  const table = await frame('NB-001');
  const paragraphBy = async label => paper + ' p[data-paragraph=' + JSON.stringify(await evaluate(`Array.from(document.querySelectorAll('.document-body p[data-paragraph]'))
    .find(node => node.textContent === ${JSON.stringify(label)}).dataset.paragraph`)) + ']';
  const same = await paragraphBy('横向设备台账');
  const elsewhere = await paragraphBy('混合纸张与分节');
  const domains = await evaluate(`[${ui(table)}, ${ui(same)}, ${ui(elsewhere)}].map(node => node.closest('[data-word-section]').dataset.wordSection)`);
  assert.equal(domains[0], domains[1]);
  assert.notEqual(domains[0], domains[2]);
  const before = await status();
  const at = await perch(table);
  await event('mousePressed', at, 1);
  await go(same);
  const valid = await mousePoint(same);
  await event('mouseMoved', valid, 1);
  await observe(same + '[data-word-table-drop]');
  await go(elsewhere);
  const rejected = await mousePoint(elsewhere);
  await event('mouseMoved', rejected, 1);
  await observe(ghost + '[data-invalid]');
  await until(() => evaluate('!document.querySelector("[data-word-table-drop]")'), 'crossing to another section drops the stale insertion marker');
  await shot('docx-table-move-rejected-in-separate-section');
  await event('mouseReleased', rejected, 0);
  await until(() => evaluate(`!${ui(ghost)}`), 'release on the prohibited target clears the ghost');
  assert.equal((await status()).cursor, before.cursor);
  assert.deepEqual(saved(sections), original[1]);
  record('paper-table-move-section-limit', undefined, { sections, domains, at, valid, rejected });
  passed('DOCX-049-table-handle-on-continuation-and-cross-section-rejection', 'DOCX-071-table-drop-scope-preview');
}

export async function checkDocxPaperFloatingTableMove(context) {
  const [fixture] = paperFloatingTableMoveFixtures;
  const { call, evaluate, mousePoint, resize, saveDocument, reopenSavedOffice, shot, until, project, ui, passed } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const table = paper + ' table[data-word-floating-table]';
  const handle = '.word-table-handles:not([hidden]) [data-word-table-handle="move"]:not([hidden])';
  const ghost = '.word-table-drag-preview';
  const layout = selector => evaluate(`(() => {
    const sheet = ${ui(table)}.closest('.office-page');
    const page = sheet.getBoundingClientRect();
    const rect = ${ui(selector)}.getBoundingClientRect();
    const scale = sheet.offsetWidth * .75 / page.width;
    return { x: (rect.left - page.left) * scale, y: (rect.top - page.top) * scale, w: rect.width * scale, h: rect.height * scale,
      page: sheet.dataset.documentPage, anchor: ${ui(table)}.dataset.wordFloatingAnchor, wrap: ${ui(table)}.dataset.wordWrap };
  })()`);
  const match = async expected => until(async () => {
    const actual = await layout(table);
    return ['x', 'y', 'w', 'h'].every(key => Math.abs(actual[key] - expected[key]) <= .8) && actual;
  }, 'the rendered native table settles at its preview position').catch(async error => {
    console.error({ actual: await layout(table), expected });
    throw error;
  });
  const mouse = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const move = async () => {
    const inner = table + ' td:has(p[data-paragraph]) p[data-paragraph]';
    await evaluate(`${ui(inner)}.scrollIntoView({block:'center', inline:'nearest'})`);
    await mouse('mouseMoved', await mousePoint(inner), 0);
    const from = await until(() => mousePoint(handle).catch(() => undefined), 'the floating table grip is reachable');
    await mouse('mousePressed', from, 1);
    const to = { x: from.x + 38, y: from.y + 34 };
    await mouse('mouseMoved', to, 1);
    await observe(ghost + '[data-word-floating-table-drop]:not([data-invalid])');
    assert.equal(await evaluate(`getComputedStyle(${ui(ghost + ' .word-table-float-anchor')}).display`), 'block');
    return { to, proposal: await layout(ghost) };
  };
  const wordPart = () => strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const attributes = xml => Object.fromEntries([...xml.match(/<w:tblpPr\b[^>]*>/u)?.[0].matchAll(/w:([a-zA-Z]+)="([^"]*)"/gu)].map(([,key, value]) => [key, value]));
  await resize(1480, 960);
  await scenario(fixture);
  await observe(table);
  const original = await layout(table);
  const originalAttributes = attributes(wordPart());
  const baseline = (await status()).cursor;
  const cancelled = await move();
  assert.ok(cancelled.proposal.x > original.x && cancelled.proposal.y > original.y);
  await press('Escape', 'Escape', 27);
  await mouse('mouseReleased', cancelled.to, 0);
  assert.equal((await status()).cursor, baseline);
  await match(original);
  const { to, proposal } = await move();
  await shot('docx-floating-table-drag-anchor');
  await mouse('mouseReleased', to, 0);
  const saved = await match(proposal);
  assert.equal(saved.wrap, 'square');
  assert.deepEqual([saved.page, saved.anchor], [original.page, original.anchor]);
  await observe(table + ' td[data-word-cell-selected]');
  await until(async () => (await status()).cursor === baseline + 1, 'the floating placement creates one native transaction');
  await history('撤销');
  await match(original);
  await history('重做');
  await match(proposal);
  await saveDocument();
  const native = attributes(wordPart());
  for (const name of ['leftFromText', 'rightFromText', 'topFromText', 'bottomFromText']) assert.equal(native[name], originalAttributes[name]);
  assert.equal(native.horzAnchor, 'page');
  assert.equal(native.vertAnchor, 'page');
  assert.ok(Math.abs(Number(native.tblpX) / 20 - proposal.x) < .8);
  assert.ok(Math.abs(Number(native.tblpY) / 20 - proposal.y) < .8);
  await reopenSavedOffice(fixture, table);
  const reopened = await match(proposal);
  await evaluate(`${ui(table)}.scrollIntoView({block:'center', inline:'nearest'})`);
  await shot('docx-floating-table-moved-reopened');
  record('paper-floating-table-move', fixture, { fixture, original, proposal, saved, reopened, originalAttributes, native });
  passed('DOCX-071-floating-table-anchor-wrap-history-and-reopen');
}

export async function checkDocxPaperTableMinimum(context) {
  const [fixture] = paperTableHandleFixtures;
  const { evaluate, call, resize, mousePoint, until, shot, saveDocument, reopenSavedOffice, project, passed, host, activeDocument, ui } = context;
  const { scenario, observe, press, clickGlyph, cursor, history, status, record } = driver(context);
  await resize(1520, 960);
  await scenario(fixture);
  const tableId = await evaluate(`[...document.querySelectorAll('table[data-word-table]')].find(table => table.textContent.includes('Primary seal check')).dataset.wordTable`);
  const table = paper + ' table[data-word-table=' + JSON.stringify(tableId) + ']';
  const line = table + ' tr:last-of-type td:last-child p[data-paragraph]';
  const handle = '.word-table-handles:not([hidden]) [data-word-table-handle="resize"]:not([hidden])';
  const preview = '.word-table-drag-preview';
  const model = async () => {
    const target = (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.blocks.find(block => block.id === tableId);
    return { widths: target.columnWidths, heights: target.rows.map(row => [row.height, row.heightRule]), rows: target.rows.length };
  };
  const box = selector => evaluate(`(() => {
    const node = ${ui(selector)};
    const rect = node.getBoundingClientRect();
    const page = ${ui(table)}.closest('.office-page');
    const scale = page.offsetWidth / page.getBoundingClientRect().width;
    return { w: rect.width * scale, h: rect.height * scale, hint: node.querySelector('.word-table-resize-value')?.textContent };
  })()`);
  const near = (a, b) => Math.abs(a.w - b.w) <= 1 && Math.abs(a.h - b.h) <= 1;
  const match = expected => until(async () => near(await box(table), expected), 'native rendering matches the whole-table preview')
    .catch(async error => { console.error({ actual: await box(table), expected, model: await model() }); throw error });
  const locate = async () => {
    await evaluate(`${ui(table)}.scrollIntoView({ block: 'center' })`);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await mousePoint(line) });
    await observe(handle);
    return mousePoint(handle);
  };
  const gesture = async (dx, dy, cancel) => {
    const from = await locate();
    const to = { x: from.x + dx, y: from.y + dy };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, button: 'left', buttons: 1 });
    await observe(preview + '[data-word-table-resize-limit]');
    const proposed = await box(preview);
    assert.match(proposed.hint, /已达限值/u);
    if (cancel) await press('Escape', 'Escape', 27);
    else await shot('docx-table-overall-resize-content-floor');
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
    return { from, to, proposed };
  };
  const start = await box(table);
  const original = await model();
  const baseline = await status();
  const caret = await clickGlyph(line, 2).then(cursor);
  assert.equal(caret.offset, 2);
  assert.equal((await status()).cursor, baseline.cursor);
  const cancelled = await gesture(-340, -155, true);
  await match(start);
  assert.deepEqual(await model(), original);
  const offered = await gesture(-30, -150, false);
  await until(async () => (await status()).cursor === baseline.cursor + 1, 'one native resize commits at the content floor');
  await match(offered.proposed);
  const changed = await model();
  assert.equal(changed.rows, original.rows);
  assert.deepEqual(changed.heights.map(([,rule]) => rule), original.heights.map(([,rule]) => rule));
  assert.ok(offered.proposed.w < start.w - 20);
  assert.ok(offered.proposed.h > start.h - 150 + 15);
  await history('撤销');
  await match(start);
  assert.deepEqual(await model(), original);
  await history('重做');
  await match(offered.proposed);
  assert.deepEqual(await model(), changed);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  for (const [height] of changed.heights) assert.match(xml, new RegExp(`<w:trHeight w:val="${Math.round(height * 20)}" w:hRule="exact"`, 'u'));
  await reopenSavedOffice(fixture, table);
  await match(offered.proposed);
  assert.deepEqual(await model(), changed);
  await shot('docx-table-overall-floor-reopened');
  record('paper-table-overall-minimum', fixture, { caret, start, original, cancelled, offered, changed });
  passed('DOCX-050-whole-table-shrink-content-limit-and-native-roundtrip');
}

export async function checkDocxPaperTableHandles(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, project, saveDocument, reopenSavedOffice, passed, until } = context;
  const { scenario, observe, clickGlyph, cursor, status, press, record } = driver(context);
  const move = '.word-table-handles:not([hidden]) [data-word-table-handle="move"]:not([hidden])';
  const resizeGrip = '.word-table-handles:not([hidden]) [data-word-table-handle="resize"]:not([hidden])';
  const rowBand = '.word-table-handles:not([hidden]) .word-table-row-band:not([hidden])';
  const columnBand = '.word-table-handles:not([hidden]) .word-table-column-band:not([hidden])';
  const preview = '.word-table-drag-preview';
  await resize(1520, 960);
  await scenario(tableIme);
  const id = await evaluate(`[...document.querySelectorAll('.document-body table[data-word-table]')]
    .find(node => node.innerText.includes('Primary seal check')).dataset.wordTable`);
  const table = paper + ' table[data-word-table=' + JSON.stringify(id) + ']';
  const target = (row, column) => table + ' tr:nth-of-type(' + row + ') :is(td,th):nth-child(' + column + ')';
  const point = (selector, horizontal, vertical) => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(selector)});
    const r = node.getBoundingClientRect();
    return { x: r.left + (${horizontal ?? 'r.width / 2'}), y: r.top + (${vertical ?? 'r.height / 2'}) };
  })()`);
  const mouse = (type, at, buttons) => call('Input.dispatchMouseEvent', {
    type, ...at, button: 'left', ...(type === 'mouseMoved' ? { buttons } : { clickCount: 1, buttons }),
  });
  const clickAt = async at => {
    await mouse('mousePressed', at, 1);
    await mouse('mouseReleased', at, 0);
  };
  const hover = async () => {
    await evaluate(`document.querySelector(${JSON.stringify(table)}).scrollIntoView({ block: 'center' })`);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await point(target(2, 2)) });
    await observe(move);
  };
  const activeCell = () => evaluate(`getSelection().focusNode?.parentElement?.closest('[data-word-cell]')?.dataset.wordCell`);
  const cellId = selector => evaluate(`document.querySelector(${JSON.stringify(selector)}).dataset.wordCell`);
  const selection = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(table + ' [data-word-cell-selected]')})]
    .map(node => node.dataset.wordCell)`);
  const expectCount = count => until(async () => (await selection()).length === count, 'select ' + count + ' native table cells');
  await hover();
  const start = target(1, 1);
  await clickGlyph(start + ' p[data-paragraph]', 2);
  assert.equal(await activeCell(), await cellId(start));
  await press('Tab', 'Tab', 9);
  assert.equal(await activeCell(), await cellId(target(1, 2)));
  await press('Tab', 'Tab', 9, 8);
  assert.equal(await activeCell(), await cellId(start));
  assert.equal((await cursor()).offset, 0);
  await hover();

  const cellEdge = await point(target(2, 1), 7);
  await clickAt(cellEdge);
  await expectCount(1);
  assert.deepEqual(await selection(), [await cellId(target(2, 1))]);
  const across = await point(target(3, 2));
  await mouse('mousePressed', cellEdge, 1);
  await mouse('mouseMoved', across, 1);
  await expectCount(4);
  await mouse('mouseReleased', across, 0);
  const rectangle = await selection();
  const row = { x: (await mousePoint(rowBand)).x, y: (await point(target(2, 1))).y };
  await clickAt(row);
  await expectCount(4);
  const selectedRow = await selection();
  assert.ok(selectedRow.includes(await cellId(target(2, 4))));
  const column = { x: (await point(target(1, 3))).x, y: (await mousePoint(columnBand)).y };
  await clickAt(column);
  await expectCount(4);
  const selectedColumn = await selection();
  assert.ok(selectedColumn.includes(await cellId(target(4, 3))));
  await mouseClick(move);
  await expectCount(16);
  await shot('docx-table-grid-and-handles');
  record('paper-table-hotspots', undefined, { fixture: tableIme, rectangle, selectedRow, selectedColumn });
  passed('DOCX-051-055-table-keyboard-grips-and-selection');

  const bounds = () => evaluate(`(() => {
    const r = document.querySelector(${JSON.stringify(table)}).getBoundingClientRect();
    return { width: r.width, height: r.height };
  })()`);
  const before = await bounds();
  const baseline = (await status()).cursor;
  await observe(resizeGrip);
  const grip = await mousePoint(resizeGrip);
  const from = { x: grip.x + 34, y: grip.y + 22 };
  await mouse('mousePressed', grip, 1);
  await mouse('mouseMoved', from, 1);
  const label = await until(() => evaluate('document.querySelector(".word-table-drag-preview .word-table-resize-value")?.innerText'),
    'the whole-table resize preview includes its measured size');
  assert.match(label, /[0-9] × [0-9.]+ pt$/u);
  await press('Escape', 'Escape', 27);
  await mouse('mouseReleased', from, 0);
  assert.deepEqual(await bounds(), before);
  assert.equal((await status()).cursor, baseline);
  await mouse('mousePressed', grip, 1);
  await mouse('mouseMoved', from, 1);
  await observe(preview);
  await mouse('mouseReleased', from, 0);
  const changed = await until(async () => {
    const size = await bounds();
    return size.width > before.width + 12 && size.height > before.height + 4 && size;
  }, 'moving the lower-right grip resizes the actual table');
  assert.equal((await status()).cursor, baseline + 1);
  await mouseClick(action('撤销'));
  await until(async () => Math.abs((await bounds()).width - before.width) <= 1, 'undo returns the original table width');
  await mouseClick(action('重做'));
  await until(async () => Math.abs((await bounds()).width - changed.width) <= 1, 'redo returns the resized table width');
  await saveDocument();
  await reopenSavedOffice(tableIme, table);
  assert.ok(Math.abs((await bounds()).width - changed.width) <= 1);
  await shot('docx-resized-table-reopened');
  record('paper-table-resize', tableIme, { fixture: tableIme, before, changed, label, grip });
  passed('DOCX-050-table-resize-roundtrip');

  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await hover();
  const loc = await evaluate(`(() => {
    const all = Array.from(document.querySelectorAll('.document-body p[data-word-paper-text]'));
    const after = all.find(node => node.textContent.startsWith('Maintenance schedule'));
    const before = all.find(node => node.textContent.startsWith('The grid records task priority'));
    return [after.dataset.paragraph, before.dataset.paragraph];
  })()`);
  const anchor = paper + ' p[data-paragraph=' + JSON.stringify(loc[0]) + ']';
  const neighbor = paper + ' p[data-paragraph=' + JSON.stringify(loc[1]) + ']';
  const follows = () => evaluate(`Boolean(document.querySelector(${JSON.stringify(table)}).compareDocumentPosition(
    document.querySelector(${JSON.stringify(neighbor)})) & Node.DOCUMENT_POSITION_FOLLOWING)`);
  await evaluate(`document.querySelector(${JSON.stringify(anchor)}).scrollIntoView({ block: 'center' })`);
  const moveOrigin = await mousePoint(move);
  const destination = await point(anchor, 42);
  const beforeMove = (await status()).cursor;
  await evaluate(`(() => {
    window.docxTableEvents = [];
    for (const type of ['pointerdown','pointerup','lostpointercapture','pointercancel','blur']) window.addEventListener(type, event => {
      docxTableEvents.push({ type, node: event.target?.nodeName, handle: event.target?.dataset?.wordTableHandle,
        drop: document.querySelector('[data-word-table-drop]')?.textContent, pointer: event.pointerId });
    }, true);
  })()`);
  await mouse('mousePressed', moveOrigin, 1);
  await mouse('mouseMoved', destination, 1);
  await observe(anchor + '[data-word-table-drop]');
  await mouse('mouseReleased', destination, 0);
  try { await until(follows, 'the moved table precedes the formerly adjacent paragraph') }
  catch (error) {
    console.error({ at: (await status()).cursor, beforeMove, trace: await evaluate('window.docxTableEvents'),
      notice: await evaluate('document.querySelector("#notice")?.innerText') });
    throw error;
  }
  assert.equal((await status()).cursor, beforeMove + 1);
  await mouseClick(action('撤销'));
  await until(async () => !(await follows()), 'undo returns the table to its former document order');
  await mouseClick(action('重做'));
  await until(follows, 'redo moves the table to the visible target');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, tableIme)));
  const xml = strFromU8(archive['word/document.xml']);
  const anchorAt = xml.indexOf('Maintenance schedule');
  const neighborAt = xml.indexOf('The grid records task priority');
  const moved = xml.slice(anchorAt, neighborAt);
  assert.match(moved, /<w:tbl\b[\s\S]*?<w:trHeight\b[\s\S]*?Primary seal check/u);
  await reopenSavedOffice(tableIme, table);
  assert.equal(await follows(), true);
  assert.ok(Math.abs((await bounds()).width - changed.width) <= 1);
  await shot('docx-table-handles-reopened');
  record('paper-table-handles', tableIme, { fixture: tableIme, before, changed, rectangle, selectedRow, selectedColumn, label, loc });
  passed('DOCX-049-table-move-roundtrip');
}

export async function checkDocxPaperStoryDistances(context) {
  const { evaluate, call, mousePoint, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, press, status, record } = driver(context);
  const page = paper + '[data-document-page="1"]';
  const region = side => page + ' > ' + side + '.word-page-story';
  const grip = side => '.word-ruler-y:not([hidden]) [data-word-ruler-margin=' + JSON.stringify(side) + ']:not([hidden])';
  const distance = side => evaluate(`(() => {
    const story = document.querySelector(${JSON.stringify(region(side))});
    const sheet = story.closest('.office-page');
    const edge = story.nodeName === 'HEADER' ? 'top' : 'bottom';
    const ruler = document.querySelector(${JSON.stringify(grip(side))});
    const guide = document.querySelector('.word-margin-guide');
    return { offset: parseFloat(story.style[edge]), margin: parseFloat(sheet.style.getPropertyValue('--page-' + edge)),
      scale: sheet.getBoundingClientRect().width / sheet.offsetWidth, value: ruler?.getAttribute('aria-valuenow'),
      max: ruler?.getAttribute('aria-valuemax'), limited: guide?.hasAttribute('data-word-limit') ?? false, readout: guide?.textContent };
  })()`);
  const native = () => unzipSync(readFileSync(join(project, stories)));
  const move = async (side, delta, cancel = false) => {
    const from = await mousePoint(grip(side));
    const root = await evaluate(`document.querySelector('.document-body').getBoundingClientRect().toJSON()`);
    const target = { x: from.x, y: Math.max(root.top + 2, Math.min(root.bottom - 2, from.y + delta)) };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...target, button: 'left', buttons: 1 });
    await until(() => evaluate('Boolean(document.querySelector(".word-margin-guide"))'), 'preview the story distance on the native vertical ruler');
    const preview = await distance(side);
    if (cancel) await press('Escape','Escape',27);
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...target, button: 'left', clickCount: 1 });
    return preview;
  };
  const valueAt = (side, points) => until(async () => {
    const current = await distance(side);
    return Math.abs(current.offset - points) < .7 && current;
  }, 'the story distance is projected at the saved paper position');
  await resize(1536, 960);
  await scenario(stories);
  const archive = native();
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  const records = {};
  for (const side of ['header','footer']) {
    await clickGlyph(region(side) + ' p', 1, [1, 2]);
    await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(grip(side))}))`), `the ${side} distance is editable on the vertical ruler`);
    const original = await distance(side);
    const cursor = (await status()).cursor;
    const direction = side === 'header' ? 1 : -1;
    const cancelled = await move(side, direction * original.scale * 18, true);
    assert.ok(cancelled.offset > original.offset + 6);
    assert.equal((await distance(side)).offset, original.offset);
    assert.equal((await status()).cursor, cursor);
    const limited = await move(side, -direction * original.scale * 180, true);
    assert.equal(limited.value, '0');
    assert.equal(limited.limited, true);
    assert.equal(limited.readout, '0 pt · 已达限值');
    assert.equal((await distance(side)).offset, original.offset);
    assert.equal((await status()).cursor, cursor);
    const expected = original.offset + 54;
    const preview = await move(side, direction * original.scale * 54);
    assert.ok(Math.abs(preview.offset - expected) <= .7);
    const changed = await valueAt(side, expected);
    assert.ok(changed.margin > original.margin, 'the body flow follows the updated story reservation');
    assert.equal((await status()).cursor, cursor + 1);
    await mouseClick(action('撤销'));
    await valueAt(side, original.offset);
    await mouseClick(action('重做'));
    await valueAt(side, expected);
    await shot('docx-story-distance-' + side);
    await mouseClick(region(side) + ' button[aria-label="关闭页眉页脚编辑"]');
    records[side] = { original, preview, cancelled, limited, changed };
  }
  await saveDocument();
  const saved = native();
  for (const part of Object.keys(archive).filter(name => name !== 'word/document.xml')) assert.deepEqual(saved[part], archive[part]);
  const xml = strFromU8(saved['word/document.xml']);
  for (const [side, value] of Object.entries(records)) assert.match(xml, new RegExp(`w:${side}="${Math.round(value.changed.offset * 15)}"`, 'u'));
  await reopenSavedOffice(stories, region('footer'));
  for (const [side, value] of Object.entries(records)) await valueAt(side, value.changed.offset);
  await shot('docx-story-distances-reopened');
  record('paper-story-distances', stories, { fixture: stories, records });
  passed('DOCX-043-native-header-and-footer-distance-ruler');
}

export async function checkDocxPaperStory(context) {
  const { resize, mouseClick, mousePoint, shot, saveDocument, reopenSavedOffice, project, passed, evaluate, call, toggleMax, until } = context;
  const { scenario, observe, clickGlyph, text, expect, cursor, typing, status, record, press } = driver(context);
  await resize(1536, 960);
  await scenario(stories);
  const originalArchive = unzipSync(readFileSync(join(project, stories)));
  const header = paper + ':first-of-type header.word-page-story p';
  const body = paper + ':first-of-type p[data-word-paper-text]';
  await observe(header);
  await clickGlyph(body, 3);
  const bodyRange = await cursor();
  const before = (await text(header)).trimEnd();
  const location = await clickGlyph(header, 2, [1, 2]);
  await observe('header[data-word-story-active]');
  const target = await cursor();
  assert.equal(target?.offset, 2);
  const expected = before.slice(0, 2) + '页眉' + before.slice(2);
  const active = 'header[data-word-story-active] p:first-of-type';
  await typing('页眉');
  await expect(active, expected);
  const cursorAfter = (await status()).cursor;
  await mouseClick(action('撤销'));
  await expect(active, before);
  await mouseClick(action('重做'));
  await expect(active, expected);
  assert.equal((await status()).cursor, cursorAfter);
  const primary = process.platform === 'darwin' ? 4 : 2;
  const highlightedHeader = () => evaluate(`Array.from(document.querySelector(${JSON.stringify(active)}).querySelectorAll('span'))
    .some(run => run.textContent === '页眉' && getComputedStyle(run).fontWeight === '700')`);
  await press('ArrowLeft', 'ArrowLeft', 37, 8);
  await press('ArrowLeft', 'ArrowLeft', 37, 8);
  assert.equal(await evaluate('getSelection().toString()'), '页眉');
  await press('b', 'KeyB', 66, primary);
  await until(highlightedHeader, 'the selected text takes its authored formatting inside the header');
  await mouseClick(action('撤销'));
  await until(async () => !(await highlightedHeader()), 'undo restores the original header text format');
  await mouseClick(action('重做'));
  await until(highlightedHeader, 'redo restores the header format');
  await shot('docx-page-story-typing');
  await mouseClick('header[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]');
  assert.deepEqual(await cursor(), bodyRange);

  const footer = paper + ':first-of-type footer.word-page-story p';
  const footerBefore = await text(footer);
  const footerPoint = await clickGlyph(footer, 2, [1, 2]);
  const footerActive = 'footer[data-word-story-active] p:first-of-type';
  await observe(footerActive);
  assert.equal((await cursor()).offset, 2);
  await typing('页脚');
  const footerExpected = footerBefore.slice(0, 2) + '页脚' + footerBefore.slice(2);
  await expect(footerActive, footerExpected);
  await mouseClick(action('撤销'));
  await expect(footerActive, footerBefore);
  await mouseClick(action('重做'));
  await expect(footerActive, footerExpected);
  await shot('docx-page-footer-typing');
  const originalBody = paper + ' p[data-paragraph=' + JSON.stringify(bodyRange.id) + ']';
  await clickGlyph(originalBody, 4, [1, 2]);
  assert.equal(await evaluate('Boolean(document.querySelector("footer[data-word-story-active]"))'), false);
  assert.deepEqual(await cursor(), bodyRange);
  const inheritedFooter = paper + '[data-word-section="word:section:1"] footer.word-page-story p';
  const inheritedFragment = inheritedFooter + ':first-of-type';
  await observe(inheritedFragment);
  await clickGlyph(inheritedFragment, 4, [1, 2]);
  await observe(footerActive);
  await until(() => evaluate('document.querySelector("footer[data-word-story-active] .word-story-editor-label")?.textContent.includes("与上一节相同")'),
    'the active footer identifies its shared section story');
  await typing('承接');
  const shared = footerExpected.slice(0, 4) + '承接' + footerExpected.slice(4);
  await expect(footerActive, shared);
  await expect(footer, shared);
  await mouseClick(action('撤销'));
  await expect(footerActive, footerExpected);
  await mouseClick(action('重做'));
  await expect(footerActive, shared);
  await mouseClick('footer[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, stories)));
  const headerXml = Object.entries(archive).find(([name, bytes]) => /^word\/header\d+\.xml$/u.test(name) && strFromU8(bytes).includes('页眉'));
  assert.ok(headerXml);
  assert.match(strFromU8(headerXml[1]), /<w:b\/>[\s\S]*?页眉/u);
  const footerXml = Object.entries(archive).find(([name, bytes]) => /^word\/footer\d+\.xml$/u.test(name) && strFromU8(bytes).includes('页脚'));
  assert.ok(footerXml);
  assert.match(strFromU8(footerXml[1]), /<w:instrText\b[^>]*> NUMPAGES <\/w:instrText>/u);
  assert.match(strFromU8(footerXml[1]), /承接/u);
  const references = bytes => strFromU8(bytes).match(/<w:footerReference\b[^>]*>/gu);
  assert.deepEqual(references(archive['word/document.xml']), references(originalArchive['word/document.xml']));
  await reopenSavedOffice(stories, 'header.word-page-story');
  await expect(header, expected);
  await expect(footer, shared);
  await shot('docx-page-story-reopened');
  record('paper-story', stories, { fixture: stories, location, target, before, expected, bodyRange, footerBefore, footerExpected, footerPoint, shared });
  await toggleMax(false);

  await scenario(empty);
  const blankFooter = paper + ' footer[data-word-story="footer"][data-empty]';
  await observe(blankFooter);
  await evaluate(`document.querySelector(${JSON.stringify(blankFooter)}).scrollIntoView({ block: 'center' })`);
  const blankPoint = await mousePoint(blankFooter);
  for (const clickCount of [1, 2]) {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...blankPoint, button: 'left', clickCount, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...blankPoint, button: 'left', clickCount });
  }
  await observe(footerActive);
  assert.equal((await cursor()).offset, 0);
  await typing('空页脚');
  await expect(footerActive, '空页脚');
  await mouseClick(action('撤销'));
  await expect(footerActive, '');
  await mouseClick(action('重做'));
  await expect(footerActive, '空页脚');
  await mouseClick('footer[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]');
  await saveDocument();
  const emptySaved = unzipSync(readFileSync(join(project, empty)));
  assert.ok(Object.entries(emptySaved).some(([name, bytes]) => /^word\/footer\d+\.xml$/u.test(name) && strFromU8(bytes).includes('空页脚')));
  await reopenSavedOffice(empty, 'footer.word-page-story');
  await expect(footer, '空页脚');
  await shot('docx-empty-footer-reopened');
  record('paper-empty-footer', empty, { fixture: empty, blankPoint, text: '空页脚' });
  passed('DOCX-041-paper-header-and-footer-roundtrip', 'DOCX-042-inherited-footer-remains-linked');
}

export async function checkDocxPaperTableScroll(context) {
  const { call, evaluate, resize, shot, passed, until } = context;
  const { scenario, status, record } = driver(context);
  await resize(1480, 840);
  await scenario(repeatedTable);
  const original = await status();
  await evaluate('document.querySelector(".document-body table[data-word-table]").rows[1].cells[0].scrollIntoView({ block: "center" })');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const start = await evaluate(`(() => {
    const root = document.querySelector('.document-body');
    const table = root.querySelector('table[data-word-table]');
    const cell = table.rows[1].cells[0];
    const bounds = cell.getBoundingClientRect(), viewport = root.getBoundingClientRect();
    return { x: bounds.left + 7, y: bounds.top + bounds.height / 2,
      edge: viewport.bottom - 7, scroll: root.scrollTop, id: cell.dataset.wordCell };
  })()`);
  const selection = () => evaluate(`(() => {
    const root = document.querySelector('.document-body');
    const cells = Array.from(root.querySelectorAll('[data-word-cell-selected]'));
    const ids = Array.from(new Set(cells.map(cell => cell.dataset.wordCell)));
    const pages = Array.from(new Set(cells.map(cell => cell.closest('[data-document-page]').dataset.documentPage)));
    return { ids, pages, scroll: root.scrollTop };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', x: start.x, y: start.y, button: 'left', clickCount: 1, buttons: 1 });
  await until(async () => (await selection()).ids.includes(start.id), 'the drag starts from the intended physical cell band');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x, y: start.edge, button: 'left', buttons: 1 });
  const traversed = await until(async () => {
    const result = await selection();
    return result.scroll > start.scroll + 190 && result.pages.length > 1 && result;
  }, 'dragging near the view bottom scrolls into the next paper and retains the anchor cell');
  assert.ok(traversed.ids.includes(start.id));
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: start.x, y: start.edge, button: 'left', clickCount: 1 });
  const stopped = await selection();
  await evaluate(`new Promise(resolve => {
    function frame(left) { requestAnimationFrame(() => left > 1 ? frame(left - 1) : resolve(true)); }
    frame(6);
  })`);
  assert.equal((await selection()).scroll, stopped.scroll, 'mouse release stops the edge scrolling');
  assert.equal((await status()).cursor, original.cursor);
  await shot('docx-cross-page-table-selection');
  record('paper-table-edge-scroll', undefined, { fixture: repeatedTable, start, traversed, stopped });
  passed('DOCX-UI-011-table-edge-scroll-and-release', 'DOCX-055-cross-page-cell-range', 'DOCX-073-long-table-drag-scroll');
}

export async function checkDocxPaperNestedTable(context) {
  const [fixture] = paperNestedTableFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, press, status, record } = driver(context);
  const nested = paper + ' table[data-word-table] table[data-word-table]';
  const handle = '.word-table-handles:not([hidden]) [data-word-table-handle="move"]:not([hidden])';
  const native = () => unzipSync(readFileSync(join(project, fixture)));
  const types = () => evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(nested)});
    const cell = table.parentElement.closest('td');
    return { parent: cell.closest('table').dataset.wordTable, cell: cell.dataset.wordCell,
      order: [...cell.children].filter(node => node.matches('p,table')).map(node => [node.nodeName, node.textContent]),
      selected: [...document.querySelectorAll('[data-word-cell-selected]')].map(item => item.closest('table').dataset.wordTable) };
  })()`);
  const inspect = async selector => {
    const at = await mousePoint(selector);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...at });
    return until(() => mousePoint(handle).catch(() => undefined), 'the visible table receives its own move handle');
  };
  const pointer = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, buttons, button: 'left',
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  await resize(1540, 960);
  await scenario(fixture);
  await evaluate(`document.querySelector(${JSON.stringify(nested)}).scrollIntoView({ block: 'center' })`);
  const archive = native();
  const old = await types();
  assert.deepEqual(old.order.map(([name]) => name), ['P', 'TABLE', 'P']);
  const inner = await evaluate(`document.querySelector(${JSON.stringify(nested)}).dataset.wordTable`);
  const outer = paper + ' table[data-word-table=' + JSON.stringify(old.parent) + ']';
  const innerParagraph = nested + ' p[data-paragraph]';
  await clickGlyph(innerParagraph, 1);
  const nestedHandle = await inspect(innerParagraph);
  const nestedBox = await evaluate(`document.querySelector(${JSON.stringify(nested)}).getBoundingClientRect().toJSON()`);
  assert.ok(Math.abs(nestedHandle.x - nestedBox.left) <= 20);
  await mouseClick(handle);
  assert.ok((await types()).selected.every(id => id === inner));
  assert.ok((await types()).selected.length >= 2);
  await clickGlyph(innerParagraph, 1);
  await press('Escape', 'Escape', 27);
  assert.deepEqual((await types()).selected, [old.parent]);
  const outsideId = await evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(outer)});
    const nested = document.querySelector(${JSON.stringify(nested)});
    return [...table.querySelectorAll('p[data-paragraph]')]
      .find(paragraph => paragraph.closest('table') === table && !paragraph.closest('td,th')?.contains(nested)).dataset.paragraph;
  })()`);
  const outside = outer + ' p[data-paragraph=' + JSON.stringify(outsideId) + ']';
  const outerHandle = await inspect(outside);
  const outerBox = await evaluate(`document.querySelector(${JSON.stringify(outer)}).getBoundingClientRect().toJSON()`);
  assert.ok(Math.abs(outerHandle.x - outerBox.left) <= 20);
  const initial = (await status()).cursor;
  const move = await inspect(innerParagraph);
  const target = await evaluate(`(() => {
    const cell = document.querySelector(${JSON.stringify(nested)}).parentElement.closest('td');
    const before = [...cell.children].find(node => node.matches('p') && node.textContent.includes('Drain component'));
    const position = before.getBoundingClientRect();
    return { x: position.left + 10, y: position.top + position.height / 4 };
  })()`);
  await pointer('mousePressed', move, 1);
  await pointer('mouseMoved', target, 1);
  await until(() => evaluate('Boolean(document.querySelector("[data-word-table-drop=before]"))'), 'the nested move advertises a destination in its own cell');
  assert.equal((await status()).cursor, initial);
  await shot('docx-nested-table-drop-target');
  await pointer('mouseReleased', target, 0);
  const moved = await until(async () => {
    const current = await types();
    return current.order[0][0] === 'TABLE' && current;
  }, 'the inner table moves above the chosen paragraph');
  assert.equal(moved.parent, old.parent);
  assert.equal(moved.cell, old.cell);
  assert.deepEqual(moved.order, [old.order[1], old.order[0], old.order[2]]);
  await mouseClick(action('撤销'));
  await until(async () => (await types()).order[0][0] === 'P', 'undo returns the inner table to its authored position');
  await mouseClick(action('重做'));
  await until(async () => (await types()).order[0][0] === 'TABLE', 'redo returns the inner table to the new position');
  await saveDocument();
  const updated = native();
  for (const part of ['word/styles.xml','word/_rels/document.xml.rels']) assert.deepEqual(updated[part], archive[part]);
  const xml = strFromU8(updated['word/document.xml']);
  assert.match(xml, /Seal[\s\S]*?3 mm[\s\S]*?<\/w:tbl>\s*<w:p[^>]*>[\s\S]*?Drain component measurements/u);
  await reopenSavedOffice(fixture, nested);
  assert.deepEqual((await types()).order, moved.order);
  assert.equal((await types()).parent, old.parent);
  await shot('docx-nested-table-reopened');
  record('paper-nested-table', fixture, { fixture, old, inner, nestedHandle, outerHandle, moved, target });
  passed('DOCX-070-nested-table-priority-escape-and-native-move');
}

export async function checkDocxPaperTableInsertTargets(context) {
  const [fixture] = paperTableHandleFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, toggleMax,
    passed, until, activeDocument, host } = context;
  const { scenario, status, record } = driver(context);
  await resize(1550, 960);
  await scenario(fixture);
  const id = await evaluate(`[...document.querySelectorAll('.document-body table[data-word-table]')]
    .find(table => table.textContent.includes('Primary seal check')).dataset.wordTable`);
  const selector = paper + ' table[data-word-table=' + JSON.stringify(id) + ']';
  const top = () => evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(selector)});
    table.rows[0].scrollIntoView({block:'center', inline:'nearest'});
    const outline = table.getBoundingClientRect();
    const first = table.rows[0].getBoundingClientRect();
    const cell = table.rows[0].cells[0].getBoundingClientRect();
    return { inTable: { x: cell.left + cell.width / 2, y: first.top + first.height / 2 },
      row: { x: outline.left - 8, y: first.bottom - 1 }, column: { x: cell.right - 1, y: outline.top - 8 } };
  })()`);
  const count = async () => {
    const word = (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
    const table = word.blocks.find(block => block.id === id);
    return { rows: table.rows.length, columns: table.columnWidths.length };
  };
  const actual = async axis => {
    await top();
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    const points = await top();
    const move = point => call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
    await move(points.inTable);
    await move(points[axis]);
    const action = '[data-word-table-insert=' + JSON.stringify(axis) + ']:not([hidden])';
    const control = await until(() => mousePoint(action).catch(() => undefined), 'hovering the native table boundary shows the ' + axis + ' insert button');
    await move(control);
    assert.equal(await evaluate('Boolean(document.querySelector(".word-table-insert-guide:not([hidden])"))'), true);
    await shot('docx-table-boundary-insert-' + axis);
    await mouseClick(action);
    return { points, control };
  };
  const before = await count();
  const baseline = (await status()).cursor;
  const waitCount = (rows, columns, description) => until(async () => {
    const value = await count();
    return value.rows === rows && value.columns === columns;
  }, description);
  const row = await actual('row');
  await waitCount(before.rows + 1, before.columns, 'clicking the row button inserts exactly one native row');
  await until(() => evaluate('!document.querySelector(".word-table-insert-guide:not([hidden])")'), 'committing the row clears its preview');
  const column = await actual('column');
  await waitCount(before.rows + 1, before.columns + 1, 'clicking the column button inserts exactly one native column');
  assert.equal((await status()).cursor, baseline + 2);
  await mouseClick(action('撤销'));
  await waitCount(before.rows + 1, before.columns, 'undo restores the original grid width');
  await mouseClick(action('撤销'));
  await waitCount(before.rows, before.columns, 'undo restores the original row count');
  await mouseClick(action('重做'));
  await waitCount(before.rows + 1, before.columns, 'redo restores the inserted row');
  await mouseClick(action('重做'));
  await waitCount(before.rows + 1, before.columns + 1, 'redo restores the inserted column');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const native = xml.match(new RegExp('<w:tbl\\b[^>]*eink:id="' + id.split(':').at(-1) + '"[^>]*>[\\s\\S]*?<\\/w:tbl>', 'u'))?.[0];
  assert.ok(native);
  assert.equal([...native.matchAll(/<w:tr(?=[\s>])/gu)].length, before.rows + 1);
  assert.equal([...native.matchAll(/<w:gridCol(?=[\s>])/gu)].length, before.columns + 1);
  await reopenSavedOffice(fixture, selector);
  assert.deepEqual(await count(), { rows: before.rows + 1, columns: before.columns + 1 });
  await shot('docx-table-boundary-insert-reopened');
  const after = await count();
  await toggleMax(false);
  await scenario(repeatedTable);
  await evaluate('document.querySelector(".office-page table[data-word-table] tr:first-child").scrollIntoView({block:"center"})');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const illegal = await evaluate(`(() => {
    const table = document.querySelector('.office-page table[data-word-table]');
    const third = table.rows[0].cells[2].getBoundingClientRect();
    const spanning = [...table.rows[4].cells].some(cell => cell.colSpan === 2 && Number(cell.dataset.wordColumn) === 2);
    return { spanning, inside: { x: third.left + third.width / 2, y: third.top + third.height / 2 },
      forbidden: { x: third.right - 1, y: third.top - 8 } };
  })()`);
  assert.equal(illegal.spanning, true);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...illegal.inside });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...illegal.forbidden });
  assert.equal(await evaluate('Boolean(document.querySelector(\'[data-word-table-insert="column"]:not([hidden])\'))'), false);
  await shot('docx-table-boundary-merged-insert-disabled');
  record('paper-table-insert-targets', fixture, { fixture, id, before, row, column, after, merged: { fixture: repeatedTable, ...illegal } });
  passed('DOCX-062-row-and-column-plus-targets-roundtrip');
}

export async function checkDocxPaperTableBorderTool(context) {
  const [fixture] = paperTableHandleFixtures;
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, press, observe, status, record } = driver(context);
  await resize(1536, 960);
  await scenario(fixture);
  const id = await evaluate(`[...document.querySelectorAll('.office-page table[data-word-table]')]
    .find(table => table.textContent.includes('Primary seal check')).dataset.wordTable`);
  const table = paper + ' table[data-word-table=' + JSON.stringify(id) + ']';
  const layout = () => evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(table)});
    const upper = table.rows[1], lower = table.rows[2];
    const first = upper.cells[0].getBoundingClientRect(), second = upper.cells[1].getBoundingClientRect();
    const edge = rect => ({ x: rect.left + rect.width / 2, y: rect.bottom - 1 });
    const borders = [0, 1].map(column => [
      getComputedStyle(upper.cells[column]).borderBottomStyle, getComputedStyle(lower.cells[column]).borderTopStyle,
    ]);
    return { first: edge(first), second: edge(second), middle: { x: first.left + first.width / 2, y: first.top + first.height / 2 },
      borders, shape: [...table.rows].map(row => row.cells.length) };
  })()`);
  const mode = async (label, value) => {
    await clickGlyph(table + ' [data-word-cell] p[data-paragraph]', 1);
    await mouseClick('[role=tab][aria-label="表格工具"]');
    await mouseClick(action(label));
    await observe('.document-body[data-word-table-border-tool="' + value + '"]');
  };
  const mouse = (type, point, buttons = 0) => call('Input.dispatchMouseEvent', { type, ...point, button: buttons || type === 'mouseReleased' ? 'left' : 'none',
    buttons, ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const preview = count => until(() => evaluate(`document.querySelectorAll('.word-table-border-preview > span').length === ${count}`),
    'paint ' + count + ' provisional native table border segments');
  const changed = style => until(async () => {
    const value = await layout();
    return value.borders.every(pair => pair.every(edge => edge === style)) && value;
  }, 'paint both sides of the two authored cell edges in ' + style);
  const native = () => strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const original = await layout();
  const baseline = (await status()).cursor;
  await mode('绘制边框', 'draw');
  let at = await layout();
  await mouse('mouseMoved', at.middle);
  await preview(0);
  await mouse('mouseMoved', at.first);
  await preview(1);
  const cursor = await evaluate(`getComputedStyle(document.elementFromPoint(${at.first.x},${at.first.y})).cursor`);
  assert.match(cursor, /data:image\/svg/u);
  await mouse('mousePressed', at.first, 1);
  await mouse('mouseMoved', at.second, 1);
  await preview(2);
  await press('Escape', 'Escape', 27);
  await mouse('mouseReleased', at.second);
  await preview(0);
  assert.equal((await status()).cursor, baseline);
  assert.deepEqual((await layout()).borders, original.borders);
  await mode('绘制边框', 'draw');
  at = await layout();
  await mouse('mousePressed', at.first, 1);
  await mouse('mouseMoved', at.second, 1);
  await preview(2);
  await shot('docx-table-pen-edge-preview');
  await mouse('mouseReleased', at.second);
  await changed('solid');
  assert.equal((await status()).cursor, baseline + 1);
  await press('Escape', 'Escape', 27);
  await mouseClick(action('撤销'));
  await until(async () => JSON.stringify((await layout()).borders) === JSON.stringify(original.borders), 'undo restores the original native edge styles');
  await mouseClick(action('重做'));
  await changed('solid');
  await saveDocument();
  assert.match(native(), /<w:tcBorders>[\s\S]*?w:val="single"[^>]*w:color="405A73"/u);
  await reopenSavedOffice(fixture, table);
  await changed('solid');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await mode('擦除边框', 'erase');
  at = await layout();
  await mouse('mouseMoved', at.middle);
  await preview(0);
  assert.equal(await evaluate(`getComputedStyle(document.elementFromPoint(${at.middle.x},${at.middle.y})).cursor`), 'not-allowed');
  await mouse('mousePressed', at.first, 1);
  await mouse('mouseMoved', at.second, 1);
  await preview(2);
  await shot('docx-table-eraser-edge-preview');
  await mouse('mouseReleased', at.second);
  await changed('hidden');
  await press('Escape', 'Escape', 27);
  await mouseClick(action('撤销'));
  await changed('solid');
  await mouseClick(action('重做'));
  await changed('hidden');
  await saveDocument();
  assert.match(native(), /<w:tcBorders>[\s\S]*?w:val="nil"/u);
  await reopenSavedOffice(fixture, table);
  const erased = await changed('hidden');
  assert.deepEqual(erased.shape, original.shape);
  await shot('docx-table-eraser-reopened');
  record('paper-table-border-tools', fixture, { fixture, id, original, erased });
  passed('DOCX-064-draw-table-border-on-the-paper', 'DOCX-065-erase-multiple-edges-and-retain-table-grid');
}

export async function checkDocxPaperTableBorderPanel(context) {
  const [fixture] = paperTableHandleFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until, valueOf, ui,
    activeDocument, host } = context;
  const { scenario, clickGlyph, observe, press, status, history, record } = driver(context);
  await resize(1500, 958);
  await scenario(fixture);
  const id = await evaluate(`[...document.querySelectorAll('table[data-word-table]')]
    .find(table => table.textContent.includes('Qualified reading row')).dataset.wordTable`);
  const table = paper + ' table[data-word-table=' + JSON.stringify(id) + ']';
  const glyph = table + ' td p[data-paragraph]';
  const selection = '.word-table-selection-toolbar';
  const selected = table + ' [data-word-cell-selected]';
  const handle = '.word-table-handles:not([hidden]) [data-word-table-handle="move"]:not([hidden])';
  const panel = '.word-table-border-panel';
  const edge = value => panel + ' [data-word-table-border-side=' + JSON.stringify(value) + ']';
  const shown = async key => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.word.blocks.find(item => item.id === id).borders?.[key];
  const openQuick = async () => {
    const point = await clickGlyph(glyph, 1);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
    await observe(handle);
    await mouseClick(handle);
    await observe(selection + ' button[aria-label="表格样式"]');
    await observe(selection + ' button[aria-label="合并单元格"]');
    await mouseClick(selection + ' button[aria-label="表格边框"]');
    await observe(panel);
  };
  const picked = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(selected)})].map(cell => cell.dataset.wordCell)`);
  const setup = async () => {
    await valueOf(panel + ' select[aria-label="线型"]', 'dotted');
    await valueOf(panel + ' input[aria-label="线宽（pt）"]', '1.25');
    await valueOf(panel + ' input[aria-label="边框颜色"]', '#226688');
  };
  const preview = (name) => '.word-table-border-format-preview[data-word-table-border-preview=' + JSON.stringify(name) + ']';
  const hovered = async (name) => {
    const point = await until(() => mousePoint(edge(name)).catch(() => undefined), 'the animated border side receives pointer input').catch(async error => {
      console.error(await evaluate(`(() => {
        const node = ${ui(edge(name))};
        const rect = node.getBoundingClientRect();
        const hit = document.elementFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2);
        return { rect: rect.toJSON(), hit: hit?.outerHTML.slice(0, 220), panel: node.closest('.menu')?.getBoundingClientRect().toJSON(),
          button: node.outerHTML };
      })()`));
      await shot('docx-border-side-hit-diagnostic');
      throw error;
    });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
    await observe(preview(name) + ' span');
    return evaluate(`[...${ui(preview(name))}.children].map(node => node.style.cssText)`);
  };
  const baseline = (await status()).cursor;
  await openQuick();
  const cells = await picked();
  assert.ok(cells.length >= 4);
  const originalTop = await shown('top');
  const originalInside = await shown('insideVertical');
  assert.equal(await evaluate(ui(edge('top')) + '.getAttribute("aria-pressed")'),
    String(!!originalTop?.style && !['nil', 'none'].includes(originalTop.style)));
  await setup();
  const top = await hovered('top');
  assert.match(top.join(' '), /dotted rgb\(34, 102, 136\)/u);
  const hitSides = ['top'];
  for (const side of ['right', 'bottom', 'left', 'insideHorizontal', 'insideVertical']) {
    assert.match((await hovered(side)).join(' '), /dotted rgb\(34, 102, 136\)/u);
    hitSides.push(side);
  }
  await hovered('top');
  assert.deepEqual(await picked(), cells);
  assert.equal((await status()).cursor, baseline);
  await shot('docx-table-top-border-preview-with-selection');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!' + ui(preview('top'))), 'Escape discards the preview');
  assert.equal((await status()).cursor, baseline);
  await openQuick();
  await setup();
  await mouseClick(edge('top'));
  await until(async () => (await shown('top'))?.style === 'dotted', 'the top border alone is stored in the native table');
  assert.deepEqual(await picked(), cells);
  await openQuick();
  await setup();
  const inside = await hovered('insideVertical');
  assert.ok(inside.length > 0);
  assert.equal((await status()).cursor, baseline + 1);
  await mouseClick(edge('insideVertical'));
  await until(async () => (await shown('insideVertical'))?.style === 'dotted', 'the inside vertical border is stored independently');
  assert.deepEqual(await picked(), cells);
  await history('撤销');
  await until(async () => JSON.stringify(await shown('insideVertical')) === JSON.stringify(originalInside), 'undo restores only the previous inside border');
  assert.equal((await shown('top')).style, 'dotted');
  await history('重做');
  await until(async () => (await shown('insideVertical'))?.style === 'dotted', 'redo restores the inside edge');
  await openQuick();
  assert.equal(await evaluate(ui(edge('top')) + '.getAttribute("aria-pressed")'), 'true');
  await mouseClick(edge('top'));
  await until(async () => ['nil', 'none'].includes((await shown('top'))?.style), 'the active native top border can be switched off independently');
  await history('撤销');
  await until(async () => (await shown('top'))?.style === 'dotted', 'undo restores the disabled border');
  await history('重做');
  await until(async () => ['nil', 'none'].includes((await shown('top'))?.style), 'redo removes the same border');
  await history('撤销');
  await until(async () => (await shown('top'))?.style === 'dotted', 'preserve the customized top border in the saved sample');
  await saveDocument();
  const native = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const border = [...native.matchAll(/<w:tblBorders>[\s\S]*?<\/w:tblBorders>/gu)].map(match => match[0])
    .find(value => value.includes('226688'));
  assert.match(border, /<w:top w:val="dotted" w:sz="10" w:color="226688"/u);
  assert.match(border, /<w:insideV w:val="dotted" w:sz="10" w:color="226688"/u);
  await reopenSavedOffice(fixture, table);
  assert.equal((await shown('top')).size, 1.25);
  assert.equal((await shown('insideVertical')).color.toLowerCase(), '#226688');
  await shot('docx-table-border-panel-native-reopened');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await resize(1260, 695);
  await observe('.document-body[data-word-paper-editor]');
  const bands = '.word-table-handles:not([hidden])';
  const selectBand = async (axis, offset) => {
    await evaluate(`(() => {
      const first = ${ui(table)}.rows[0].cells[0];
      const viewport = first.closest('.document-body');
      viewport.scrollTop += first.getBoundingClientRect().top - viewport.getBoundingClientRect().top - ${offset};
    })()`);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    const corner = await evaluate(`(() => {
      const first = ${ui(table)}.rows[0].cells[0];
      const rect = first.getBoundingClientRect();
      return {x:rect.left + Math.min(26, rect.width / 2), y:rect.top + Math.min(12, rect.height / 2)};
    })()`);
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...corner });
    const selector = bands + ' .word-table-' + axis + '-band:not([hidden])';
    await observe(selector).catch(async error => {
      console.error(await evaluate(`(() => {
        const at = ${JSON.stringify(corner)};
        const hit = document.elementFromPoint(at.x, at.y);
        const ruler = document.querySelector('.word-table-${axis}-band');
        const root = document.querySelector('.document-body');
        return {at, hit:hit?.outerHTML.slice(0,200), band:ruler?.outerHTML, viewport:root.getBoundingClientRect().toJSON(),
          table:[...${ui(table)}.rows].map(row => row.getBoundingClientRect().toJSON())};
      })()`));
      await shot('docx-table-' + axis + '-quick-target-diagnostic');
      throw error;
    });
    const point = await evaluate(`(() => {
      const rect = ${ui(selector)}.getBoundingClientRect();
      const point = ${JSON.stringify(axis)} === 'row' ? {x:rect.left + rect.width / 2,y:${corner.y}}
        : {x:${corner.x},y:rect.top + rect.height / 2};
      if (${ui(selector)}.contains(document.elementFromPoint(point.x, point.y))) return point;
    })()`);
    assert.ok(point, 'the intended row or column band is uncovered');
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...point, button:'left', buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...point, button:'left', clickCount:1 });
    const menu = await until(() => evaluate(`(() => {
      const toolbar = ${ui(selection)};
      const first = ${ui(table)}.rows[0].cells[0].getBoundingClientRect();
      if (!toolbar || getComputedStyle(toolbar).visibility !== 'visible') return;
      const box = toolbar.getBoundingClientRect(), viewport = document.querySelector('.document-body').getBoundingClientRect();
      const parts = [...toolbar.querySelectorAll('button')];
      return {box:box.toJSON(), viewport:viewport.toJSON(), cell:first.toJSON(), labels:parts.map(button => button.getAttribute('aria-label')),
        handles: [...document.querySelectorAll(${JSON.stringify(bands + ' [data-word-table-handle]:not([hidden])')})]
          .map(node => node.getBoundingClientRect().toJSON())};
    })()`), 'the table mini toolbar appears inside the work area');
    const selectedCells = [...new Set(await picked())];
    assert.ok(selectedCells.length > 1 && selectedCells.length < new Set(cells).size);
    assert.ok(menu.box.top >= menu.viewport.top && menu.box.bottom <= menu.viewport.bottom);
    assert.ok(menu.handles.every(handle => menu.box.right <= handle.left || menu.box.left >= handle.right
      || menu.box.bottom <= handle.top || menu.box.top >= handle.bottom));
    assert.deepEqual(menu.labels, ['表格样式', '表格边框', '合并单元格']);
    await shot('docx-table-' + axis + '-quick-tools-at-viewport-edge');
    return { selectedCells, menu };
  };
  const columns = await selectBand('column', 26);
  assert.ok(columns.menu.box.top > columns.menu.cell.bottom, 'the mini toolbar flips below a column selected near the top edge');
  await press('Escape', 'Escape', 27);
  const rows = await selectBand('row', 120);
  assert.ok(rows.menu.box.bottom < rows.menu.cell.top, 'the mini toolbar fits above a row away from the top edge');
  await mouseClick(selection + ' button[aria-label="表格样式"]');
  await observe('.overlay-layer [role=menuitemradio]');
  assert.deepEqual([...new Set(await picked())], rows.selectedCells);
  await press('Escape', 'Escape', 27);
  record('paper-table-border-panel', fixture, { fixture, id, cells, top, inside, border, hitSides, columns, rows });
  passed('DOCX-063-table-quick-tools-retain-entire-logical-selection', 'DOCX-067-individual-table-border-preview-and-native-reopen');
}

export async function checkDocxPaperTableMerge(context) {
  const [fixture] = paperTableHandleFixtures;
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, cursor, status, record } = driver(context);
  await resize(1536, 960);
  await scenario(fixture);
  const tableId = await evaluate(`[...document.querySelectorAll('.document-body table[data-word-table]')]
    .find(table => table.textContent.includes('Primary seal check')).dataset.wordTable`);
  const table = paper + ' table[data-word-table=' + JSON.stringify(tableId) + ']';
  const cell = id => table + ' [data-word-cell=' + JSON.stringify(id) + ']';
  const mini = '.word-table-selection-toolbar';
  const merge = mini + ' button[aria-label="合并单元格"]';
  const measure = () => evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(table)});
    return [...table.rows].map(row => [...row.cells].map(cell => [cell.dataset.wordCell, cell.colSpan, cell.textContent]));
  })()`);
  const at = (selector, edge) => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(selector)});
    const r = node.getBoundingClientRect();
    return { x: r.left + ${edge ? '7' : 'r.width / 2'}, y: r.top + r.height / 2 };
  })()`);
  const mouse = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, button: 'left', buttons,
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const before = await measure();
  const primary = before[1][0][0];
  await evaluate(`document.querySelector(${JSON.stringify(table)}).scrollIntoView({block:'center'})`);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const left = await at(cell(primary), true), right = await at(cell(before[1][1][0]), false);
  await mouse('mousePressed', left, 1);
  await mouse('mouseReleased', left, 0);
  await observe(merge + ':disabled');
  const invalid = await evaluate(`document.querySelector(${JSON.stringify(merge)}).dataset.hint`);
  assert.match(invalid, /矩形/u);
  await mouse('mousePressed', left, 1);
  await mouse('mouseMoved', right, 1);
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(table + ' [data-word-cell-selected]')}).length === 2`), 'select two native cells');
  await mouse('mouseReleased', right, 0);
  await observe(merge + ':not(:disabled)');
  await observe(mini + ' button[aria-label="表格样式"]');
  await observe(mini + ' button[aria-label="表格边框"]');
  await shot('docx-table-selection-quick-tools');
  const baseline = (await status()).cursor;
  await mouseClick(merge);
  const merged = async () => (await measure())[1]?.[0]?.[1] === 2;
  await until(merged, 'merge produces the native spanning cell');
  await observe(table + ' [data-word-cell=' + JSON.stringify(primary) + '][data-word-cell-selected]');
  assert.equal((await status()).cursor, baseline + 1);
  assert.match((await measure())[1][0][2], /Primary seal check.*Inspect/u);
  await mouseClick(action('撤销'));
  await until(async () => !await merged(), 'undo restores the two source cells');
  await mouseClick(action('重做'));
  await until(merged, 'redo restores the spanning cell');
  await saveDocument();
  const native = () => strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(native(), /<w:gridSpan\b[^>]* w:val="2"/u);
  await reopenSavedOffice(fixture, table);
  assert.equal(await merged(), true);
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await clickGlyph(table + ' [data-word-cell=' + JSON.stringify(primary) + '] p:first-child', 2);
  await mouseClick('[role=tab][aria-label="表格工具"]');
  await mouseClick(action('拆分单元格'));
  await until(async () => !await merged(), 'split restores separate cells and positions the caret');
  const caret = await cursor();
  assert.equal(caret?.offset, 0);
  assert.equal(await evaluate('getSelection().focusNode?.parentElement?.closest("[data-word-cell]").dataset.wordCell'), primary);
  await mouseClick(action('撤销'));
  await until(merged, 'undo restores the prior merged cell');
  await mouseClick(action('重做'));
  await until(async () => !await merged(), 'redo restores the split grid');
  await saveDocument();
  await reopenSavedOffice(fixture, table);
  assert.equal(await merged(), false);
  assert.equal((await measure())[1].length, before[1].length);
  await shot('docx-table-selection-split-reopened');
  record('paper-table-merge-split', fixture, { fixture, primary, invalid, before, split: await measure(), caret });
  passed('DOCX-063-paper-table-quick-toolbar', 'DOCX-066-merge-split-focus-history-and-reopen');
}

export async function checkDocxPaperRepeatedHeader(context) {
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, typing, cursor, status, record, history: visit } = driver(context);
  await resize(1500, 940);
  await scenario(repeatedTable);
  const repeated = paper + ' tr[data-word-repeated-header] [data-word-cell]:first-child p[data-paragraph]';
  const original = '记录编号';
  const replacement = '记录复验编号';
  const selected = await until(() => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(repeated)});
    return node && { id: node.dataset.paragraph, page: Number(node.closest('[data-document-page]').dataset.documentPage) };
  })()`), 'open the actual repeated header on a continuation page');
  const all = paper + ' p[data-paragraph=' + JSON.stringify(selected.id) + ']';
  const actual = '.office-page[data-document-page=' + JSON.stringify(String(selected.page)) + '] tr[data-word-repeated-header] ' + all.split(' ').at(-1);
  const instances = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(all)})].map(node => node.innerText)`);
  const allMatch = value => until(async () => {
    const copies = await instances();
    return copies.length > 1 && copies.every(copy => copy === value) && copies.length;
  }, 'every visible logical header paints ' + value);
  const count = await allMatch(original);
  const baseline = (await status()).cursor;
  await clickGlyph(actual, 2);
  assert.equal((await cursor()).page, selected.page);
  await typing('复验');
  assert.equal(await allMatch(replacement), count);
  const after = await cursor();
  assert.equal(after?.id, selected.id);
  assert.equal(after?.page, selected.page);
  assert.equal(after?.offset, 4);
  assert.equal((await status()).cursor, baseline + 1);
  await mouseClick(action('撤销'));
  await allMatch(original);
  assert.equal((await cursor()).page, selected.page);
  await mouseClick(action('重做'));
  await allMatch(replacement);
  assert.equal((await cursor()).page, selected.page);
  await shot('docx-repeated-table-header-editor');
  await evaluate('window.wordPaperBeforeSave = document.querySelector(".document-body .office-page")');
  await saveDocument();
  assert.equal(await evaluate('window.wordPaperBeforeSave === document.querySelector(".document-body .office-page")'), true);
  assert.equal((await cursor()).page, selected.page);
  const xml = strFromU8(unzipSync(readFileSync(join(project, repeatedTable)))['word/document.xml']);
  assert.equal([...xml.matchAll(/<w:tblHeader\b/gu)].length, 1, 'only the native header is stored');
  const native = [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(run => run[1]).join('');
  assert.equal([...native.matchAll(/记录复验编号/gu)].length, 1);
  await reopenSavedOffice(repeatedTable, repeated);
  assert.equal(await allMatch(replacement), count);
  await evaluate(`document.querySelector(${JSON.stringify(actual)}).scrollIntoView({ block: 'center' })`);
  await shot('docx-repeated-table-header-reopened');
  if (context.savedChecklistSamples) copyFileSync(join(project, repeatedTable),
    join(context.savedChecklistSamples, 'docx-03-repeated-header-text-only.docx'));
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe('.document-body[data-word-paper-editor]');
  const inside = await clickGlyph(actual, 2);
  const row = await evaluate(`(() => {
    const row = document.querySelector(${JSON.stringify(actual)}).closest('tr');
    return { id: row.dataset.wordRow, cells: [...row.cells].map(cell => cell.dataset.wordCell).sort(),
      table: row.closest('table').dataset.wordTable };
  })()`);
  assert.ok(row.id && row.cells.length > 1);
  const band = '.word-table-row-band:not([hidden])';
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...inside });
  const point = await until(() => mousePoint(band).catch(() => undefined), 'the repeated header has a logical row-selection band');
  const start = { x: point.x, y: inside.y };
  const stop = { x: start.x + 11, y: start.y };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...stop, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...stop, button: 'left', clickCount: 1 });
  const selectedCells = await evaluate(`[...new Set([...document.querySelectorAll('.document-body [data-word-cell-selected]')]
    .map(cell => cell.dataset.wordCell))].sort()`);
  assert.deepEqual(selectedCells, row.cells);
  await shot('docx-repeated-header-band-selects-source-row');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...inside, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...inside, button: 'right', clickCount: 1 });
  await mouseClick('[role=menuitem][aria-label="表格工具"]');
  const deletion = '[role=menuitem][aria-label="删除行"]';
  await observe(deletion);
  await mouseClick(deletion);
  const absent = () => evaluate(`!document.querySelector(${JSON.stringify(repeated)})
    && !document.querySelector('.document-body').textContent.includes(${JSON.stringify(replacement)})`);
  await until(absent, 'deleting the source row removes its original and every repeated header');
  await visit('撤销');
  await allMatch(replacement);
  await visit('重做');
  await until(absent, 'redo removes the logical header from all pages');
  await saveDocument();
  const removed = strFromU8(unzipSync(readFileSync(join(project, repeatedTable)))['word/document.xml']);
  assert.doesNotMatch(removed, /<w:tblHeader\b|记录复验编号/u);
  assert.match(removed, /NB-004/u);
  const table = paper + ' table[data-word-table=' + JSON.stringify(row.table) + ']';
  await reopenSavedOffice(repeatedTable, table);
  assert.equal(await absent(), true);
  await shot('docx-repeated-header-deletion-reopened');
  record('paper-repeated-table-header', repeatedTable, { fixture: repeatedTable, count, selected, after, row, selectedCells });
  passed('DOCX-069-repeated-header-logical-writing-selection-deletion-roundtrip');
}

export async function checkDocxPaperHyperlink(context) {
  const [fixture] = paperHyperlinkFixtures;
  const { call, evaluate, openOffice, mousePoint, mouseClick, resize, saveDocument, reopenSavedOffice, project,
    valueOf, waitForForm, shot, passed, until } = context;
  const { observe, clickGlyph, cursor, status, typing, record } = driver(context);
  const original = 'a.office-word-link[data-word-direct-link="#CalibrationProcedure"]';
  const href = 'https://example.org/mokrew-calibration';
  const changed = 'a.office-word-link[data-word-direct-link=' + JSON.stringify(href) + ']';
  const xml = () => {
    const archive = unzipSync(readFileSync(join(project, fixture)));
    return { document: strFromU8(archive['word/document.xml']), relationships: strFromU8(archive['word/_rels/document.xml.rels']) };
  };
  const selectLink = async (target, button = 'left', modifiers = 0) => {
    await evaluate(`document.querySelector(${JSON.stringify(target)}).scrollIntoView({ block: 'center', inline: 'nearest' })`);
    const at = await mousePoint(target);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button, buttons: button === 'left' ? 1 : 2, modifiers, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button, modifiers, clickCount: 1 });
  };
  const bookmarked = () => until(() => evaluate('getSelection()?.toString() === "Gauge observation"'), 'follow the document bookmark');
  await resize(1540, 950);
  await openOffice(fixture, paper);
  await selectLink(original);
  await bookmarked();
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  const owner = await evaluate(`document.querySelector(${JSON.stringify(original)}).closest('p[data-paragraph]').dataset.paragraph`);
  const line = paper + ' p[data-paragraph=' + JSON.stringify(owner) + ']';
  const data = await evaluate(`(() => {
    const link = document.querySelector(${JSON.stringify(original)});
    const range = new Range();
    range.selectNodeContents(link.closest('p')); range.setEndBefore(link);
    return { title: link.title, label: link.textContent, start: range.toString().length };
  })()`);
  assert.equal(data.title, '#CalibrationProcedure');
  await selectLink(original);
  assert.equal((await cursor()).id, owner, 'ordinary edit click locates text in the source paragraph');
  const modifier = await evaluate('navigator.platform.startsWith("Mac")') ? 4 : 2;
  await selectLink(original, 'left', modifier);
  await bookmarked();
  await selectLink(original, 'right');
  await mouseClick('[role=menuitem][aria-label="打开链接"]');
  await bookmarked();

  const baseline = (await status()).cursor;
  await clickGlyph(line, data.start - 1);
  await typing('X');
  const painted = async () => evaluate(`document.querySelector(${JSON.stringify(line)}).innerText`);
  await until(async () => (await painted()).includes('X'), 'write just before the hyperlink');
  await clickGlyph(line, data.start + data.label.length + 2);
  await typing('Y');
  await until(async () => (await painted()).includes('Y'), 'write just after the hyperlink');
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(original)}).textContent`), data.label);
  await selectLink(original, 'right');
  await mouseClick('[role=menuitem][aria-label="编辑链接"]');
  const input = '.form-popover input';
  await observe(input);
  await valueOf(input, href);
  await mouseClick('.form-popover button[type=submit]');
  await waitForForm();
  await observe(changed);
  assert.equal((await status()).cursor, baseline + 3);
  await mouseClick(action('撤销'));
  await observe(original);
  await mouseClick(action('撤销'));
  await until(async () => !(await painted()).includes('Y'), 'undo right-side text');
  await mouseClick(action('撤销'));
  await until(async () => !(await painted()).includes('X'), 'undo left-side text');
  await mouseClick(action('重做'));
  await until(async () => (await painted()).includes('X'), 'redo left-side text');
  await mouseClick(action('重做'));
  await until(async () => (await painted()).includes('Y'), 'redo right-side text');
  await mouseClick(action('重做'));
  await observe(changed);
  await saveDocument();
  assert.ok(xml().relationships.includes(href));
  assert.match(xml().document, /w:name="GaugeToken"/u);
  await reopenSavedOffice(fixture, changed);
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await selectLink(changed, 'right');
  await mouseClick('[role=menuitem][aria-label="移除链接"]');
  const absent = () => until(() => evaluate('!document.querySelector(' + JSON.stringify(changed) + ')'), 'remove the link while keeping its text');
  await absent();
  assert.match(await painted(), /gauge/u);
  await mouseClick(action('撤销'));
  await observe(changed);
  await mouseClick(action('重做'));
  await absent();
  await saveDocument();
  assert.equal(xml().relationships.includes(href), false);
  await reopenSavedOffice(fixture, line);
  await absent();
  assert.match(await painted(), /X.*gauge.*Y/u);
  await shot('docx-link-removal-reopened');
  record('paper-hyperlink', fixture, { fixture, link: data, address: href, painted: await painted() });
  passed('DOCX-031-navigation-edit-remove-and-reopen', 'DOCX-097-hyperlink-and-bookmark-adjacent-input');
}

export async function checkDocxPaperNotes(context) {
  const { evaluate, mouseClick, resize, toggleMax, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, typing, cursor, status, record } = driver(context);
  await resize(1510, 960);
  for (const [index, type, id] of [[0, 'footnote', '2'], [1, 'endnote', '7']]) {
    const fixture = paperNoteFixtures[index];
    const key = type + ':' + id;
    const marker = 'a[data-word-note-ref=' + JSON.stringify(key) + ']';
    const backlink = 'a[data-word-note-back=' + JSON.stringify(key) + ']';
    const entry = '[data-word-note-key=' + JSON.stringify(key) + ']';
    const target = entry + (type === 'footnote' ? '[data-word-footnote-continuation]' : '') + ' [data-word-paper-text]';
    const insert = type === 'footnote' ? 'FootnoteVerified' : 'EndnoteVerified';
    const archive = () => unzipSync(readFileSync(join(project, fixture)));
    const wordPart = 'word/' + type + 's.xml';
    const matches = (xml, pattern) => [...xml.matchAll(pattern)].map(match => match[0]);
    const scroll = selector => evaluate(`document.querySelector(${JSON.stringify(selector)}).scrollIntoView({ block: 'center', inline: 'nearest' })`);
    const contains = value => until(() => evaluate(`[...document.querySelectorAll(${JSON.stringify(entry)})].some(node =>
      node.textContent.includes(${JSON.stringify(insert)})) === ${value}`), 'the note paints its native ' + (value ? 'edited' : 'original') + ' text');
    await scenario(fixture);
    const before = archive();
    const baseline = (await status()).cursor;
    await observe(marker);
    await scroll(marker);
    assert.ok((await evaluate(`document.querySelector(${JSON.stringify(marker)}).title`)).length > 6);
    await mouseClick(marker);
    await until(() => evaluate(`document.activeElement.matches(${JSON.stringify(backlink)})`), 'the body reference focuses the exact note number');
    await mouseClick(backlink);
    await until(() => evaluate(`document.activeElement.matches(${JSON.stringify(marker)})`), 'the backlink returns to the exact body reference');
    await observe(target);
    await clickGlyph(target, 9);
    const start = await cursor();
    assert.match(start.id, new RegExp('^word:' + key + '/paragraph/', 'u'));
    await typing(insert);
    await contains(true);
    const after = await cursor();
    assert.equal((await status()).cursor, baseline + 1);
    assert.equal(after.id, start.id);
    assert.equal(after.offset, start.offset + insert.length);
    await shot('docx-paper-native-' + type + '-edit');
    await mouseClick(action('撤销'));
    await contains(false);
    await mouseClick(action('重做'));
    await contains(true);
    await saveDocument();
    const saved = archive();
    const oldNote = strFromU8(before[wordPart]), newNote = strFromU8(saved[wordPart]);
    assert.ok(newNote.includes(insert));
    assert.equal(matches(newNote, new RegExp('<w:' + type + 'Ref\\b', 'gu')).length,
      matches(oldNote, new RegExp('<w:' + type + 'Ref\\b', 'gu')).length);
    const references = new RegExp('<w:' + type + 'Reference\\b[^>]*>', 'gu');
    assert.deepEqual(matches(strFromU8(saved['word/document.xml']), references), matches(strFromU8(before['word/document.xml']), references));
    assert.deepEqual(saved['word/_rels/document.xml.rels'], before['word/_rels/document.xml.rels']);
    const reopened = entry + ' [data-word-note-paragraph]';
    await reopenSavedOffice(fixture, reopened);
    await contains(true);
    await scroll(reopened);
    await shot('docx-paper-native-' + type + '-reopened');
    record('paper-' + type, fixture, { fixture, id, start, after });
    if (!index) await toggleMax(false);
  }
  passed('DOCX-044-footnote-continuation-and-endnote-original-paper-roundtrip');
}

export async function checkDocxPaperFormatPainter(context) {
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, press, status, record } = driver(context);
  await resize(1560, 960);
  await scenario(source);
  const brush = action('格式刷');
  const reading = () => evaluate('document.querySelector(".document-body").dataset.wordFormatBrush ?? null');
  const hasInk = (line, value) => evaluate(`[...document.querySelectorAll(${JSON.stringify(line + ' span')})].some(run =>
    run.textContent === ${JSON.stringify(value)} && getComputedStyle(run).color === 'rgb(150, 53, 81)'
      && Number(getComputedStyle(run).fontWeight) >= 600)`);
  const sourceLine = paragraph('03');
  const part = paragraph('02');
  const whole = paragraph('04');
  const third = paragraph('05');
  const initial = await status();
  await clickGlyph(sourceLine, 13, [1, 2]);
  assert.equal(await evaluate('getSelection().toString()'), 'keep');
  await mouseClick(brush);
  assert.equal(await reading(), 'once');
  const pointer = await clickGlyph(part, 8);
  await until(() => hasInk(part, 'Alpha bravo charlie delta'), 'once applies to the clicked paragraph');
  assert.equal(await reading(), null);
  await until(async () => (await status()).cursor === initial.cursor + 1, 'once applies one native transaction');

  await clickGlyph(sourceLine, 13, [1, 2]);
  const brushPoint = await mousePoint(brush);
  for (const clickCount of [1, 2]) {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...brushPoint, button: 'left', buttons: 1, clickCount });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...brushPoint, button: 'left', clickCount });
  }
  assert.equal(await reading(), 'persistent');
  await clickGlyph(whole, 9);
  await until(() => hasInk(whole, 'Soft break witness'), 'persistent format applies to the first target paragraph');
  assert.equal(await reading(), 'persistent');
  const point = offset => evaluate(`(() => {
    const paragraph = document.querySelector(${JSON.stringify(third)});
    paragraph.scrollIntoView({ block: 'center', inline: 'nearest' });
    const node = paragraph.querySelector('span').firstChild;
    const range = new Range();
    range.setStart(node, ${offset}); range.collapse(true);
    const box = range.getBoundingClientRect();
    return { x: box.left + .1, y: box.top + box.height / 2 };
  })()`);
  const first = await point(0), end = await point('Upper'.length);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...first, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
  await until(() => hasInk(third, 'Upper'), 'persistent format applies just to the dragged word');
  assert.equal(await hasInk(third, ' transfer'), false);
  assert.equal(await reading(), 'persistent');
  await shot('docx-format-painter-persistent');
  await press('Escape', 'Escape', 27);
  assert.equal(await reading(), null);
  await clickGlyph(sourceLine, 13, [1, 2]);
  await mouseClick(brush);
  assert.equal(await reading(), 'once');
  await mouseClick(brush);
  assert.equal(await reading(), null);
  for (const [line, value] of [[third, 'Upper'], [whole, 'Soft break witness'], [part, 'Alpha bravo charlie delta']]) {
    await mouseClick(action('撤销'));
    await until(async () => !await hasInk(line, value), 'undo reverts ' + value);
  }
  for (const [line, value] of [[part, 'Alpha bravo charlie delta'], [whole, 'Soft break witness'], [third, 'Upper']]) {
    await mouseClick(action('重做'));
    await until(() => hasInk(line, value), 'redo reapplies ' + value);
  }
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  for (const value of ['Alpha bravo charlie delta', 'Soft break witness', 'Upper']) {
    assert.match(xml, new RegExp('963551[^<]*</w:rPr><w:t[^>]*>' + value + '</w:t>', 'u'));
  }
  await reopenSavedOffice(source, third);
  assert.equal(await hasInk(third, 'Upper'), true);
  assert.equal(await hasInk(third, ' transfer'), false);
  await shot('docx-format-painter-reopened');
  record('paper-format-painter', source, { fixture: source, pointer, first, end, commands: (await status()).cursor - initial.cursor });
  passed('DOCX-030-format-painter-one-use-persistent-escape-roundtrip');
}

export async function checkDocxPaperCellEditing(context) {
  const { evaluate, call, mouseClick, resize, until, shot, saveDocument, reopenSavedOffice, project, passed, toggleMax, ui } = context;
  const { scenario, clickGlyph, typing, status, history, observe, press, cursor, text, expect, record } = driver(context);
  const [short, merged, shaded] = paperCellEditingFixtures;
  const actual = selector => paper + ' ' + selector;
  const pByText = async value => actual('p[data-paragraph=' + JSON.stringify(await evaluate(`[...document.querySelectorAll('.document-body [data-word-cell] p[data-paragraph]')]
    .find(line => line.textContent === ${JSON.stringify(value)}).dataset.paragraph`)) + ']');
  const pIn = id => actual('p[data-paragraph=' + JSON.stringify(id) + ']');
  const cellOf = async p => actual('[data-word-cell=' + JSON.stringify(await evaluate(`${ui(p)}.closest('[data-word-cell]').dataset.wordCell`)) + ']');
  const focusedCell = () => evaluate(`getSelection().focusNode?.parentElement?.closest('[data-word-cell]')?.dataset.wordCell`);
  const positions = selector => evaluate(`(() => {
    const cell = ${ui(selector)};
    const view = document.querySelector('.document-body');
    view.scrollTop += cell.getBoundingClientRect().top - (view.getBoundingClientRect().top + view.clientHeight * .4);
    const box = cell.getBoundingClientRect();
    return { y: box.top + box.height / 2, edge: box.left + 1, select: box.left + 7, inside: box.left + Math.min(box.width / 2, 28) };
  })()`);
  const pointer = (type, x, y, buttons) => call('Input.dispatchMouseEvent', { type, x, y, buttons,
    button: type === 'mouseMoved' ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const click = async (x, y) => { await pointer('mousePressed', x, y, 1); await pointer('mouseReleased', x, y, 0) };
  const chosen = actual('[data-word-cell-selected]');
  const readArchive = name => unzipSync(readFileSync(join(project, name)));
  const xml = archive => strFromU8(archive['word/document.xml']);
  await resize(1500, 960);
  await scenario(short);
  const last = await pByText('Desk');
  await clickGlyph(last, 2);
  const baseline = await status();
  await press('Tab', 'Tab', 9);
  const blank = await until(async () => {
    const caret = await cursor();
    return (await status()).cursor === baseline.cursor + 1 && caret?.offset === 0 && caret;
  }, 'the inserted final row starts in its first empty cell');
  const blankP = pIn(blank.id);
  const blankCell = await cellOf(blankP);
  const blankId = await focusedCell();
  await expect(blankP, '');
  const location = await positions(blankCell);
  await pointer('mouseMoved', location.edge, location.y, 0);
  assert.equal(await evaluate('document.querySelector(".document-body").dataset.wordTableEdge'), 'column');
  await click(location.select, location.y);
  await observe(blankCell + '[data-word-cell-selected]');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(chosen)}).length`), 1);
  const fill = await evaluate(`getComputedStyle(${ui(blankCell)}).backgroundImage`);
  assert.match(fill, /^linear-gradient/u);
  await shot('docx-empty-cell-select-band');
  await click(location.inside, location.y);
  await until(() => evaluate(`!${ui(chosen)}`), 'clicking cell whitespace clears the whole-cell selection');
  assert.equal(await focusedCell(), blankId);
  assert.equal((await cursor()).offset, 0);
  await typing('空格测试');
  await expect(blankP, '空格测试');
  await history('撤销');
  await expect(blankP, '');
  await history('重做');
  await expect(blankP, '空格测试');
  await saveDocument();
  assert.match(xml(readArchive(short)), /<w:t[^>]*>空格测试<\/w:t>/u);
  await reopenSavedOffice(short, blankP);
  await expect(blankP, '空格测试');
  await shot('docx-empty-cell-native-reopened');
  record('paper-empty-cell', short, { blank, blankId, fill, location });

  await toggleMax(false);
  await scenario(shaded);
  const shadeP = await pByText('Work order');
  const shadeCell = await cellOf(shadeP);
  const paragraphTexts = () => evaluate(`Array.from(${ui(shadeCell)}.querySelectorAll(':scope > p[data-paragraph]'), node => node.textContent)`);
  const views = expected => until(async () => JSON.stringify(await paragraphTexts()) === JSON.stringify(expected), 'the original shaded cell contains the expected paragraphs');
  const shade = await evaluate(`getComputedStyle(${ui(shadeCell)}).backgroundColor`);
  assert.equal(shade, 'rgb(221, 234, 241)');
  const beginning = readArchive(shaded);
  await clickGlyph(shadeP, 5);
  const anchor = await focusedCell();
  const token = 'Witness ';
  const prior = await status();
  await call('Page.bringToFront');
  await evaluate(`navigator.clipboard.write([new ClipboardItem({
    'text/plain': new Blob([${JSON.stringify(token)}], {type:'text/plain'}),
    'text/html': new Blob(['<span style="color:#952e68;font-weight:bold">' + ${JSON.stringify(token)} + '</span>'], {type:'text/html'})
  })]).then(() => true)`);
  const modifiers = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86, modifiers, commands: ['paste'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86, modifiers });
  await views(['Work Witness order']);
  const rich = () => evaluate(`Array.from(${ui(shadeCell)}.querySelectorAll('.word-run')).find(node => node.textContent === ${JSON.stringify(token)})?.style.color`);
  assert.equal(await rich(), 'rgb(149, 46, 104)');
  assert.equal((await cursor()).offset, 5 + token.length);
  await press('Enter', 'Enter', 13);
  const paragraphs = ['Work Witness ', 'order'];
  await views(paragraphs);
  const afterSplit = await cursor();
  assert.equal(afterSplit.offset, 0);
  assert.equal(await focusedCell(), anchor);
  assert.equal((await status()).cursor, prior.cursor + 2);
  await history('撤销');
  await views(['Work Witness order']);
  await history('撤销');
  await views(['Work order']);
  await history('重做');
  await views(['Work Witness order']);
  await history('重做');
  await views(paragraphs);
  await saveDocument();
  const archive = readArchive(shaded);
  assert.deepEqual(archive['word/styles.xml'], beginning['word/styles.xml']);
  const cells = [...xml(archive).matchAll(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/gu)];
  const savedCell = cells.find(match => match[0].includes('Witness '))?.[0];
  assert.match(savedCell, /<w:shd\b[^>]*w:fill="DDEAF1"/u);
  assert.match(savedCell, /<w:color\b[^>]*w:val="952E68"[\s\S]*?>Witness <\/w:t>/u);
  assert.equal([...savedCell.matchAll(/<w:p(?=[\s>])/gu)].length, 2);
  await reopenSavedOffice(shaded, shadeCell);
  await views(paragraphs);
  assert.equal(await evaluate(`getComputedStyle(${ui(shadeCell)}).backgroundColor`), shade);
  assert.equal(await rich(), 'rgb(149, 46, 104)');
  await shot('docx-shaded-cell-rich-paste-split-reopened');
  record('paper-shaded-cell', shaded, { shade, anchor, token, afterSplit, savedCell });

  await toggleMax(false);
  await scenario(merged);
  const label = '同批数据联合复核';
  const mergedP = await pByText(label);
  const mergedCell = await cellOf(mergedP);
  assert.equal(await evaluate(`${ui(mergedCell)}.colSpan`), 2);
  const edge = await positions(mergedCell);
  await click(edge.select, edge.y);
  await observe(mergedCell + '[data-word-cell-selected]');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(chosen)}).length`), 1);
  const glyph = await clickGlyph(mergedP, label.length);
  const mark = '校验';
  await typing(mark);
  await expect(mergedP, label + mark);
  await press('Tab', 'Tab', 9);
  const nextCaret = await cursor();
  assert.equal(await text(pIn(nextCaret.id)), 'NB-005');
  await press('Tab', 'Tab', 9, 8);
  assert.equal((await cursor()).offset, 0);
  assert.equal(await focusedCell(), await evaluate(`${ui(mergedCell)}.dataset.wordCell`));
  await history('撤销');
  await expect(mergedP, label);
  await history('重做');
  await expect(mergedP, label + mark);
  await saveDocument();
  const native = [...xml(readArchive(merged)).matchAll(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/gu)].find(match => match[0].includes(label))?.[0];
  assert.match(native, /<w:gridSpan w:val="2"[\s\S]*?同批数据联合复核<\/w:t>[\s\S]*?>校验<\/w:t>/u);
  await reopenSavedOffice(merged, mergedP);
  await expect(mergedP, label + mark);
  assert.equal(await evaluate(`${ui(mergedCell)}.colSpan`), 2);
  await shot('docx-merged-cell-text-reopened');
  record('paper-merged-cell', merged, { edge, glyph, label, nextCaret, native });
  passed('DOCX-051-blank-shaded-merged-cell-edit-paste-split-tab-roundtrip', 'DOCX-052-blank-merged-and-text-hit-routes');
}

export async function checkDocxPaperTableTab(context) {
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, press, text, expect, typing, cursor, status, record, observe } = driver(context);
  await resize(1440, 920);
  await scenario(tableIme);
  const id = await evaluate(`Array.from(document.querySelectorAll('.document-body table[data-word-table]'))
    .find(table => table.textContent.includes('Primary seal check')).dataset.wordTable`);
  const table = paper + ' table[data-word-table=' + JSON.stringify(id) + ']';
  const cell = table + ' tr:last-of-type td:last-child p[data-paragraph]';
  assert.equal(await text(cell), 'Desk');
  await clickGlyph(cell, 2);
  const baseline = await status();
  await press('Tab', 'Tab', 9);
  await until(async () => (await status()).cursor === baseline.cursor + 1, 'Tab appends one row from the last logical cell');
  const next = await until(async () => {
    const point = await cursor();
    if (!point || point.offset !== 0) return;
    return point;
  }, 'the new row starts with a visible text caret');
  const target = table + ' p[data-paragraph=' + JSON.stringify(next.id) + ']';
  await expect(target, '');
  await typing('新增行');
  await expect(target, '新增行');
  await mouseClick(action('撤销'));
  await expect(target, '');
  await mouseClick(action('撤销'));
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(target)})`), 'undo removes the new row');
  await mouseClick(action('重做'));
  await observe(target);
  await mouseClick(action('重做'));
  await expect(target, '新增行');
  await saveDocument();
  const file = join(project, tableIme);
  const xml = strFromU8(unzipSync(readFileSync(file))['word/document.xml']);
  const native = xml.match(new RegExp('<w:tbl\\b[^>]*eink:id="' + id.split(':').at(-1) + '"[^>]*>[\\s\\S]*?<\\/w:tbl>', 'u'))?.[0];
  assert.equal([...native.matchAll(/<w:tr(?=[\s>])/gu)].length, 5);
  assert.match(native, /<w:tr\b[^>]*>[\s\S]*?<w:tc[\s>][\s\S]*?新增行/u);
  await reopenSavedOffice(tableIme, target);
  await expect(target, '新增行');
  await shot('docx-tab-appended-row-reopened');
  record('paper-table-last-tab', tableIme, { fixture: tableIme, position: next, text: '新增行' });
  passed('DOCX-051-last-cell-Tab-appends-and-focuses-row');
}

export async function checkDocxPaperRejectedInput(context) {
  const { evaluate, call, mouseClick, mousePoint, resize, until, shot, saveDocument, reopenSavedOffice, project, passed, toggleMax, ui } = context;
  const { scenario, observe, clickGlyph, typing, text, expect, cursor, status, history, record } = driver(context);
  const line = paragraph('02');
  const title = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  const recover = '.word-input-recovery:not([hidden]) button[aria-label="复制未提交文字"]';
  await resize(1500, 940);
  await scenario(stories);
  await toggleMax(false);
  await scenario(source);
  const original = await text(line);
  const at = 6, next = 14;
  const first = '首';
  const rejected = '待恢复';
  await clickGlyph(line, at);
  const before = await status();
  await evaluate(`(() => {
    const fetch = window.fetch;
    let release;
    const hold = new Promise(resolve => { release = resolve });
    window.wordWaitingResponse = { ready: false, release };
    window.fetch = async (url, options) => {
      if (typeof options?.body !== 'string' || !options.body.includes('"action":"document.command"')) return fetch(url, options);
      window.fetch = fetch;
      const result = await fetch(url, options);
      window.wordWaitingResponse.ready = true;
      await hold;
      return result;
    };
  })()`);
  try {
    await typing(first);
    await until(() => evaluate('wordWaitingResponse.ready'), 'the write reached the engine before its response is released');
    await clickGlyph(line, next);
    assert.equal((await cursor()).offset, next);
    await typing(rejected);
  } finally { await evaluate('wordWaitingResponse.release()') }
  await observe(recover);
  const committed = original.slice(0, at) + first + original.slice(at);
  await expect(line, committed);
  const pos = await cursor();
  assert.equal(pos.offset, next + first.length);
  assert.equal((await status()).cursor, before.cursor + 1);
  await shot('docx-input-conflict-text-recoverable');
  await mouseClick(title(stories));
  await until(() => evaluate(`!${ui(recover)}`), 'the other tab has no failed text from this document');
  await mouseClick(title(source));
  await observe(recover);
  await call('Page.bringToFront');
  await until(() => mousePoint(recover).catch(() => undefined), 'the retained text is accessible on the restored tab').catch(async error => {
    console.error(await evaluate(`(() => {
      const button = ${ui(recover)};
      const box = button.getBoundingClientRect();
      return { box: box.toJSON(), hits: document.elementsFromPoint(box.x + box.width / 2, box.y + box.height / 2).slice(0, 5)
        .map(node => [node.className, node.id, node.getAttribute('aria-label')]) };
    })()`));
    throw error;
  });
  await mouseClick(recover);
  assert.equal(await evaluate('navigator.clipboard.readText()'), rejected);
  await until(() => evaluate(`!${ui(recover)}`), 'copying the text clears the unsubmitted notice');
  await clickGlyph(line, pos.offset);
  const primary = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86, modifiers: primary, commands: ['paste'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86, modifiers: primary });
  const saved = committed.slice(0, pos.offset) + rejected + committed.slice(pos.offset);
  await expect(line, saved);
  assert.equal((await status()).cursor, before.cursor + 2);
  await history('撤销');
  await expect(line, committed);
  await history('撤销');
  await expect(line, original);
  await history('重做');
  await expect(line, committed);
  await history('重做');
  await expect(line, saved);
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, source)));
  const xml = strFromU8(archive['word/document.xml']);
  const native = xml.match(/<w:p\b[^>]*w14:paraId="00004602"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(native, /首[\s\S]*?待恢复/u);
  await reopenSavedOffice(source, line);
  await expect(line, saved);
  await shot('docx-recovered-typing-reopened');
  record('paper-rejected-input', source, { at, next, pos, original, committed, rejected, saved, native });
  passed('DOCX-UI-029-stale-same-paragraph-typing-recovered');
}

export async function checkDocxPaperReflow(context) {
  const { evaluate, resize, until, mouseClick, shot, saveDocument, reopenSavedOffice, passed, project } = context;
  const { scenario, clickGlyph, text, expect, cursor, typing, status, history, record } = driver(context);
  await resize(1280, 920);
  await scenario(source);
  const lastLine = paragraph('12');
  const before = await text(lastLine);
  const point = await clickGlyph(lastLine, before.length - 1);
  const insert = 'Long visual line for the station inspection and cross-page caret. '.repeat(32);
  await typing(insert);
  const reflowed = before.slice(0, -1) + insert + before.slice(-1);
  await expect(lastLine, reflowed);
  const landed = await until(async () => {
    const observed = await cursor();
    return observed?.id === 'word:para:00004612' && observed.page >= 2 && observed.visible && observed;
  }, 'caret is visible in the reflowed section of the same paragraph');
  assert.equal(landed.offset, before.length - 1 + insert.length);
  await typing('继续');
  const expected = reflowed.slice(0, -1) + '继续' + reflowed.slice(-1);
  await expect(lastLine, expected);
  await shot('docx-cross-page-paper-caret');
  await mouseClick(action('撤销'));
  await expect(lastLine, reflowed);
  const undone = await cursor();
  assert.deepEqual(undone, landed);
  await mouseClick(action('重做'));
  await expect(lastLine, expected);
  const redone = await cursor();
  assert.equal(redone.id, landed.id);
  assert.equal(redone.offset, landed.offset + '继续'.length);
  assert.equal(redone.page, landed.page);
  assert.equal(redone.visible, true);
  const first = paragraph('03'), second = paragraph('02');
  const prior = { first: await text(first), second: await text(second), cursor: (await status()).cursor };
  const firstOffset = 'Break here: keep'.length;
  const secondOffset = 6;
  await clickGlyph(first, firstOffset);
  await evaluate(`(() => {
    const original = window.fetch;
    let resume;
    const barrier = new Promise(resolve => { resume = resolve });
    window.docxDeferredCommand = { held: false, release: resume };
    window.fetch = async (url, options) => {
      if (typeof options?.body !== 'string' || !options.body.includes('"action":"document.command"')) return original(url, options);
      window.fetch = original;
      const result = await original(url, options);
      window.docxDeferredCommand.held = true;
      await barrier;
      return result;
    };
  })()`);
  let newerCaret;
  try {
    await typing('old ');
    await until(() => evaluate('window.docxDeferredCommand.held'), 'the first real DOCX response is held before returning to the renderer');
    assert.equal((await status()).cursor, prior.cursor + 1);
    assert.equal(await text(first), prior.first);
    await clickGlyph(second, secondOffset);
    newerCaret = await cursor();
    assert.equal(newerCaret.offset, secondOffset);
    await typing('new ');
    await shot('docx-paper-new-target-before-old-response');
  } finally {
    await evaluate('window.docxDeferredCommand.release()');
  }
  const changed = {
    first: prior.first.slice(0, firstOffset) + 'old ' + prior.first.slice(firstOffset),
    second: prior.second.slice(0, secondOffset) + 'new ' + prior.second.slice(secondOffset),
  };
  await expect(first, changed.first);
  await expect(second, changed.second);
  assert.equal((await status()).cursor, prior.cursor + 2);
  const finalCaret = await cursor();
  assert.equal(finalCaret.id, newerCaret.id);
  assert.equal(finalCaret.offset, newerCaret.offset + 4);
  await history('撤销');
  await expect(second, prior.second);
  await expect(first, changed.first);
  await history('撤销');
  await expect(first, prior.first);
  await history('重做');
  await expect(first, changed.first);
  await history('重做');
  await expect(second, changed.second);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(xml, /<w:p\b[^>]*w14:paraId="00004603"[^>]*>[\s\S]*?old /u);
  assert.match(xml, /<w:p\b[^>]*w14:paraId="00004602"[^>]*>[\s\S]*?new /u);
  await reopenSavedOffice(source, lastLine);
  await expect(lastLine, expected);
  await expect(first, changed.first);
  await expect(second, changed.second);
  await shot('docx-paper-queued-targets-reopened');
  record('paper-reflow', source, { fixture: source, point, landed, undone, redone, length: insert.length, finalOffset: landed.offset + 2,
    queued: { prior, changed, newerCaret, finalCaret } });
  passed('DOCX-014-reflow-caret', 'DOCX-028-continuous-cross-page-input', 'DOCX-UI-029-delayed-command-keeps-new-paper-target');
}

export async function checkDocxPaperBox(context) {
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, text, expect, press, typing, cursor, status, record } = driver(context);
  await resize(1720, 920);
  await scenario(source);
  await clickGlyph(paragraph('03'), 4);
  await mouseClick(ribbon + ' [role=tab][aria-label="插入"]');
  const tool = action('插入文本框');
  const active = '.document-body[data-word-place-text-box]';
  const box = paper + ' .word-text-box-paragraph';
  const before = (await status()).cursor;
  await mouseClick(tool);
  await observe(active);
  await evaluate(`(() => {
    window.docxBoxEvents = [];
    for (const type of ['pointerdown','pointerup','pointercancel','lostpointercapture','blur','focus']) {
      window.addEventListener(type, event => docxBoxEvents.push({
        type, id: event.pointerId, tool: document.querySelector('.document-body')?.hasAttribute('data-word-place-text-box'),
        view: event.target?.nodeName, documentFocus: document.hasFocus()
      }), true);
    }
  })()`);
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".document-body[data-word-place-text-box]")'), 'cancel the paper placement tool');
  assert.equal((await status()).cursor, before);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await mouseClick(tool);
  try { await observe(active) }
  catch (error) {
    console.error(await evaluate(`({ events: window.docxBoxEvents, focused: document.activeElement?.outerHTML?.slice(0, 115),
      tab: document.querySelector('.document-ribbon [aria-selected=true]')?.getAttribute('aria-label') })`));
    throw error;
  }
  const at = await evaluate(`(() => {
    const page = document.querySelector('.document-body .office-page');
    const r = page.getBoundingClientRect();
    return { x: r.left + r.width * .62, y: r.top + r.height * .47 };
  })()`);
  const drag = { x: at.x + 128, y: at.y + 72 };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...drag, button: 'left', buttons: 1 });
  await observe('.word-text-box-placement');
  const preview = await evaluate(`(() => {
    const r = document.querySelector('.word-text-box-placement').getBoundingClientRect();
    return { x: r.x, y: r.y, width: r.width, height: r.height };
  })()`);
  assert.ok(Math.abs(preview.width - (drag.x - at.x)) < 1 && Math.abs(preview.height - (drag.y - at.y)) < 1);
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...drag, button: 'left', clickCount: 1 });
  try { await observe(box) }
  catch (error) {
    console.error('failed box', (await status()).cursor, await evaluate(`({
      notice: document.querySelector('#notice')?.innerText,
      boxes: document.querySelectorAll('.word-text-box').length,
      ghost: document.querySelector('.word-text-box-placement')?.outerHTML,
      events: window.docxBoxEvents,
    })`));
    await shot('docx-box-paper-placement-failure');
    throw error;
  }
  const inserted = await cursor();
  assert.ok(inserted?.id.includes('/paragraph/0'));
  await typing('直接填写');
  await expect(box, '直接填写');
  await mouseClick(action('撤销'));
  await expect(box, '');
  await mouseClick(action('撤销'));
  await until(() => evaluate('!document.querySelector(".word-text-box")'), 'undo removes the placed text box');
  await mouseClick(action('重做'));
  await observe(box);
  await mouseClick(action('重做'));
  await expect(box, '直接填写');
  const beforePaste = await status();
  const pastedInput = '格式粘贴';
  const formatted = '<span style="color:#963551;font-weight:bold">' + pastedInput + '</span>';
  await evaluate(`(() => {
    window.docxClipboardEvents = [];
    for (const type of ['keydown', 'paste', 'beforeinput', 'input']) document.addEventListener(type, event => {
      queueMicrotask(() => docxClipboardEvents.push({ type, key: event.key, input: event.inputType,
        prevented: event.defaultPrevented, target: event.target?.nodeName, paper: event.target?.hasAttribute?.('data-word-paper-editor'),
        direct: event.target?.hasAttribute?.('data-word-paper-text'), types: [...(event.clipboardData?.types ?? [])] }));
    }, true);
  })()`);
  await evaluate(`navigator.clipboard.write([new ClipboardItem({
    'text/plain': new Blob([${JSON.stringify(pastedInput)}], {type:'text/plain'}),
    'text/html': new Blob([${JSON.stringify(formatted)}], {type:'text/html'})
  })])`);
  const primary = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86,
    modifiers: primary, commands: ['paste'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86, modifiers: primary });
  const combined = '直接填写' + pastedInput;
  await expect(box, combined);
  await until(async () => (await status()).cursor === beforePaste.cursor + 1, 'pasting formatted text creates one history entry')
    .catch(async error => {
      console.error(await evaluate(`({ events: window.docxClipboardEvents, notice: document.querySelector('#notice')?.innerText })`));
      throw error;
    });
  const pastedStyle = () => evaluate(`(() => {
    const run = Array.from(document.querySelector(${JSON.stringify(box)}).querySelectorAll('span'))
      .findLast(node => node.textContent === ${JSON.stringify(pastedInput)});
    return [run.style.color, run.style.fontWeight];
  })()`);
  assert.deepEqual(await pastedStyle(), ['rgb(150, 53, 81)', 'bold']);
  await mouseClick(action('撤销'));
  try { await expect(box, '直接填写') }
  catch (error) {
    console.error({ beforePaste: beforePaste.cursor, afterUndo: (await status()).cursor, text: await text(box),
      notice: await evaluate('document.querySelector("#notice")?.innerText') });
    throw error;
  }
  await mouseClick(action('重做'));
  await expect(box, combined);
  await saveDocument();
  const content = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(content, /<wp:anchor\b[\s\S]*?<wp:positionH relativeFrom="page">[\s\S]*?<w:txbxContent>[\s\S]*?直接填写[\s\S]*?<\/w:txbxContent>/u);
  assert.match(content, /<w:txbxContent>[\s\S]*?<w:color w:val="963551"\/>[\s\S]*?格式粘贴[\s\S]*?<\/w:txbxContent>/u);
  await reopenSavedOffice(source, box);
  await expect(box, combined);
  assert.deepEqual(await pastedStyle(), ['rgb(150, 53, 81)', 'bold']);
  await shot('docx-box-paper-reopened');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await clickGlyph(paragraph('03'), 4);
  await mouseClick(ribbon + ' [role=tab][aria-label="插入"]');
  await mouseClick(tool);
  await observe(active);
  const defaultAt = await evaluate(`(() => {
    const rect = document.querySelector('.document-body .office-page').getBoundingClientRect();
    return { x: rect.left + rect.width * .28, y: rect.top + rect.height * .65 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...defaultAt, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...defaultAt, button: 'left', clickCount: 1 });
  const defaultTarget = await until(async () => {
    const point = await cursor();
    return point?.id.includes('/paragraph/') && point.id !== inserted.id && point.offset === 0 && point;
  }, 'default-size placement moves the caret inside the new box');
  const newBox = paper + ' [data-paragraph=' + JSON.stringify(defaultTarget.id) + ']';
  const defaultSize = await evaluate(`(() => {
    const rect = document.querySelector(${JSON.stringify(newBox)}).closest('.word-text-box').getBoundingClientRect();
    return [rect.width, rect.height];
  })()`);
  assert.ok(Math.abs(defaultSize[0] - 180 * 4 / 3) <= 1 && Math.abs(defaultSize[1] - 64 * 4 / 3) <= 1, JSON.stringify(defaultSize));
  await typing('单击放置');
  await expect(newBox, '单击放置');
  await mouseClick(action('撤销'));
  await expect(newBox, '');
  await mouseClick(action('撤销'));
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(newBox)})`), 'undo removes the default-size box');
  await mouseClick(action('重做'));
  await observe(newBox);
  await mouseClick(action('重做'));
  await expect(newBox, '单击放置');
  await saveDocument();
  await reopenSavedOffice(source, '.word-text-box');
  const allBoxes = await text(box);
  assert.ok(allBoxes.includes('直接填写格式粘贴') && allBoxes.includes('单击放置'));
  record('paper-box', source, { fixture: source, at, drag, preview, inserted, text: allBoxes, defaultAt, defaultSize });
  passed('DOCX-100-paper-placement-roundtrip');
}

export async function checkDocxPaperPicture(context) {
  const [fixture] = paperPictureFixtures;
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until, mousePoint, ui } = context;
  const { scenario, observe, press, status, record } = driver(context);
  await resize(1536, 960);
  await scenario(fixture);
  const picture = paper + ' [data-word-picture="1"]';
  await observe(picture + ' img');
  await until(() => evaluate(ui(picture + ' img') + '.naturalWidth > 0'), 'the authored inline picture is rendered');
  await evaluate(ui(picture) + '.scrollIntoView({block:"center"})');
  await mouseClick(picture);
  await observe(picture + '[data-selected]');
  const current = () => evaluate(`(() => {
    const node = ${ui(picture)};
    const rect = node.getBoundingClientRect();
    return { width: rect.width, height: rect.height, rotation: node.querySelector('.word-picture-surface').style.transform };
  })()`);
  const original = await current();
  const grip = picture + ' .word-picture-resize[data-word-resize="1,1"]';
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(picture + ' .word-picture-resize') + ').length'), 8);
  const handle = await mousePoint(grip);
  const baseline = (await status()).cursor;
  for (const selector of [grip, picture + ' .word-picture-rotate', picture + ' [data-word-resize="-1,0"]']) {
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await mousePoint(selector) });
    await until(() => evaluate(`${ui(selector)}.matches(':hover') && ${ui(picture)}.hasAttribute('data-selected')`),
      'moving between visible picture handles retains the object frame');
  }
  assert.equal((await status()).cursor, baseline);
  const sendDrag = async (start, end, cancel) => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
    if (cancel) await press('Escape', 'Escape', 27);
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
  };
  await sendDrag(handle, { x: handle.x + 31, y: handle.y + 22 }, true);
  assert.equal((await status()).cursor, baseline);
  assert.equal((await current()).width, original.width);
  await sendDrag(handle, { x: handle.x + 31, y: handle.y + 22 }, false);
  await until(async () => (await status()).cursor === baseline + 1, 'resizing commits a single picture edit');
  const resized = await until(async () => {
    const bounds = await current();
    return bounds.width > original.width + 16 && bounds;
  }, 'the inline picture grows on paper');
  await shot('docx-picture-eight-handles');
  await mouseClick(action('撤销'));
  await until(async () => Math.abs((await current()).width - original.width) < 1, 'undo restores original image dimensions');
  await mouseClick(action('重做'));
  await until(async () => Math.abs((await current()).width - resized.width) < 1, 'redo restores changed image dimensions');

  await evaluate(ui(picture) + '.scrollIntoView({block:"center"})');
  if (!await evaluate(ui(picture) + '.hasAttribute("data-selected")')) await mouseClick(picture);
  const rotate = picture + ' .word-picture-rotate';
  await observe(rotate);
  const rotationHandle = await mousePoint(rotate);
  const middle = () => evaluate(`(() => {
    const box = ${ui(picture + ' .word-picture-surface')}.getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  })()`);
  const resizeCursor = () => evaluate(`getComputedStyle(${ui(picture + ' [data-word-resize="0,-1"]')}).cursor`);
  const centre = await middle();
  const beforeCursor = await resizeCursor();
  const angle = 43 * Math.PI / 180;
  const x = rotationHandle.x - centre.x, y = rotationHandle.y - centre.y;
  const destination = { x: centre.x + x * Math.cos(angle) - y * Math.sin(angle), y: centre.y + x * Math.sin(angle) + y * Math.cos(angle) };
  const rotatePointer = (type, point, buttons) => call('Input.dispatchMouseEvent', {
    type, ...point, modifiers: 8, button: 'left', buttons, ...(type === 'mouseMoved' ? {} : { clickCount: 1 }),
  });
  await rotatePointer('mousePressed', rotationHandle, 1);
  await rotatePointer('mouseMoved', destination, 1);
  const angleValue = picture + ' .word-picture-angle-value:not([hidden])';
  await until(() => evaluate(`${ui(angleValue)}?.textContent === '45°'`), 'the native rotation snaps to 45 degrees and shows its angle');
  const during = { ...await middle(), cursor: await resizeCursor() };
  assert.ok(Math.hypot(during.x - centre.x, during.y - centre.y) <= 1);
  assert.equal(beforeCursor, 'ns-resize');
  assert.equal(during.cursor, 'nesw-resize');
  assert.equal((await status()).cursor, baseline + 1);
  await shot('docx-picture-rotation-snap-and-angle');
  await rotatePointer('mouseReleased', destination, 0);
  const rotated = await until(async () => {
    const bounds = await current();
    return (await status()).cursor === baseline + 2 && bounds.rotation.includes('45deg') && bounds;
  }, 'rotating changes the displayed image angle');
  assert.equal(await evaluate(`Boolean(${ui(angleValue)})`), false);
  assert.equal(await resizeCursor(), during.cursor);
  await mouseClick(action('撤销'));
  await until(async () => (await current()).rotation === original.rotation, 'undo restores the authored rotation');
  await mouseClick(action('重做'));
  await until(async () => (await current()).rotation === rotated.rotation, 'redo restores the new rotation');
  await shot('docx-picture-rotation');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  const xml = strFromU8(archive['word/document.xml']);
  assert.match(xml, /<wp:inline\b[\s\S]*?<a:xfrm rot="2700000"[\s\S]*?<\/wp:inline>/u);
  await reopenSavedOffice(fixture, picture);
  assert.equal((await current()).rotation, rotated.rotation);
  assert.ok(Math.abs((await current()).width - resized.width) < 1);
  await shot('docx-picture-edit-reopened');
  record('paper-picture', fixture, { fixture, original, resized, rotated, handle, rotationHandle, centre, during });
  passed('DOCX-076-eight-picture-handles', 'DOCX-077-picture-rotation-roundtrip');
}

export async function checkDocxPaperExistingBox(context) {
  const [fixture] = paperExistingBoxFixtures;
  const { evaluate, call, mouseClick, resize, until, shot, saveDocument, reopenSavedOffice, project, passed, ui, savedChecklistSamples } = context;
  const { scenario, observe, clickGlyph, typing, press, text, expect, status, history, cursor, record } = driver(context);
  const shape = paper + ' .word-text-box';
  const line = shape + ' .word-text-box-paragraph';
  const title = paper + ' p[data-paragraph]';
  const file = join(project, fixture);
  const before = unzipSync(readFileSync(file));
  const geometry = () => evaluate(`(() => {
    const box = ${ui(shape)};
    const frame = box.getBoundingClientRect();
    const page = box.closest('.office-page');
    const root = page.getBoundingClientRect();
    const units = page.offsetWidth / root.width;
    return { x: (frame.left - root.left) * units, y: (frame.top - root.top) * units, w: frame.width * units, h: frame.height * units,
      anchor: box.dataset.wordFloatingAnchor };
  })()`);
  const compare = (a, b) => a.anchor === b.anchor && ['x', 'y', 'w', 'h'].every(key => Math.abs(a[key] - b[key]) <= 1);
  const waitGeometry = target => until(async () => compare(await geometry(), target), 'the text box returns to its expected paper footprint');
  const pointer = (type, at, buttons) => call('Input.dispatchMouseEvent', { type, ...at, buttons, button: 'left',
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const border = async () => evaluate(`(() => {
    const box = ${ui(shape)};
    box.scrollIntoView({ block: 'center' });
    const bounds = box.getBoundingClientRect();
    return [1, 3, 5].map(distance => ({ x: bounds.left + bounds.width / 2, y: bounds.top + distance }))
      .find(at => document.elementFromPoint(at.x, at.y)?.closest('.word-text-box') === box
        && !document.elementFromPoint(at.x, at.y).closest('.word-text-box-story'));
  })()`);
  await resize(1510, 920);
  await scenario(fixture);
  await observe(line);
  const original = await text(line);
  const basis = await status();
  const old = await geometry();
  const drag = async cancel => {
    const from = await until(border, 'the rendered outline exposes a point outside the editable text');
    const to = { x: from.x + 32, y: from.y + 24 };
    await pointer('mousePressed', from, 1);
    await pointer('mouseMoved', to, 1);
    await observe('.word-floating-drag-ghost');
    const preview = await evaluate(`(() => {
      const ghost = document.querySelector('.word-floating-drag-ghost').getBoundingClientRect();
      const page = ${ui(shape)}.closest('.office-page');
      const rect = page.getBoundingClientRect();
      const units = page.offsetWidth / rect.width;
      return { x: (ghost.left - rect.left) * units, y: (ghost.top - rect.top) * units };
    })()`);
    if (cancel) await press('Escape', 'Escape', 27);
    else await shot('docx-vendor-text-box-border-move');
    await pointer('mouseReleased', to, 0);
    return { from, to, preview };
  };
  await drag(true);
  await waitGeometry(old);
  assert.equal((await status()).cursor, basis.cursor);
  const moved = await drag(false);
  const located = await until(async () => {
    const current = await geometry();
    return Math.abs(current.x - moved.preview.x) <= 1 && Math.abs(current.y - moved.preview.y) <= 1 && current;
  }, 'moving the outline changes the native anchor offsets and matches the ghost');
  assert.equal(located.anchor, old.anchor);
  await expect(line, original);
  await history('撤销');
  await waitGeometry(old);
  await history('重做');
  await waitGeometry(located);

  await clickGlyph(line, 4);
  await observe(shape + '[data-word-text-edit]');
  const edited = original.slice(0, 4) + '内' + original.slice(4);
  await typing('内');
  await expect(line, edited);
  await history('撤销');
  await expect(line, original);
  await history('重做');
  await expect(line, edited);
  await press('Backspace', 'Backspace', 8);
  await expect(line, original);
  await waitGeometry(located);
  await history('撤销');
  await expect(line, edited);
  await history('重做');
  await expect(line, original);
  await history('撤销');
  await expect(line, edited);
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['word/styles.xml'], before['word/styles.xml']);
  const xml = strFromU8(saved['word/document.xml']);
  assert.match(xml, /<wps:wsp[\s\S]*?内[\s\S]*?<\/wps:wsp>/u);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-98-text-box-edited.docx'));
  await reopenSavedOffice(fixture, line);
  await expect(line, edited);
  await waitGeometry(located);
  await shot('docx-vendor-text-box-move-and-text-reopened');

  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe('.document-body[data-word-paper-editor]');
  await clickGlyph(line, 7);
  await observe(shape + '[data-word-text-edit]');
  await press('Escape', 'Escape', 27);
  await observe(shape + '[data-selected]');
  await until(() => evaluate(`!${ui(shape)}.hasAttribute('data-word-text-edit')
    && (document.activeElement === ${ui(shape)} || document.activeElement.matches('.document-body[data-word-paper-editor]'))`),
  'Escape leaves keyboard input on the selected object or its document focus host').catch(async error => {
    console.error(await evaluate('document.activeElement?.outerHTML.slice(0, 240)'));
    throw error;
  });
  const owner = await evaluate(ui(line) + '.dataset.paragraph');
  const beforeReenter = (await status()).cursor;
  await press('Enter', 'Enter', 13);
  await observe(shape + '[data-word-text-edit]');
  await until(async () => {
    const caret = await cursor();
    return caret?.id === owner && caret.offset === 0;
  }, 'Enter reenters the selected text box at its first character').catch(async error => {
    console.error({ owner, caret: await cursor(), state: await evaluate(`(() => {
      const focus = getSelection().focusNode;
      return {
        active: document.activeElement?.className,
        focus: focus?.textContent?.slice(0, 90),
        offset: getSelection().focusOffset,
        text: ${ui(line)}?.outerHTML.slice(0, 450),
      };
    })()`) });
    await shot('docx-vendor-text-box-enter-diagnostic');
    throw error;
  });
  assert.equal((await status()).cursor, beforeReenter);
  await shot('docx-vendor-text-box-enter-from-keyboard');
  await press('Escape', 'Escape', 27);
  await observe(shape + '[data-selected]');
  const removed = () => until(() => evaluate(`!${ui(shape)}`), 'Delete after the focus returned to the outline removes the drawing');
  await press('Delete', 'Delete', 46);
  await removed();
  await history('撤销');
  await expect(line, edited);
  await waitGeometry(located);
  await history('重做');
  await removed();
  await saveDocument();
  const discarded = strFromU8(unzipSync(readFileSync(file))['word/document.xml']);
  assert.doesNotMatch(discarded, /<wps:wsp\b/u);
  await reopenSavedOffice(fixture, title);
  await removed();
  await shot('docx-vendor-text-box-deleted-after-escape-reopened');
  record('paper-existing-box', fixture, { original, edited, old, moved, located });
  passed('DOCX-084-drag-border-text-edit-escape-object-delete-with-roundtrip', 'DOCX-UI-026-enter-selected-text-box-and-escape');
}

export async function checkDocxPaperLinkedBox(context) {
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed } = context;
  const { scenario, observe, clickGlyph, typing, text, expect, cursor, status, record } = driver(context);
  await resize(1550, 960);
  await scenario(linkedBoxes);
  const first = paper + ' [data-text-box-story="7"][data-text-box-sequence="0"]';
  const continuation = paper + ' [data-text-box-story="7"][data-text-box-sequence="1"]';
  const words = '[data-paragraph]';
  await observe(continuation + ' ' + words);
  const data = await evaluate(`(() => {
    const box = document.querySelector(${JSON.stringify(continuation)});
    const run = Array.from(box.querySelectorAll(${JSON.stringify(words)})).find(node => node.textContent.length >= 8);
    return { id: run.dataset.paragraph, fragment: Number(run.dataset.wordFragmentStart || 0),
      text: run.textContent, sequence: box.dataset.textBoxSequence };
  })()`);
  assert.match(data.id, /^71\/paragraph\//u);
  const local = continuation + ' [data-paragraph=' + JSON.stringify(data.id) + ']';
  const before = await text(first);
  const initial = await status();
  await clickGlyph(local, 6);
  assert.equal((await cursor()).offset, data.fragment + 6);
  await typing('续框');
  const expected = data.text.slice(0, 6) + '续框' + data.text.slice(6);
  await expect(local, expected);
  assert.equal((await status()).cursor, initial.cursor + 1);
  assert.equal(await text(first), before);
  await mouseClick(action('撤销'));
  await expect(local, data.text);
  await mouseClick(action('重做'));
  await expect(local, expected);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, linkedBoxes)))['word/document.xml']);
  assert.match(xml, /<wps:txbx id="7">[\s\S]*?续框[\s\S]*?<\/wps:txbx>/u);
  assert.match(xml, /<wps:linkedTxbx id="7" seq="1"\s*\/>/u);
  await reopenSavedOffice(linkedBoxes, continuation);
  const painted = await text(continuation);
  assert.ok(painted.includes(expected));
  assert.equal(await text(first), before);
  await shot('docx-linked-box-paper-reopened');
  record('paper-linked-box', linkedBoxes, { fixture: linkedBoxes, data, expected });
  passed('DOCX-084-linked-text-box-continuation-roundtrip');
}

export async function checkDocxPaperCrop(context) {
  const [fixture] = paperPictureFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, press, status, record } = driver(context);
  const picture = paper + ' [data-word-picture="1"]';
  const crop = picture + ' .word-picture-crop-box';
  const right = crop + ' [data-word-crop-handle="right"]';
  const pan = crop + ' [aria-label="移动裁剪范围"]';
  const width = selector => evaluate(`document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect().width`);
  const drag = async (selector, delta) => {
    const start = await mousePoint(selector);
    const end = { x: start.x + delta, y: start.y };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
    return { start, end };
  };
  await resize(1520, 960);
  await scenario(fixture);
  await observe(picture + ' img');
  await mouseClick(picture);
  const original = await width(picture);
  const initial = await status();
  await mouseClick(action('裁剪图片'));
  await observe(right);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(picture + ' .word-picture-handles')}).getClientRects().length`), 0);
  const old = await width(crop);
  const cancelled = await drag(right, -26);
  await until(async () => await width(crop) < old - 10, 'the screenshot stage previews the crop in place');
  await shot('docx-image-crop-preview');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(crop)})`), 'cancel removes the crop stage');
  assert.equal((await status()).cursor, initial.cursor);
  assert.equal(await width(picture), original);
  await observe(action('裁剪图片'));
  await mouseClick(action('裁剪图片'));
  await observe(right);
  const applied = await drag(right, -32);
  await until(async () => await width(crop) < old - 17, 'the real crop handle moves the selected image boundary');
  const box = () => evaluate(`(() => {
    const rect = document.querySelector(${JSON.stringify(crop)}).getBoundingClientRect();
    return { left: rect.left, width: rect.width };
  })()`);
  const beforePan = await box();
  const panned = await drag(pan, -12);
  const afterPan = await box();
  assert.ok(afterPan.left > beforePan.left + 8);
  assert.ok(Math.abs(afterPan.width - beforePan.width) < .5);
  await shot('docx-image-crop-panned');
  await press('Enter', 'Enter', 13);
  const cropped = await until(async () => {
    const size = await width(picture);
    return size < original - 10 && size;
  }, 'Enter writes the crop to the native image');
  await mouseClick(action('撤销'));
  await until(async () => await width(picture) === original, 'undo restores the original image and boundary');
  await mouseClick(action('重做'));
  await until(async () => await width(picture) === cropped, 'redo restores the cropped dimensions');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const image = xml.match(/<wp:inline\b[\s\S]*?<\/wp:inline>/u)?.[0];
  assert.match(image, /<a:srcRect\b[^>]* l="[1-9]\d*"/u);
  assert.match(image, /<a:srcRect\b[^>]* r="[1-9]\d*"/u);
  await reopenSavedOffice(fixture, picture);
  assert.ok(Math.abs(await width(picture) - cropped) < 1);
  await shot('docx-image-crop-reopened');
  record('paper-crop', fixture, { fixture, original, cropped, cancelled, applied, beforePan, panned, afterPan });
  passed('DOCX-082-picture-crop-preview-cancel-history-roundtrip');
}

export async function checkDocxPaperShapeHits(context) {
  const [rotated, connector] = paperShapeHitFixtures;
  const { evaluate, call, resize, until, toggleMax, shot, project, passed, ui } = context;
  const { scenario, status, observe, record } = driver(context);
  await resize(1500, 960);
  const initialFiles = paperShapeHitFixtures.map(name => readFileSync(join(project, name)));
  const selected = () => evaluate('document.querySelector("[data-word-native-shape][data-selected]")?.dataset.wordNativeShape');
  const style = selector => evaluate(`getComputedStyle(${ui(selector)}).outlineStyle`);
  const send = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, x: point.x, y: point.y, buttons,
    button: type === 'mouseMoved' ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const click = async point => { await send('mousePressed', point, 1); await send('mouseReleased', point, 0) };
  const points = (shape, filled) => evaluate(`(() => {
    const frame = ${ui(shape)};
    const path = frame.querySelector('svg path');
    const matrix = path.getScreenCTM();
    const inverse = matrix.inverse();
    const rect = frame.getBoundingClientRect();
    const toPoint = p => ({ x: p.x, y: p.y });
    const atPoint = p => document.elementFromPoint(p.x, p.y);
    const onShape = p => atPoint(p)?.closest('[data-word-native-shape]') === frame;
    let interior, blank;
    const test = p => path.isPointInFill(p) || path.isPointInStroke(p);
    for (let y = rect.top + 5; y < rect.bottom - 4; y += 4) for (let x = rect.left + 5; x < rect.right - 4; x += 4) {
      const p = new DOMPoint(x, y);
      const local = p.matrixTransform(inverse);
      if (!interior && ${filled} && path.isPointInFill(local) && onShape(p)) interior = toPoint(p);
      if (!blank && !test(local) && !atPoint(p)?.closest('[data-word-native-shape],[data-word-picture],button')
        && atPoint(p)?.closest('.office-page')) blank = toPoint(p);
    }
    let stroke;
    for (const fraction of [.41,.48,.56,.63,.25,.75]) {
      const p = path.getPointAtLength(path.getTotalLength() * fraction).matrixTransform(matrix);
      if (onShape(p)) { stroke = toPoint(p); break }
    }
    return { interior, blank, stroke, fill: getComputedStyle(path).fill, rotation: frame.style.transform,
      dpr: devicePixelRatio, rect: rect.toJSON() };
  })()`);
  const inspection = async (id, filled) => {
    const shape = paper + ' [data-word-native-shape=' + JSON.stringify(id) + ']';
    await observe(shape + ' svg path');
    await evaluate(`${ui(shape)}.scrollIntoView({ block: 'center' })`);
    const pixels = await until(async () => {
      const hit = await points(shape, filled);
      return hit.blank && (filled ? hit.interior : hit.stroke) && hit;
    }, 'project both a painted and an empty point in the native drawing bounds');
    const painted = filled ? pixels.interior : pixels.stroke;
    assert.equal(await style(shape), 'none');
    await send('mouseMoved', painted, 0);
    await until(async () => await style(shape) === 'dashed', 'hover over the native SVG geometry paints its outline');
    assert.equal(await selected(), undefined);
    await click(painted);
    await until(async () => await selected() === id && await style(shape) === 'solid', 'the painted geometry selects precisely its own shape');
    await shot(filled ? 'docx-rotated-native-shape-hit' : 'docx-unfilled-connector-stroke-hit');
    await send('mouseMoved', pixels.blank, 0);
    await click(pixels.blank);
    await until(async () => await selected() === undefined && await style(shape) === 'none', 'clicking inside the empty bounds clears the drawing and its outline');
    return pixels;
  };
  await scenario(rotated);
  const first = await status();
  const tilted = await inspection('971', true);
  assert.match(tilted.rotation, /rotate\(15deg\)/u);
  const viewport = await evaluate('({ width: innerWidth, height: innerHeight })');
  await call('Emulation.setDeviceMetricsOverride', { ...viewport, deviceScaleFactor: 1.25, mobile: false });
  const fractional = await inspection('971', true);
  assert.equal(fractional.dpr, 1.25);
  assert.ok(Math.hypot(fractional.interior.x - tilted.interior.x, fractional.interior.y - tilted.interior.y) <= 1);
  await call('Emulation.clearDeviceMetricsOverride');
  assert.equal((await status()).cursor, first.cursor);
  assert.deepEqual(readFileSync(join(project, rotated)), initialFiles[0]);
  await toggleMax(false);
  await scenario(connector);
  const second = await status();
  const unfilled = await inspection('903', false);
  assert.equal(unfilled.fill, 'none');
  assert.equal((await status()).cursor, second.cursor);
  assert.deepEqual(readFileSync(join(project, connector)), initialFiles[1]);
  record('paper-native-shape-hit-pixels', undefined, { rotated, connector, tilted, fractional, unfilled });
  passed('DOCX-075-native-rotated-fill-and-unfilled-stroke-hit', 'DOCX-UI-003-vector-hover-and-leave-paint');
}

export async function checkDocxPaperShapeBox(context) {
  const [fixture] = paperShapeHitFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until,
    host, activeDocument } = context;
  const { scenario, observe, status, history, press, record } = driver(context);
  const member = '[data-word-group-member]';
  const chosen = () => evaluate(`[...document.querySelectorAll('${member}[data-word-group-selected]')]
    .map(node => [node.dataset.wordGroupMember, parseFloat(node.style.left)]).sort((a, b) => a[0].localeCompare(b[0]))`);
  const geometry = ids => evaluate(`[...document.querySelectorAll(${JSON.stringify(member)})]
    .filter(node => ${JSON.stringify(ids)}.includes(node.dataset.wordGroupMember))
    .map(node => [node.dataset.wordGroupMember, ...['left','top','width','height'].map(key =>
      key === 'width' ? node.offsetWidth : key === 'height' ? node.offsetHeight : parseFloat(node.style[key]))])
    .sort((a,b) => a[0].localeCompare(b[0]))`);
  const witness = async (ids, expected, label) => until(async () => {
    const measured = await geometry(ids);
    return measured.length === ids.length && expected(measured) && measured;
  }, label);
  const tool = action('框选对象');
  const outline = '.word-group-selection-outline';
  const ghost = '.word-group-box-preview';
  const native = () => strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const groupCount = xml => [...xml.matchAll(/<wpg:wgp\b/gu)].length;
  await resize(1530, 965);
  await scenario(fixture);
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  const baseline = (await status()).cursor;
  const before = groupCount(native());
  await mouseClick(tool);
  await observe('.document-body[data-word-object-box]');
  const group = await until(() => evaluate(`(() => {
    const groups = new Map();
    for (const node of document.querySelectorAll(${JSON.stringify(member)})) {
      const page = node.closest('[data-document-page]');
      const key = page.dataset.documentPage + '/' + node.dataset.wordGroupLayer;
      groups.set(key, [...groups.get(key) ?? [], node]);
    }
    const targets = [...groups.values()].find(nodes => nodes.length >= 2);
    if (!targets) return;
    const root = document.querySelector('.document-body');
    const view = root.getBoundingClientRect();
    const center = targets[0].getBoundingClientRect().top;
    root.scrollTop += center - (view.top + 85);
    const bounds = targets.map(node => node.getBoundingClientRect());
    const from = { x: Math.min(...bounds.map(box => box.left)) - 8, y: Math.min(...bounds.map(box => box.top)) - 8 };
    const to = { x: Math.max(...bounds.map(box => box.right)) + 8, y: Math.max(...bounds.map(box => box.bottom)) + 8 };
    if (from.y <= view.top || to.y >= view.bottom) return;
    return { from, to, ids: targets.map(node => node.dataset.wordGroupMember).sort() };
  })()`), 'a native compatible group fits the reachable paper rectangle');
  const drag = async () => {
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...group.from, button:'left', buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...group.to, button:'left', buttons:1 });
    await observe(ghost);
  };
  const up = () => call('Input.dispatchMouseEvent', { type:'mouseReleased', ...group.to, button:'left', clickCount:1 });
  const memberAt = async (id, modifiers) => {
    const point = await evaluate(`(() => {
      const frame = document.querySelector('[data-word-group-member="' + ${JSON.stringify(id)} + '"]');
      const box = frame.getBoundingClientRect();
      for (let x = box.left + 11; x < box.right - 8; x += 5) for (let y = box.top + 11; y < box.bottom - 8; y += 5) {
        const hit = document.elementFromPoint(x, y);
        if (hit?.closest('[data-word-group-member]') === frame && !hit.closest('button')) return {x, y};
      }
    })()`);
    assert.ok(point);
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...point, button:'left', modifiers, buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...point, button:'left', modifiers, clickCount:1 });
  };
  await drag();
  await press('Escape', 'Escape', 27);
  await up();
  assert.deepEqual(await chosen(), []);
  assert.equal((await status()).cursor, baseline);
  await memberAt(group.ids[0], 0);
  await memberAt(group.ids[1], process.platform === 'darwin' ? 4 : 2);
  await memberAt(group.ids[2], 8);
  await until(async () => JSON.stringify((await chosen()).map(([id]) => id)) === JSON.stringify(group.ids),
    'the platform modifier and Shift extend the selected native object IDs').catch(async error => {
    console.error({ chosen: await chosen(), expected: group.ids });
    await shot('docx-object-additive-selection-diagnostic');
    throw error;
  });
  await press('Escape', 'Escape', 27);
  await until(async () => (await chosen()).length === 0, 'Escape clears the additive selection');
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  await mouseClick(tool);
  await drag();
  await shot('docx-object-rectangle-drag');
  await up();
  await observe(outline);
  const picked = await chosen();
  assert.deepEqual(picked.map(([id]) => id), group.ids);
  assert.equal((await status()).cursor, baseline);
  await shot('docx-object-multiple-outlines');
  const transform = async (mode, change, cancel = false) => {
    const point = await mousePoint(outline + ' [data-word-group-transform=' + JSON.stringify(mode) + ']');
    const target = { x: point.x + change.x, y: point.y + change.y };
    const before = (await status()).cursor;
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...point, button:'left', buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...target, button:'left', buttons:1 });
    await observe('.word-group-transform-preview');
    assert.equal((await status()).cursor, before);
    if (cancel) await press('Escape', 'Escape', 27);
    await shot('docx-selected-object-' + mode + (cancel ? '-cancelled' : '-preview'));
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...target, button:'left', clickCount:1 });
    await until(async () => (await status()).cursor === before + (cancel ? 0 : 1), 'the multi-object transform uses one native write');
  };
  const originals = await geometry(group.ids);
  await transform('move', { x:21, y:17 }, true);
  assert.deepEqual(await geometry(group.ids), originals);
  await transform('move', { x:21, y:17 });
  const moved = await witness(group.ids, measured => measured.every(([id,x,y], index) => id === originals[index][0]
    && Math.abs(x - originals[index][1] - 21) < 1 && Math.abs(y - originals[index][2] - 17) < 1), 'all objects move together while keeping IDs');
  await history('撤销');
  await witness(group.ids, measured => JSON.stringify(measured) === JSON.stringify(originals), 'undo the group move');
  await history('重做');
  await witness(group.ids, measured => JSON.stringify(measured) === JSON.stringify(moved), 'redo the group move');
  await transform('resize', { x:38, y:24 });
  const resized = await witness(group.ids, measured => measured.every((row, index) => row[3] > moved[index][3] && row[4] > moved[index][4]),
    'the selected shapes and picture scale in one shared frame');
  await history('撤销');
  await witness(group.ids, measured => JSON.stringify(measured) === JSON.stringify(moved), 'undo the selected-object scale');
  await history('重做');
  await witness(group.ids, measured => JSON.stringify(measured) === JSON.stringify(resized), 'redo the selected-object scale');
  const beforeAlign = await chosen();
  const alignment = action('左对齐所选对象');
  await mouseClick(alignment);
  const aligned = await until(async () => {
    const values = await chosen();
    return values.length === beforeAlign.length && values.every(([, x]) => Math.abs(x - values[0][1]) < .3) && values;
  }, 'alignment keeps the same selected native object IDs and coordinates');
  await history('撤销');
  await until(async () => JSON.stringify(await chosen()) === JSON.stringify(beforeAlign), 'undo restores the original selected geometry');
  await history('重做');
  await until(async () => JSON.stringify(await chosen()) === JSON.stringify(aligned), 'redo restores all the aligned objects');
  await mouseClick(action('组合') + ':not(:disabled)');
  const groupFrame = '[data-word-group-kind="shape-group"]';
  const grouped = await until(() => evaluate(`[...document.querySelectorAll(${JSON.stringify(groupFrame)})]
    .find(node => !${JSON.stringify(group.ids)}.includes(node.dataset.wordGroupMember) && parseFloat(node.style.left) === ${aligned[0][1]})
    ?.dataset.wordGroupMember`), 'grouping writes the newly placed object containing the selected children');
  const groupSelector = groupFrame + '[data-word-group-member=' + JSON.stringify(grouped) + ']';
  await history('撤销');
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(groupSelector)})`), 'undo removes the native group, restoring its children');
  await history('重做');
  await observe(groupSelector);
  const nativeGroup = async () => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' });
    return content.word.blocks.flatMap(block => (block.runs ?? []).map(run => run.image))
      .find(image => image?.drawingId === grouped && image.drawingKind === 'shape-group');
  };
  const parts = (await nativeGroup()).group.items[0].items;
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  await mouseClick(action('选择窗格'));
  const pane = '.office-properties .word-object-pane';
  const row = pane + ' [data-word-object=' + JSON.stringify(grouped) + ']';
  await observe(row);
  await mouseClick(row + ' .word-object-name');
  await observe(row + '[data-word-object-active="true"]');
  await observe(groupSelector + '[data-word-group-selected]');
  await mouseClick('.office-properties button[aria-label="关闭窗格"]');
  const groupSize = await geometry([grouped]);
  await transform('resize', { x:22, y:16 });
  const groupScaled = await witness([grouped], measured => measured[0][3] > groupSize[0][3] && measured[0][4] > groupSize[0][4],
    'the newly formed group exposes its own resize frame');
  assert.deepEqual((await nativeGroup()).group.items[0].items, parts);
  await history('撤销');
  await witness([grouped], measured => JSON.stringify(measured) === JSON.stringify(groupSize), 'undo restores the original group viewport');
  await history('重做');
  await witness([grouped], measured => JSON.stringify(measured) === JSON.stringify(groupScaled), 'redo restores the resized native group');
  await saveDocument();
  assert.equal(groupCount(native()), before + 1);
  assert.match(native(), new RegExp('<wp:docPr id="' + grouped + '"[\\s\\S]*?<wpg:wgp\\b', 'u'));
  await reopenSavedOffice(fixture, '.office-page');
  await observe('[data-word-shape-group=' + JSON.stringify(grouped) + ']');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(groupSelector);
  assert.deepEqual(await geometry([grouped]), groupScaled);
  assert.deepEqual((await nativeGroup()).group.items[0].items, parts);
  await shot('docx-group-selection-native-reopened');
  record('paper-object-box', fixture, { fixture, group, picked, originals, moved, resized, aligned, grouped, groupSize, groupScaled });
  passed('DOCX-085-additive-rectangle-move-resize-align-group-native-history');
}

export async function checkDocxPaperShapeTransform(context) {
  const [fixture, connector] = paperShapeHitFixtures;
  const { evaluate, call, resize, mousePoint, project, saveDocument, reopenSavedOffice, shot, toggleMax, until, ui, passed } = context;
  const { scenario, observe, history, press, status, record } = driver(context);
  const shape = paper + ' [data-word-native-shape="971"]';
  const resizeHandle = shape + ' [data-word-resize="1,1"]';
  const rotationHandle = shape + ' .word-picture-rotate';
  const read = () => evaluate(`(() => {
    const node = ${ui(shape)};
    const paper = node.closest('.office-page').getBoundingClientRect();
    const drawn = node.getBoundingClientRect();
    return { width: parseFloat(node.style.width), height: parseFloat(node.style.height), angle: node.style.transform,
      x: drawn.left + drawn.width / 2 - paper.left, y: drawn.top + drawn.height / 2 - paper.top,
      centre: { x: drawn.left + drawn.width / 2, y: drawn.top + drawn.height / 2 }, anchor: node.dataset.wordFloatingAnchor };
  })()`);
  const pointer = (type, at, buttons, modifiers = 0) => call('Input.dispatchMouseEvent', { type, ...at, buttons, modifiers,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const select = async () => {
    await evaluate(`${ui(shape)}.scrollIntoView({ block: 'center' })`);
    const hit = await evaluate(`(() => {
      const node = ${ui(shape)};
      const bounds = node.getBoundingClientRect();
      for (let x = bounds.left + 8; x < bounds.right - 4; x += 4) for (let y = bounds.top + 8; y < bounds.bottom - 4; y += 4) {
        if (document.elementFromPoint(x,y)?.closest('[data-word-native-shape]') === node) return { x,y };
      }
    })()`);
    assert.ok(hit);
    await pointer('mousePressed', hit, 1);
    await pointer('mouseReleased', hit, 0);
    await observe(shape + '[data-selected]');
  };
  await resize(1500, 940);
  await scenario(fixture);
  await select();
  const baseline = await status();
  assert.equal(await evaluate(`${ui(shape)}.querySelectorAll('[data-word-resize]').length`), 8);
  await observe(rotationHandle);
  const original = await read();
  await evaluate(`window.originalShapeFrame = ${ui(shape)}`);
  const grip = await mousePoint(resizeHandle);
  const end = { x: grip.x + 21, y: grip.y + 18 };
  const centred = 8 | (process.platform === 'darwin' ? 4 : 2);
  await pointer('mousePressed', grip, 1, centred);
  await pointer('mouseMoved', end, 1, centred);
  const preview = await until(async () => {
    const value = await read();
    return value.width > original.width + 8 && value;
  }, 'the eight controls resize the actual rotated shape');
  assert.ok(Math.hypot(preview.x - original.x, preview.y - original.y) < 1);
  await shot('docx-rotated-native-shape-centred-preview');
  await press('Escape', 'Escape', 27);
  await pointer('mouseReleased', end, 0, centred);
  assert.equal((await read()).width, original.width);
  assert.equal((await status()).cursor, baseline.cursor);
  await pointer('mousePressed', grip, 1, centred);
  await pointer('mouseMoved', end, 1, centred);
  await pointer('mouseReleased', end, 0, centred);
  const accepted = await until(async () => {
    const value = await read();
    return (await status()).cursor === baseline.cursor + 1 && Math.abs(value.width - preview.width) < .5
      && !await evaluate('window.originalShapeFrame.isConnected') && value;
  }, 'the planned shape dimensions are applied as one native edit');
  assert.equal(accepted.anchor, original.anchor);
  assert.ok(Math.hypot(accepted.x - preview.x, accepted.y - preview.y) < 2);
  await history('撤销');
  await until(async () => (await read()).width === original.width, 'undo restores the native shape dimensions');
  await history('重做');
  await until(async () => Math.abs((await read()).width - accepted.width) < .01, 'redo restores the accepted native shape dimensions');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  const xml = strFromU8(archive['word/document.xml']);
  const shapeXml = [...xml.matchAll(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/gu)].find(match => /<wp:docPr id="971"/u.test(match[0]))?.[0];
  assert.ok(shapeXml);
  const extent = shapeXml.match(/<wp:extent cx="(\d+)" cy="(\d+)"/u);
  assert.ok(extent);
  assert.ok(Math.abs(Number(extent[1]) / 12_700 - accepted.width) < .1);
  assert.ok(Math.abs(Number(extent[2]) / 12_700 - accepted.height) < .1);
  assert.ok(shapeXml.includes('<a:ext cx="' + extent[1] + '" cy="' + extent[2] + '"'));
  assert.match(shapeXml, /<a:xfrm rot="900000"/u);
  await reopenSavedOffice(fixture, shape);
  const recovered = await read();
  assert.equal(recovered.width, Math.round(Number(extent[1]) * 10 / 12_700) / 10);
  assert.equal(recovered.angle, accepted.angle);
  assert.ok(Math.hypot(recovered.x - accepted.x, recovered.y - accepted.y) < 2);
  assert.equal(await evaluate(`Boolean(${ui(resizeHandle)})`), false);
  await shot('docx-rotated-native-shape-roundtrip');
  record('paper-shape-transform', fixture, { original, preview, accepted, recovered, extent: extent.slice(1).map(Number) });
  await toggleMax(false);
  await scenario(connector);
  const wire = paper + ' [data-word-native-shape="903"]';
  assert.equal(await evaluate(`Boolean(${ui(wire + ' .word-picture-handles')})`), false);
  passed('DOCX-075-native-shape-frame-and-allowed-handles', 'DOCX-076-native-shape-centred-resize-roundtrip');
}

export async function checkDocxPaperShapeAdjustment(context) {
  const [fixture] = paperShapeAdjustmentFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, until, passed } = context;
  const { scenario, press, status, record } = driver(context);
  const shape = id => paper + ' [data-word-native-shape=' + JSON.stringify(id) + ']';
  const outline = id => shape(id) + ' svg path';
  const editorHandle = (id, index) => shape(id) + '[data-selected] [data-word-shape-adjustment=' + JSON.stringify(String(index)) + ']';
  const native = () => unzipSync(readFileSync(join(project, fixture)));
  const geometry = id => evaluate(`[...document.querySelectorAll(${JSON.stringify(outline(id))})].map(path => [path.getAttribute('d'), getComputedStyle(path).fill, getComputedStyle(path).stroke])`);
  const pointer = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const select = async id => {
    await evaluate(`document.querySelector(${JSON.stringify(shape(id))}).scrollIntoView({block:'center'})`);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    const point = await evaluate(`(() => {
      const node = document.querySelector(${JSON.stringify(shape(id))});
      const box = node.getBoundingClientRect();
      for (let x = box.left + 6; x < box.right - 4; x += 5) for (let y = box.top + 6; y < box.bottom - 4; y += 5) {
        if (document.elementFromPoint(x,y)?.closest('[data-word-native-shape]') === node) return { x,y };
      }
    })()`);
    assert.ok(point);
    await pointer('mousePressed', point, 1);
    await pointer('mouseReleased', point, 0);
    await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(editorHandle(id, 0))}))`), 'the native adjustment handles appear only when the shape is selected');
  };
  const equal = (id, expected) => until(async () => JSON.stringify(await geometry(id)) === JSON.stringify(expected), 'the original DrawingML path is projected');
  await resize(1536, 965);
  await scenario(fixture);
  const original = native();
  const before = await geometry('921');
  const initial = (await status()).cursor;
  await select('921');
  const handle = editorHandle('921', 0);
  const start = await mousePoint(handle);
  const end = { x: start.x + 24, y: start.y };
  const drag = async (cancel) => {
    await pointer('mousePressed', start, 1);
    await pointer('mouseMoved', end, 1);
    const preview = await until(async () => {
      const path = await geometry('921');
      return path[0][0] !== before[0][0] && path;
    }, 'moving the diamond updates the actual geometry path');
    assert.equal((await status()).cursor, initial);
    if (cancel) await press('Escape','Escape',27);
    else await shot('docx-custom-shape-adjustment-preview');
    await pointer('mouseReleased', end, 0);
    return preview;
  };
  await drag(true);
  await equal('921', before);
  assert.equal((await status()).cursor, initial);
  const expected = await drag(false);
  await equal('921', expected);
  assert.deepEqual(expected.map(path => path.slice(1)), before.map(path => path.slice(1)));
  assert.equal((await status()).cursor, initial + 1);
  await mouseClick(action('撤销'));
  await equal('921', before);
  await mouseClick(action('重做'));
  await equal('921', expected);
  const preset = await geometry('920');
  await select('920');
  const presetControl = await evaluate(`(() => {
    const controls = [...document.querySelectorAll(${JSON.stringify(shape('920') + '[data-selected] [data-word-shape-adjustment]')})];
    return controls.map(grip => ({ index: Number(grip.dataset.wordShapeAdjustment), x: grip.style.left, y: grip.style.top }));
  })()`);
  assert.equal(presetControl.length, 2);
  const index = presetControl.find(item => item.x === '0%')?.index ?? 0;
  await evaluate(`document.querySelector(${JSON.stringify(editorHandle('920', index))}).focus({ preventScroll: true })`);
  await press('ArrowDown', 'ArrowDown', 40);
  const changedPreset = () => until(async () => {
    const path = await geometry('920');
    return path[0][0] !== preset[0][0] && path;
  }, 'the preset shape responds to the keyboard handle adjustment');
  const presetChanged = await changedPreset().catch(async () => {
    await press('ArrowLeft', 'ArrowLeft', 37);
    return changedPreset();
  });
  await mouseClick(action('撤销'));
  await equal('920', preset);
  await mouseClick(action('重做'));
  await equal('920', presetChanged);
  await saveDocument();
  const updated = native();
  for (const part of Object.keys(original).filter(part => part !== 'word/document.xml')) assert.deepEqual(updated[part], original[part]);
  const xml = strFromU8(updated['word/document.xml']);
  assert.match(xml, /<a:gd name="neck" fmla="val (?!42000")[0-9]+"/u);
  assert.match(xml, /<a:gd name="clock" fmla="val 1800000"/u);
  assert.match(xml, /<a:gd name="gateX" fmla="\*\/ w neck 100000"/u);
  await reopenSavedOffice(fixture, shape('921'));
  await equal('921', expected);
  await equal('920', presetChanged);
  await shot('docx-shape-adjustments-reopened');
  record('paper-shape-adjustment', fixture, { fixture, start, end, expected, before, preset, presetChanged });
  passed('DOCX-083-native-shape-xy-handles-preview-cancel-and-roundtrip');
}

export async function checkDocxPaperPathPoints(context) {
  const [fixture] = paperShapeAdjustmentFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, until, passed } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const shape = paper + ' [data-word-native-shape="921"]';
  const vector = shape + ' svg path';
  const thumb = shape + '[data-word-path-edit] button[data-word-path-point="0:2:0"]';
  const geometry = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(vector)}), path => ({
    d: path.getAttribute('d'), fill: getComputedStyle(path).fill, stroke: getComputedStyle(path).stroke }))`);
  const pointer = (type, point, buttons, button = 'left') => call('Input.dispatchMouseEvent', { type, ...point, buttons, button,
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const drag = async (before, cancel) => {
    const from = await mousePoint(thumb), to = { x: from.x - 28, y: from.y + 18 };
    const baseline = await status();
    await pointer('mousePressed', from, 1);
    await pointer('mouseMoved', to, 1);
    const preview = await until(async () => {
      const painted = await geometry();
      return painted[0].d !== before[0].d && painted;
    }, 'the selected Bézier control changes the actual projected curve');
    assert.equal((await status()).cursor, baseline.cursor);
    await shot('docx-path-bezier-preview-' + (cancel ? 'cancel' : 'commit'));
    if (cancel) await press('Escape', 'Escape', 27);
    await pointer('mouseReleased', to, 0);
    await until(async () => (await status()).cursor === baseline.cursor + Number(!cancel), 'the gesture creates at most one path command');
    return { from, to, preview };
  };
  await resize(1536, 965);
  await scenario(fixture);
  const startPart = unzipSync(readFileSync(join(project, fixture)));
  const show = async () => {
    await evaluate(`document.querySelector(${JSON.stringify(shape)}).scrollIntoView({block:'center'})`);
    const at = await evaluate(`(() => {
      const node = document.querySelector(${JSON.stringify(shape)});
      const box = node.getBoundingClientRect();
      for (let y = box.top + 9; y < box.bottom - 4; y += 6) for (let x = box.left + 9; x < box.right - 4; x += 6) {
        if (document.elementFromPoint(x,y)?.closest('[data-word-native-shape]') === node) return { x,y };
      }
    })()`);
    assert.ok(at);
    await pointer('mousePressed', at, 2, 'right');
    await pointer('mouseReleased', at, 0, 'right');
    const action = '[role=menuitem][aria-label="编辑路径点"]';
    await observe(action);
    await mouseClick(action);
    await observe(thumb);
  };
  const initial = await geometry();
  await show();
  const kinds = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(shape + ' [data-word-path-kind]')}), item =>
    [item.dataset.wordPathPoint, item.dataset.wordPathKind, getComputedStyle(item).borderRadius, getComputedStyle(item).rotate])`);
  assert.ok(kinds.some(([, type, border]) => type === 'control' && border === '50%'));
  assert.ok(kinds.some(([, type, , rotate]) => type === 'endpoint' && rotate === '45deg'));
  assert.ok(kinds.some(([, type]) => type === 'vertex'));
  const cancelled = await drag(initial, true);
  assert.deepEqual(await geometry(), initial);
  assert.equal(await evaluate('Boolean(document.querySelector(' + JSON.stringify(thumb) + '))'), false);
  await show();
  const written = await drag(initial, false);
  const matches = expected => until(async () => JSON.stringify(await geometry()) === JSON.stringify(expected), 'the actual path matches the expected native geometry');
  await matches(written.preview);
  await history('撤销');
  await matches(initial);
  await history('重做');
  await matches(written.preview);
  await saveDocument();
  const result = unzipSync(readFileSync(join(project, fixture)));
  const doc = strFromU8(result['word/document.xml']);
  assert.match(doc, /<a:quadBezTo><a:pt x="-?\d+" y="-?\d+"\/><a:pt x="w" y="vc"\/><\/a:quadBezTo>/u);
  for (const part of Object.keys(startPart).filter(name => name !== 'word/document.xml')) assert.deepEqual(result[part], startPart[part]);
  await reopenSavedOffice(fixture, shape);
  await matches(written.preview);
  await shot('docx-path-bezier-reopened');
  record('paper-path-points', fixture, { fixture, kinds, initial, cancelled, written });
  passed('DOCX-087-native-custom-path-vertices-and-bezier-controls');
}

export async function checkDocxPaperConnector(context) {
  const [fixture] = paperConnectorFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, until, passed } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const addon = id => paper + ' [data-word-native-shape=' + JSON.stringify(id) + ']';
  const wire = addon('903');
  const right = addon('902');
  const grip = wire + '[data-word-path-edit] button[data-word-path-point="0:2:2"]';
  const candidate = '.word-connector-site';
  const ink = wire + ' svg > path';
  const archive = () => unzipSync(readFileSync(join(project, fixture)));
  const before = archive();
  const bounds = selector => evaluate(`document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect().toJSON()`);
  const end = () => evaluate(`(() => {
    const path = document.querySelector(${JSON.stringify(ink)});
    const point = path.getPointAtLength(path.getTotalLength());
    const result = new DOMPoint(point.x, point.y).matrixTransform(path.getScreenCTM());
    return [result.x, result.y];
  })()`);
  const site = async position => {
    const box = await bounds(right + ' svg');
    return { x: position ? box.right : box.left, y: box.top + box.height / 2 };
  };
  const aligned = (position, description, acceptable = () => true) => until(async () => {
    const target = await site(position), point = await end();
    return acceptable(target) && Math.hypot(target.x - point[0], target.y - point[1]) < 1 && { point, target };
  }, description);
  const pointer = (type, position, buttons, button = 'left') => call('Input.dispatchMouseEvent', { type, ...position, buttons, button,
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  await resize(1500, 970);
  await scenario(fixture);
  const initial = await aligned(false, 'the authored endpoint is attached to the left connection site');
  const start = await status();
  const edit = async () => {
    const at = await evaluate(`(() => {
      const path = document.querySelector(${JSON.stringify(ink)});
      const line = path.getPointAtLength(path.getTotalLength() * .43);
      const point = new DOMPoint(line.x, line.y).matrixTransform(path.getScreenCTM());
      return { x: point.x, y: point.y };
    })()`);
    await pointer('mousePressed', at, 2, 'right');
    await pointer('mouseReleased', at, 0, 'right');
    await mouseClick('[role=menuitem][aria-label="编辑路径点"]');
    await observe(grip);
  };
  const swing = async cancel => {
    await edit();
    const from = await mousePoint(grip);
    const to = await site(true);
    await pointer('mousePressed', from, 1);
    await pointer('mouseMoved', to, 1);
    const preview = await aligned(true, 'the end previews attachment to the opposite native connection site');
    await observe(candidate);
    assert.match(await evaluate(`document.querySelector(${JSON.stringify(candidate)}).title`), /Outlet junction/u);
    assert.equal((await status()).cursor, start.cursor);
    await shot('docx-connector-offers-attachment-site');
    if (cancel) await press('Escape', 'Escape', 27);
    await pointer('mouseReleased', to, 0);
    await until(() => evaluate('!document.querySelector(' + JSON.stringify(candidate) + ')'), 'the temporary connection target is removed');
    return preview;
  };
  await swing(true);
  await aligned(false, 'escape restores the authored connection and ordinary shape outline');
  assert.equal((await status()).cursor, start.cursor);
  await swing(false);
  await until(async () => (await status()).cursor === start.cursor + 1, 'snapping writes one native endpoint edit');
  const linked = await aligned(true, 'the new connection remains on the correct native site');
  const destination = await mousePoint(right + ' svg');
  const moved = { x: destination.x + 29, y: destination.y + 25 };
  await pointer('mousePressed', destination, 1);
  await pointer('mouseMoved', moved, 1);
  await observe('.word-floating-drag-ghost');
  await pointer('mouseReleased', moved, 0);
  await until(async () => (await status()).cursor === start.cursor + 2, 'moving the attached shape creates its own native command');
  const followed = await aligned(true, 'the true connector outline follows the moved shape',
    target => target.x > linked.target.x + 25 && target.y > linked.target.y + 21);
  await history('撤销');
  const near = (target, reference) => Math.hypot(target.x - reference.x, target.y - reference.y) < 1;
  await aligned(true, 'undo restores the earlier attached shape position', target => near(target, linked.target));
  await history('撤销');
  await aligned(false, 'undo restores the original connection');
  await history('重做');
  await aligned(true, 'redo restores the chosen site');
  await history('重做');
  await aligned(true, 'redo moves the junction together with the attached line', target => near(target, followed.target));
  await saveDocument();
  const changes = archive();
  const xml = strFromU8(changes['word/document.xml']);
  assert.match(xml, /<a:stCxn id="901" idx="0"\s*\/>/u);
  assert.match(xml, /<a:endCxn id="902" idx="0"\s*\/>/u);
  for (const part of Object.keys(before).filter(name => name !== 'word/document.xml')) assert.deepEqual(changes[part], before[part]);
  await reopenSavedOffice(fixture, wire);
  const reopened = await aligned(true, 'the saved native attachment follows its shape in the reader');
  await shot('docx-native-connector-reopened');
  await mouseClick('.document-reading-controls [aria-label="打印预览"]');
  const preview = '.word-print-preview[open] .word-print-sheets';
  const printed = await until(() => evaluate(`(() => {
    const preview = document.querySelector(${JSON.stringify(preview)});
    const end = preview?.querySelector('[data-word-native-shape="903"] svg > path');
    const site = preview?.querySelector('[data-word-native-shape="902"] svg');
    if (!end || !site || document.querySelector('[data-word-print-export-pdf]').disabled) return;
    const point = end.getPointAtLength(end.getTotalLength()).matrixTransform(end.getScreenCTM());
    const bounds = site.getBoundingClientRect();
    return { delta: Math.hypot(point.x - bounds.right, point.y - (bounds.top + bounds.height / 2)),
      editingControls: preview.querySelectorAll('[contenteditable], [data-selected], .word-path-points, .word-connector-site').length };
  })()`), 'the native connection and export controls are ready in print');
  assert.ok(printed.delta < 1, JSON.stringify(printed));
  assert.equal(printed.editingControls, 0);
  await shot('docx-native-connector-print');
  assert.deepEqual(archive(), changes);
  record('paper-connector', fixture, { fixture, initial, linked, followed, reopened, printed });
  passed('DOCX-087-native-connector-snap-move-cancel-and-reopen');
}

export async function checkDocxPaperObjectPane(context) {
  const [fixture] = paperObjectPaneFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, toggleMax, passed, until } = context;
  const { scenario, status, record } = driver(context);
  const selectionPane = '.word-object-pane';
  const row = id => selectionPane + ' [data-word-object=' + JSON.stringify(id) + ']';
  const frame = id => paper + ' [data-word-picture=' + JSON.stringify(id) + ']';
  const visible = id => evaluate(`document.querySelector(${JSON.stringify(frame(id))})?.hidden === false`);
  const active = id => evaluate(`document.querySelector(${JSON.stringify(row(id))})?.dataset.wordObjectActive === 'true'`);
  const stack = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(selectionPane + ' [data-word-object]')})]
    .map(node => ({ id: node.dataset.wordObject, layer: Number(node.dataset.wordObjectLayer) }))`);
  const points = (type, location, buttons) => call('Input.dispatchMouseEvent', { type, ...location, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  await resize(1536, 960);
  await scenario(fixture);
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('选择窗格'));
  await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(row('4'))}))`), 'the Word selection pane lists actual floating pictures');
  const previousOrder = await stack();
  assert.ok(previousOrder.findIndex(item => item.id === '4') < previousOrder.findIndex(item => item.id === '2'));
  await evaluate(`document.querySelector(${JSON.stringify(frame('4'))}).scrollIntoView({ block:'center' })`);
  await mouseClick(frame('4') + ' img');
  await until(() => active('4'), 'selecting the actual paper object highlights its pane row');
  await mouseClick(row('2') + ' .word-object-name');
  await until(() => active('2'), 'choosing the object name scrolls to and selects the exact object');
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(frame('2'))}).hasAttribute('data-selected')`), true);
  const begin = (await status()).cursor;
  const source = unzipSync(readFileSync(join(project, fixture)));
  await mouseClick(row('3') + ' [aria-label="隐藏对象"]');
  await until(async () => !(await visible('3')), 'the eye hides only the requested drawing');
  assert.equal(await active('2'), true);
  assert.equal((await status()).cursor, begin + 1);
  await mouseClick(action('撤销'));
  await until(() => visible('3'), 'undo re-displays the requested drawing');
  await mouseClick(action('重做'));
  await until(async () => !(await visible('3')), 'redo hides the requested drawing');
  await mouseClick(row('3') + ' [aria-label="显示对象"]');
  await until(() => visible('3'), 'the corresponding eye action restores the drawing');
  await mouseClick(action('撤销'));
  await until(async () => !(await visible('3')), 'undo restores the hidden drawing state');
  await mouseClick(action('重做'));
  await until(() => visible('3'), 'redo displays the drawing without changing active object');
  await mouseClick(row('3') + ' [aria-label="隐藏对象"]');
  await until(async () => !(await visible('3')), 'hide the drawing again for the native roundtrip');
  const from = await mousePoint(row('2') + ' [aria-label="调整叠放顺序"]');
  const to = await evaluate(`(() => {
    const box = document.querySelector(${JSON.stringify(row('4'))}).getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + 3 };
  })()`);
  await points('mousePressed', from, 1);
  await points('mouseMoved', to, 1);
  await until(() => evaluate(`document.querySelector(${JSON.stringify(row('4'))}).dataset.wordObjectDrop === 'above'`), 'the actual pane paints the drop insertion line');
  await shot('docx-object-pane-layer-drop');
  await points('mouseReleased', to, 0);
  const reordered = async () => {
    const roles = await stack();
    return roles.findIndex(item => item.id === '2') < roles.findIndex(item => item.id === '4') && roles;
  };
  const nextOrder = await until(reordered, 'the drop changes native object stacking');
  assert.equal(await active('2'), true);
  await mouseClick(action('撤销'));
  await until(async () => JSON.stringify(await stack()) === JSON.stringify(previousOrder), 'undo restores original stacking order');
  await mouseClick(action('重做'));
  await until(reordered, 'redo restores changed stacking order');
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, fixture)));
  assert.deepEqual(saved['word/_rels/document.xml.rels'], source['word/_rels/document.xml.rels']);
  const xml = strFromU8(saved['word/document.xml']);
  assert.match(xml, /<wp:docPr id="3"[^>]*hidden="1"/u);
  const doc = [...xml.matchAll(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/gu)].map(match => match[0]);
  const layer = id => Number(doc.find(anchor => anchor.includes('<wp:docPr id="' + id + '"')).match(/relativeHeight="(\d+)"/u)[1]);
  assert.ok(layer('2') > layer('4'));
  await reopenSavedOffice(fixture, frame('2'));
  assert.equal(await visible('3'), false);
  assert.ok(await evaluate(`Number(document.querySelector(${JSON.stringify(frame('2'))}).style.zIndex)
    > Number(document.querySelector(${JSON.stringify(frame('4'))}).style.zIndex)`));
  await shot('docx-object-pane-reopened-native-layer');
  record('paper-object-pane', fixture, { fixture, previousOrder, nextOrder, from, to });
  await toggleMax(false);
  const locked = paperObjectPaneFixtures[1];
  const lockedAsset = readFileSync(join(project, locked));
  await scenario(locked);
  await mouseClick(frame('2') + ' img');
  const lockedHandle = frame('2') + ' button[aria-label="图片锚点已锁定"][disabled]';
  await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(lockedHandle)}))`), 'the authored lock appears at the original paper anchor');
  const lockedAt = await mousePoint(lockedHandle);
  const originalAnchor = await evaluate(`document.querySelector(${JSON.stringify(frame('2'))}).dataset.wordFloatingAnchor`);
  const idle = (await status()).cursor;
  await points('mousePressed', lockedAt, 1);
  const attempt = { x: lockedAt.x + 30, y: lockedAt.y + 30 };
  await points('mouseMoved', attempt, 1);
  await points('mouseReleased', attempt, 0);
  assert.equal((await status()).cursor, idle);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(frame('2'))}).dataset.wordFloatingAnchor`), originalAnchor);
  await mouseClick('[role=tab][aria-label="视图"]');
  if (!await evaluate(`Boolean(document.querySelector(${JSON.stringify(row('2'))}))`)) await mouseClick(action('选择窗格'));
  assert.ok(await evaluate(`Boolean(document.querySelector(${JSON.stringify(row('2') + ' [aria-label="锚点已锁定"]')}))`));
  await shot('docx-locked-anchor-and-object-pane');
  assert.deepEqual(readFileSync(join(project, locked)), lockedAsset);
  record('paper-locked-picture-anchor', undefined, { fixture: locked, lockedAt, attempt, originalAnchor });
  passed('DOCX-086-object-pane-visible-layer-selection-and-native-roundtrip', 'DOCX-079-native-locked-anchor');
}

export async function checkDocxPaperFloatingResize(context) {
  const [fixture] = paperFloatingFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, until, shot, saveDocument, reopenSavedOffice, project, passed, ui } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const image = paper + ' [data-word-picture="1"][data-word-floating-anchor]';
  const grip = position => image + ' .word-picture-resize[data-word-resize=' + JSON.stringify(position) + ']';
  const geometry = () => evaluate(`(() => {
    const node = ${ui(image)};
    const box = node.getBoundingClientRect();
    const page = node.closest('.office-page');
    const paper = page.getBoundingClientRect();
    const scale = page.offsetWidth / paper.width;
    return { x: (box.left - paper.left) * scale, y: (box.top - paper.top) * scale, w: box.width * scale,
      h: box.height * scale, anchor: node.dataset.wordFloatingAnchor, wrap: node.dataset.wordWrap };
  })()`);
  const near = (a, b) => a.anchor === b.anchor && a.wrap === b.wrap && ['x', 'y', 'w', 'h'].every(key => Math.abs(a[key] - b[key]) <= 1);
  const expect = value => until(async () => near(await geometry(), value), 'the paper agrees with the preview size, position, and original anchor')
    .catch(async error => { console.error({ expected: value, actual: await geometry(), state: await status() }); throw error });
  const center = box => [box.x + box.w / 2, box.y + box.h / 2];
  const choose = async () => {
    await evaluate(`${ui(image)}.scrollIntoView({ block: 'center' })`);
    if (!await evaluate(`${ui(image)}.hasAttribute('data-selected')`)) await mouseClick(image);
    await observe(image + '[data-selected]');
  };
  const drag = async (key, dx, dy, modifiers = 0, cancel = false) => {
    await choose();
    const before = await geometry();
    const at = await mousePoint(grip(key));
    const to = { x: at.x + dx, y: at.y + dy };
    const cursor = await evaluate(`getComputedStyle(${ui(grip(key))}).cursor`);
    const initial = await status();
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, button: 'left', buttons: 1, modifiers });
    const preview = await until(async () => {
      const current = await geometry();
      return Math.abs(current.w - before.w) > 4 && current;
    }, 'the selected handle updates the physical preview before releasing');
    assert.equal((await status()).cursor, initial.cursor);
    if (cancel) await press('Escape', 'Escape', 27);
    else await shot(modifiers ? 'docx-floating-resize-from-center' : 'docx-floating-resize-left-edge');
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1, modifiers });
    await until(async () => (await status()).cursor === initial.cursor + Number(!cancel), 'the gesture contributes at most one native history entry');
    await until(() => evaluate(`!${ui(image)}.style.translate`), 'the transient transform leaves on cancel or is replaced by native geometry');
    await expect(cancel ? before : preview);
    return { at, to, before, preview, cursor };
  };
  await resize(1520, 960);
  await scenario(fixture);
  const initial = await geometry();
  const cancelled = await drag('-1,0', 18, 0, 0, true);
  const side = await drag('-1,0', 18, 0);
  assert.equal(side.cursor, 'ew-resize');
  assert.ok(side.preview.x > initial.x + 10);
  assert.ok(Math.abs(side.preview.x + side.preview.w - initial.x - initial.w) <= 1);
  assert.ok(Math.abs(side.preview.h - initial.h) <= 1);
  await history('撤销');
  await expect(initial);
  await history('重做');
  await expect(side.preview);
  const primary = process.platform === 'darwin' ? 4 : 2;
  const centered = await drag('1,0', 15, 0, primary | 8);
  const [x, y] = center(side.preview), [nextX, nextY] = center(centered.preview);
  assert.ok(Math.hypot(x - nextX, y - nextY) <= 1);
  assert.ok(Math.abs(centered.preview.w / centered.preview.h - side.preview.w / side.preview.h) <= .015);
  await history('撤销');
  await expect(side.preview);
  await history('重做');
  await expect(centered.preview);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const packed = [...xml.matchAll(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/gu)].find(match => match[0].includes('<wp:docPr id="1"'))?.[0];
  assert.match(packed, /<wp:positionH relativeFrom="margin"><wp:posOffset>-?\d+<\/wp:posOffset>/u);
  assert.match(packed, /<wp:positionV relativeFrom="page"><wp:posOffset>-?\d+<\/wp:posOffset>/u);
  const extents = packed.match(/<wp:extent cx="(\d+)" cy="(\d+)"/u);
  assert.ok(Math.abs(+extents[1] / 9525 - centered.preview.w) <= 1);
  assert.ok(Math.abs(+extents[2] / 9525 - centered.preview.h) <= 1);
  await reopenSavedOffice(fixture, image);
  await expect(centered.preview);
  await shot('docx-floating-resize-roundtrip');
  record('paper-floating-resize', fixture, { initial, cancelled, side, centered, extents: extents.slice(1) });
  passed('DOCX-076-floating-resize-fixed-opposite-edge-and-center-modifiers');
}

export async function checkDocxPaperFloatingMove(context) {
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, toggleMax, project, passed, until } = context;
  const { scenario, press, cursor, status, record } = driver(context);
  const picture = paper + ' [data-word-picture="2"]';
  const shape = paper + ' [data-word-native-shape="970"]';
  const begin = selector => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(selector)});
    node.scrollIntoView({ block: 'center', inline: 'nearest' });
    const bounds = node.getBoundingClientRect();
    for (let x = bounds.left + 6; x < bounds.right - 4; x += 4) for (let y = bounds.top + 6; y < bounds.bottom - 4; y += 4) {
      const hit = document.elementFromPoint(x,y);
      if (hit?.closest(${JSON.stringify(selector)}) === node && !hit.closest('button')) return { x, y };
    }
  })()`);
  const state = selector => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(selector)});
    return { x: parseFloat(node.style.left), y: parseFloat(node.style.top), anchor: node.dataset.wordFloatingAnchor,
      wrap: node.dataset.wordWrap, transform: node.style.transform,
      scale: node.closest('.office-page').getBoundingClientRect().width / node.closest('.office-page').offsetWidth };
  })()`);
  const pointer = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, button: 'left', buttons,
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const closePane = '.office-properties button[aria-label="关闭窗格"]';
  const side = '.office-properties:not([hidden]) .word-inspector-fields';
  const field = name => side + ' [aria-label=' + JSON.stringify(name) + ']';
  const positionIs = (selector, expected) => until(async () => {
    const actual = await state(selector);
    return actual.anchor === expected.anchor && actual.wrap === expected.wrap && Math.abs(actual.x - expected.x) < .3
      && Math.abs(actual.y - expected.y) < .3 && actual;
  }, 'the native object has its expected page position and anchor');
  const grab = async (selector, dx, dy) => {
    const origin = await begin(selector);
    assert.ok(origin, 'the real painted object is hit at an unobstructed point');
    await pointer('mouseMoved', origin, 0);
    await pointer('mousePressed', origin, 1);
    const target = { x: origin.x + dx, y: origin.y + dy };
    await pointer('mouseMoved', target, 1);
    return target;
  };
  const preview = () => until(() => evaluate(`Boolean(document.querySelector('.word-floating-drag:not([hidden]) .word-floating-drag-ghost'))`), 'paint the moving object outline and its position guides');
  await resize(1536, 960);
  for (const [index, fixture] of paperFloatingMoveFixtures.entries()) {
    if (index) await toggleMax(false);
    await scenario(fixture);
    const selector = index ? shape : picture;
    if (!index) {
      const point = await begin(selector);
      await pointer('mousePressed', point, 1);
      await pointer('mouseReleased', point, 0);
      await mouseClick(selector + ' button[aria-label="布局选项"]');
      await mouseClick('[role=menuitemradio][aria-label="四周型"]');
      await until(async () => (await state(selector)).wrap === 'square', 'the picture wraps its paper column before the move');
    }
    const original = await state(selector);
    const native = () => unzipSync(readFileSync(join(project, fixture)));
    const archive = native();
    const initial = (await status()).cursor;
    const dx = 28 * original.scale, dy = 35 * original.scale;
    const target = await grab(selector, dx, dy);
    await preview();
    assert.equal((await status()).cursor, initial);
    const staged = !index && await until(() => evaluate(`(() => {
      const layer = document.querySelector('.word-floating-wrap-preview');
      if (!layer?.children.length) return;
      return { compatible: layer.inert, columns: layer.children.length, wrapped: layer.querySelectorAll('.word-wrap-line').length,
        runs: layer.textContent.length };
    })()`), 'the dragged picture previews its wrapping on the current paper');
    await shot(index ? 'docx-floating-shape-moving' : 'docx-floating-picture-moving');
    await press('Escape','Escape',27);
    await pointer('mouseReleased', target, 0);
    assert.equal(await evaluate('Boolean(document.querySelector(".word-floating-drag"))'), false);
    assert.equal(await evaluate('Boolean(document.querySelector(".word-floating-wrap-preview, [data-word-wrap-preview-source]"))'), false);
    await positionIs(selector, original);
    assert.equal((await status()).cursor, initial);
    const movedTarget = await grab(selector, dx, dy);
    await preview();
    await pointer('mouseReleased', movedTarget, 0);
    const moved = await positionIs(selector, { ...original, x: original.x + 28, y: original.y + 35 });
    assert.equal((await status()).cursor, initial + 1);
    assert.equal(moved.transform, original.transform);
    await mouseClick(action('撤销'));
    await positionIs(selector, original);
    await mouseClick(action('重做'));
    await positionIs(selector, moved);
    let referenceChange;
    if (!index) {
      await mouseClick(ribbon + ' .office-file-menu');
      await mouseClick('[role=menuitem][aria-label="文档属性"]');
      await until(() => evaluate(`document.querySelector(${JSON.stringify(field('水平参照'))})?.dataset.wordPositionReference === 'column'`), 'show the document drawing position and its authored reference');
      const reference = field('水平参照');
      const numeric = field('水平位置');
      const relative = () => evaluate(`document.querySelector(${JSON.stringify(reference)})?.dataset.wordPositionReference`);
      const fieldValue = () => evaluate(`document.querySelector(${JSON.stringify(numeric)})?.valueAsNumber`);
      const originalOffset = await fieldValue();
      await mouseClick(reference);
      await mouseClick('[role=menuitemradio][aria-label="页面"]');
      await until(async () => await relative() === 'page' && (await status()).cursor === initial + 2, 'select the page reference without moving the object').catch(async error => {
        console.error({ reference: await relative(), cursor: (await status()).cursor, initial, notice: await evaluate('document.querySelector("#notice").textContent') });
        throw error;
      });
      await positionIs(selector, moved);
      const pageOffset = await fieldValue();
      assert.notEqual(pageOffset, originalOffset);
      await mouseClick(action('撤销'));
      await until(async () => await relative() === 'column', 'undo restores the original relative reference');
      await positionIs(selector, moved);
      await mouseClick(action('重做'));
      await until(async () => await relative() === 'page', 'redo restores relative-to-page placement');
      await positionIs(selector, moved);
      await mouseClick(numeric);
      await press('ArrowUp','ArrowUp',38);
      await press('Enter','Enter',13);
      const movedAgain = await positionIs(selector, { ...moved, x: moved.x + 2 / 3 });
      await mouseClick(action('撤销'));
      await positionIs(selector, moved);
      await mouseClick(action('重做'));
      await positionIs(selector, movedAgain);
      await mouseClick(field('图片环绕方式'));
      assert.ok(await evaluate('Boolean(document.querySelector("[role=menuitemradio][aria-checked=true]"))'));
      await press('Escape','Escape',27);
      await shot('docx-floating-picture-reference-settings');
      await mouseClick(closePane);
      referenceChange = { originalOffset, pageOffset, movedAgain };
    }
    const beforeNudge = referenceChange?.movedAgain ?? moved;
    const selectDrawing = async () => {
      const point = await begin(selector);
      assert.ok(point);
      await pointer('mousePressed', point, 1);
      await pointer('mouseReleased', point, 0);
      await until(() => evaluate(`document.activeElement === document.querySelector(${JSON.stringify(selector)})`), 'the keyboard owns the floating drawing');
    };
    await selectDrawing();
    const nudgeHistory = (await status()).cursor;
    await press(index ? 'ArrowRight' : 'ArrowDown', index ? 'ArrowRight' : 'ArrowDown', index ? 39 : 40);
    const nudged = await positionIs(selector, { ...beforeNudge,
      x: beforeNudge.x + (index ? 4 / 3 : 0), y: beforeNudge.y + (index ? 0 : 4 / 3) });
    assert.equal((await status()).cursor, nudgeHistory + 1);
    await mouseClick(action('撤销'));
    await positionIs(selector, beforeNudge);
    await mouseClick(action('重做'));
    await positionIs(selector, nudged);
    await selectDrawing();
    await press('Escape', 'Escape', 27);
    if (index) await press('Escape', 'Escape', 27);
    await until(async () => (await cursor())?.id === original.anchor && (await cursor())?.offset === 0,
      'Escape restores the caret at the authored anchor paragraph');
    assert.equal((await status()).cursor, nudgeHistory + 1);
    await shot(index ? 'docx-floating-shape-keyboard-nudge' : 'docx-floating-picture-keyboard-nudge');
    await saveDocument();
    const updated = native();
    assert.deepEqual(updated['word/_rels/document.xml.rels'], archive['word/_rels/document.xml.rels']);
    const id = index ? '970' : '2';
    const placement = parts => [...strFromU8(parts['word/document.xml']).matchAll(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/gu)]
      .map(match => match[0]).find(part => part.includes('<wp:docPr id="' + id + '"'));
    assert.ok(placement(updated));
    assert.notEqual(placement(updated), placement(archive));
    if (!index) assert.match(placement(updated), /<wp:positionH relativeFrom="page">\s*<wp:posOffset>[0-9]+<\/wp:posOffset>/u);
    await reopenSavedOffice(fixture, selector);
    const result = await positionIs(selector, nudged);
    await shot(index ? 'docx-floating-shape-move-reopened' : 'docx-floating-picture-move-reopened');
    record(index ? 'paper-floating-shape-move' : 'paper-floating-picture-move', fixture, { fixture, original, moved, staged, referenceChange, beforeNudge, nudged, result });
  }
  passed('DOCX-078-floating-picture-and-shape-native-move', 'DOCX-081-position-panel-reference-invariance', 'DOCX-UI-026-floating-object-keyboard-nudge-and-exit');
}

export async function checkDocxPaperAnchorReflow(context) {
  const [fixture] = paperFloatingFixtures;
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, until, passed, valueOf } = context;
  const { scenario, observe, clickGlyph, cursor, status, history, record, text } = driver(context);
  const picture = '[data-word-picture="2"]';
  const marker = picture + ' .word-picture-anchor-handle';
  const original = () => strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  await resize(1540, 970);
  await scenario(fixture);
  const firstPart = original();
  const find = async value => paper + ' p[data-paragraph=' + JSON.stringify(await evaluate(`[...document.querySelectorAll('p[data-paragraph]')].find(node =>
    node.textContent.startsWith(${JSON.stringify(value)})).dataset.paragraph`)) + ']';
  const anchor = await find('Original overlay anchor');
  const locate = () => evaluate(`(() => {
    const element = document.querySelector(${JSON.stringify(picture)});
    element.scrollIntoView({block:'center'});
    const bounds = element.getBoundingClientRect();
    for (let x = bounds.left + 8; x < bounds.right - 8; x += 5) for (let y = bounds.top + 8; y < bounds.bottom - 8; y += 5) {
      const hit = document.elementFromPoint(x, y);
      if (hit?.closest(${JSON.stringify(picture)}) === element && !hit.closest('button')) return {x,y};
    }
  })()`);
  const select = async () => {
    const point = await until(locate, 'an unobscured point selects the anchored picture');
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...point, button:'left', buttons:1, clickCount:1 });
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...point, button:'left', clickCount:1 });
    await until(() => evaluate(`document.querySelector(${JSON.stringify(marker)})?.getBoundingClientRect().height > 0`),
      'the pointer selects the visible paragraph anchor mark');
  };
  const geometry = (requireMarker = true) => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(anchor)});
    const object = document.querySelector(${JSON.stringify(picture)});
    const mark = document.querySelector(${JSON.stringify(marker)});
    const page = object?.closest('.office-page');
    if (!node || !page || ${requireMarker} && !mark?.getBoundingClientRect().height) return;
    const top = page.getBoundingClientRect().top;
    return { id:object.dataset.wordFloatingAnchor, number:page.dataset.documentPage, owner:node.getBoundingClientRect().top - top,
      marker:mark?.getBoundingClientRect().height ? mark.getBoundingClientRect().top - top : undefined,
      object:object.getBoundingClientRect().top - top };
  })()`);
  await select();
  const before = await until(geometry, 'the author anchor indicator is visibly projected next to its paragraph');
  await clickGlyph(anchor, 4);
  const at = await cursor();
  assert.equal(at?.id, before.id);
  const baseline = (await status()).cursor;
  await mouseClick(ribbon + ' [role=tab][aria-label="开始"]');
  await mouseClick(action('缩进与段距'));
  const spacing = '.form-popover input[aria-label="段前（pt）"]';
  await observe(spacing);
  const previousSpacing = await evaluate(`document.querySelector(${JSON.stringify(spacing)}).valueAsNumber`);
  await valueOf(spacing, String(previousSpacing + 28));
  await mouseClick('.form-popover button[type="submit"]');
  await until(async () => (await status()).cursor === baseline + 1, 'the actual anchor paragraph reflows after a native spacing edit');
  await select();
  const after = await until(async () => {
    const next = await geometry();
    return next && next.id === before.id && Math.abs(next.owner - before.owner) > 4 && next;
  }, 'the same anchor location is reprojected after reflow').catch(async error => {
    console.error({ before, rendered: await geometry(), oldSpacing: previousSpacing, caret: await cursor() });
    throw error;
  });
  assert.ok(Math.abs((after.marker - after.owner) - (before.marker - before.owner)) < 1);
  assert.ok(Math.abs((after.object - after.owner) - (before.object - before.owner)) < 1);
  await shot('docx-object-anchor-follows-paper-reflow');
  await history('撤销');
  await until(async () => (await status()).cursor === baseline, 'undo restores the original revision');
  await until(async () => Math.abs((await geometry(false))?.owner - before.owner) < 1, 'the original anchor paragraph has re-rendered');
  await select();
  await until(async () => Math.abs((await geometry())?.owner - before.owner) < 1, 'undo restores the anchor geometry').catch(async error => {
    console.error({ before, after, undone: await geometry(), revision: await status(), oldSpacing: previousSpacing });
    await shot('docx-anchor-undo-geometry-diagnostic');
    throw error;
  });
  await history('重做');
  await until(async () => (await status()).cursor === baseline + 1, 'redo restores the applied revision');
  await until(async () => Math.abs((await geometry(false))?.owner - after.owner) < 1, 'the changed anchor paragraph has re-rendered');
  await select();
  await until(async () => Math.abs((await geometry())?.owner - after.owner) < 1, 'redo reprojects the same anchor');
  const paragraphBefore = await find('Compare the three colored markers');
  await clickGlyph(paragraphBefore, (await text(paragraphBefore)).length - 12);
  await mouseClick(ribbon + ' [role=tab][aria-label="插入"]');
  await mouseClick(action('分页符'));
  await until(async () => (await geometry(false))?.number !== undefined && (await geometry(false)).number !== after.number,
    'a real native break before the anchor repaginates its unchanged paragraph');
  await select();
  const movedPage = await geometry();
  assert.equal(movedPage.id, before.id);
  assert.ok(Number(movedPage.number) > Number(before.number));
  assert.ok(Math.abs(movedPage.marker - movedPage.owner) < 1);
  assert.ok(Math.abs((movedPage.object - movedPage.owner) - (before.object - before.owner)) < 1);
  await shot('docx-anchor-on-the-new-repaginated-sheet');
  await history('撤销');
  await until(async () => (await geometry(false))?.number === after.number, 'undo returns the paragraph and anchor to their previous page');
  await select();
  await history('重做');
  await until(async () => (await geometry(false))?.number === movedPage.number, 'redo moves the same logical anchor back to the next page');
  await select();
  await saveDocument();
  const nativeAnchor = xml => [...xml.matchAll(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/gu)].map(match => match[0])
    .find(element => element.includes('<wp:docPr id="2"'));
  assert.equal(nativeAnchor(original()), nativeAnchor(firstPart));
  await reopenSavedOffice(fixture, picture);
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await select();
  const reopened = await until(geometry, 'the reopened original anchor is still visible');
  assert.deepEqual(reopened, movedPage);
  await shot('docx-object-anchor-reflow-reopened');
  record('paper-anchor-reflow', fixture, { fixture, before, after, movedPage, reopened });
  passed('DOCX-079-anchor-indicator-follows-authored-paragraph-reflow');
}

export async function checkDocxPaperFloating(context) {
  const [fixture] = paperFloatingFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, status, press, record } = driver(context);
  const picture = id => paper + ' [data-word-picture=' + JSON.stringify(id) + ']';
  const selected = () => evaluate('document.querySelector(".office-page [data-word-picture][data-selected]")?.dataset.wordPicture');
  await resize(1536, 960);
  await scenario(fixture);
  await observe(picture('2') + ' img');
  await evaluate(`document.querySelector(${JSON.stringify(picture('2'))}).scrollIntoView({block:"center"})`);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const matchingPoint = () => evaluate(`(() => {
    const blue = document.querySelector(${JSON.stringify(picture('2'))}).getBoundingClientRect();
    const red = document.querySelector(${JSON.stringify(picture('3'))}).getBoundingClientRect();
    const minX = Math.max(blue.left, red.left), maxX = Math.min(blue.right, red.right);
    const minY = Math.max(blue.top, red.top), maxY = Math.min(blue.bottom, red.bottom);
    for (let x = minX + 14; x < maxX - 14; x += 8) for (let y = minY + 14; y < maxY - 14; y += 8) {
      const hits = [...new Set(document.elementsFromPoint(x, y).map(node =>
        node.closest('[data-word-picture][data-word-floating-anchor]')?.dataset.wordPicture).filter(Boolean))];
      if (hits.includes('2') && hits.includes('3') && !document.elementFromPoint(x,y)?.closest('button')) return { x, y, hits };
    }
  })()`);
  let match = await matchingPoint();
  assert.ok(match?.hits.length >= 2, 'the real object frames have an overlapping hit region on screen');
  const pointer = async (button, modifiers = 0) => {
    const { x, y } = match;
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button, modifiers, buttons: button === 'left' ? 1 : 2, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x, y, button, modifiers, clickCount: 1 });
  };
  const initial = await status();
  await pointer('left');
  assert.equal(await selected(), match.hits[0]);
  match = await matchingPoint();
  assert.ok(match?.hits.length >= 2);
  await evaluate(`(() => {
    window.overlappingObjectEvents = [];
    for (const type of ['pointerdown', 'pointerup', 'contextmenu']) document.querySelector('.document-body').addEventListener(type, event => {
      overlappingObjectEvents.push([type, event.pointerId, event.altKey,
        event.target.closest('[data-word-picture]')?.dataset.wordPicture, event.target.nodeName, event.button,
        document.querySelector('[data-word-picture][data-selected]')?.dataset.wordPicture,
        [...new Set(document.elementsFromPoint(event.clientX, event.clientY).map(node =>
          node.closest('[data-word-picture][data-word-floating-anchor]')?.dataset.wordPicture).filter(Boolean))]]);
    }, true);
  })()`);
  await pointer('left', 1);
  const current = await selected();
  if (current !== match.hits[1]) console.error({ match, current, events: await evaluate('window.overlappingObjectEvents') });
  assert.equal(current, match.hits[1]);
  await pointer('right');
  await mouseClick('[role=menuitem][aria-label="选择下一个重叠对象"]');
  const contextEvent = (await evaluate('window.overlappingObjectEvents')).find(event => event[0] === 'contextmenu');
  assert.ok(contextEvent);
  const [,,,,,, prior, underPointer] = contextEvent;
  assert.equal(prior, current);
  const id = underPointer[(underPointer.indexOf(prior) + 1) % underPointer.length];
  if (await selected() !== id) console.error({ id, match, selected: await selected(), events: await evaluate('window.overlappingObjectEvents') });
  assert.equal(await selected(), id);
  assert.equal((await status()).cursor, initial.cursor);
  const chosen = picture(id);
  await mouseClick(chosen + ' button[aria-label="布局选项"]');
  await observe('[role=menuitemradio][aria-checked="true"]');
  const originalWrap = await evaluate(`document.querySelector(${JSON.stringify(chosen)}).dataset.wordWrap`);
  const anchor = await evaluate(`document.querySelector(${JSON.stringify(chosen)}).dataset.wordFloatingAnchor`);
  const topBottom = '[role=menuitemradio][aria-label="上下型"]';
  const menuIcons = await evaluate(`[...document.querySelectorAll('[role=menuitemradio]')].filter(item =>
    item.parentElement.querySelector(${JSON.stringify(topBottom)})).map(item => [item.getAttribute('aria-label'), item.querySelector('.icon')?.style.cssText])`);
  assert.ok(menuIcons.length >= 7 && menuIcons.every(([, glyph]) => glyph?.includes('.svg')));
  const wrap = '[role=menuitemradio][aria-label="四周型"]';
  await mouseClick(wrap);
  await observe(chosen + '[data-word-wrap="square"]');
  assert.equal((await status()).cursor, initial.cursor + 1);
  await mouseClick(chosen + ' button[aria-label="布局选项"]');
  await observe(topBottom);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await mousePoint(topBottom) });
  await observe('.word-floating-wrap-preview > .word-column');
  assert.equal((await status()).cursor, initial.cursor + 1);
  await observe(chosen + '[data-word-wrap="square"]');
  await shot('docx-wrap-options-live-paper-preview');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".word-floating-wrap-preview, [data-word-wrap-preview-source]")'),
    'closing wrap choices restores the unmodified paper');
  await mouseClick(action('撤销'));
  await observe(chosen + '[data-word-wrap=' + JSON.stringify(originalWrap) + ']');
  await mouseClick(action('重做'));
  await observe(chosen + '[data-word-wrap="square"]');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  const native = [...xml.matchAll(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/gu)]
    .map(item => item[0]).find(item => new RegExp('<wp:docPr id="' + id + '"', 'u').test(item));
  assert.match(native, /<wp:wrapSquare\b/u);
  await reopenSavedOffice(fixture, chosen + '[data-word-wrap="square"]');
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(chosen)}).dataset.wordFloatingAnchor`), anchor);
  await shot('docx-floating-object-wrap-reopened');
  record('paper-floating-selection', fixture, { fixture, match, id, originalWrap, anchor, menuIcons });
  passed('DOCX-075-overlapping-floating-drawing-selection', 'DOCX-080-paper-layout-menu-wrap-history-roundtrip');
}

export async function checkDocxPaperRuler(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, status, history: visit, record } = driver(context);
  const track = '.word-ruler-x:not([hidden])';
  const guide = '.word-ruler-guide';
  const handle = kind => track + ' [data-word-indent=' + JSON.stringify(kind) + ']';
  const selector = paragraph('03');
  await resize(1400, 920);
  await scenario(source);
  await clickGlyph(selector, 8);
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  await observe(track);
  const origin = await status();
  const scale = await evaluate(`(() => {
    const page = document.querySelector(${JSON.stringify(paper)});
    return page.getBoundingClientRect().width / page.offsetWidth;
  })()`);
  const geometry = () => evaluate(`(() => {
    const p = document.querySelector(${JSON.stringify(selector)});
    return { first: parseFloat(p.style.textIndent) || 0, left: parseFloat(p.style.marginLeft) || 0,
      right: parseFloat(p.style.marginRight) || 0 };
  })()`);
  const waitGeometry = goal => until(async () => {
    const values = await geometry();
    return Object.keys(goal).every(key => Math.abs(values[key] - goal[key]) < .51) && values;
  }, 'the selected paragraph adopts ' + JSON.stringify(goal));
  const drag = async (start, end, cancel = false, checkPreview) => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
    const preview = await until(() => evaluate(`document.querySelector(${JSON.stringify(guide)})?.innerText`),
      'the ruler displays the live value after measuring the pointer');
    await checkPreview?.(preview);
    if (cancel) await press('Escape', 'Escape', 27);
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
    return preview;
  };
  const shift = async (kind, points, cancel, checkPreview) => {
    const start = await until(() => mousePoint(handle(kind)).catch(() => undefined), 'the selected ' + kind + ' ruler marker is reachable');
    const sign = kind === 'right' ? -1 : 1;
    return drag(start, { x: start.x + sign * points * scale * (96 / 72), y: start.y }, cancel, checkPreview);
  };
  const before = await geometry();
  const canceled = await shift('first', 12, true, async preview => {
    assert.match(preview, /12 pt/u);
    await waitGeometry({ ...before, first: before.first + 12 });
    assert.equal((await status()).cursor, origin.cursor);
  });
  assert.deepEqual(await geometry(), before);
  assert.equal((await status()).cursor, origin.cursor);
  assert.equal(await evaluate('Boolean(document.querySelector(".word-ruler-guide"))'), false);
  const step = async (kind, distance, state) => {
    const cursor = (await status()).cursor;
    const preview = await shift(kind, distance);
    await until(async () => (await status()).cursor === cursor + 1, 'one ruler gesture produces one transaction');
    const result = await waitGeometry(state);
    return { kind, preview, result };
  };
  const first = await step('first', 24, { ...before, first: before.first + 24 });
  const hanging = await step('hanging', 36, { ...before, first: before.first - 12, left: before.left + 36 });
  assert.ok(Math.abs(first.result.first + first.result.left - hanging.result.first - hanging.result.left) < .51);
  const left = await step('left', 18, { ...hanging.result, left: hanging.result.left + 18 });
  const right = await step('right', 30, { ...left.result, right: left.result.right + 30 });
  const rightLimit = await shift('right', 400, true, async preview => {
    assert.match(preview, /已达限值/u);
    assert.deepEqual(await geometry(), right.result);
    await shot('docx-ruler-right-indent-limit');
  });
  assert.deepEqual(await geometry(), right.result);
  await mouseClick(action('撤销'));
  await waitGeometry(left.result);
  await mouseClick(action('重做'));
  await waitGeometry(right.result);

  const type = '.office-ruler .word-ruler-tab-type';
  const tab = track + ' .word-ruler-tab-stop';
  const existing = await evaluate('document.querySelectorAll(' + JSON.stringify(tab) + ').length');
  assert.equal(existing, 0);
  const beforeTypes = (await status()).cursor;
  const types = [];
  for (const name of ['左对齐', '居中', '右对齐', '小数点', '竖线', '左对齐', '居中']) {
    const label = await evaluate('document.querySelector(' + JSON.stringify(type) + ').getAttribute("aria-label")');
    assert.ok(label.endsWith(name), label);
    types.push(label);
    if (types.length === 6) {
      assert.equal(await evaluate(`document.activeElement === document.querySelector(${JSON.stringify(type)})`), true);
      await press(' ', 'Space', 32);
    } else if (types.length < 7) await mouseClick(type).catch(async error => {
      console.error(await evaluate(`(() => {
        const node = document.querySelector(${JSON.stringify(type)});
        const box = node.getBoundingClientRect();
        const hit = document.elementFromPoint(box.left + box.width / 2, box.top + box.height / 2);
        return { hidden: node.hidden, box: box.toJSON(), parent: node.parentElement.outerHTML.slice(0, 350),
          hit: hit?.outerHTML.slice(0, 350), active: document.activeElement?.outerHTML.slice(0, 200) };
      })()`));
      await shot('docx-ruler-tab-type-hit-diagnostic');
      throw error;
    });
  }
  assert.equal((await status()).cursor, beforeTypes);
  const stopsForm = '.form-popover input[aria-label="制表位位置（pt）"]';
  await press('Enter', 'Enter', 13, 1);
  await observe(stopsForm);
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".form-popover")'), 'Escape closes the tab stop settings');
  const shortcut = await mousePoint(type);
  for (const clickCount of [1, 2]) {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...shortcut, button: 'left', buttons: 1, clickCount });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...shortcut, button: 'left', clickCount });
  }
  await observe(stopsForm);
  await shot('docx-ruler-tab-settings-anchor');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".form-popover")'), 'closing tab settings retains the chosen tab type');
  assert.match(await evaluate(`document.querySelector(${JSON.stringify(type)}).getAttribute('aria-label')`), /居中$/u);
  const leftPoint = await mousePoint(handle('left'));
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...leftPoint, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...leftPoint, button: 'right', clickCount: 1 });
  await observe('.form-popover input[aria-label="左缩进（pt）"]');
  await shot('docx-ruler-left-handle-paragraph-settings');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".form-popover")'), 'closing paragraph settings leaves the original native geometry');
  assert.equal((await status()).cursor, beforeTypes);
  const content = await until(() => evaluate(`(() => {
    const page = document.querySelector(${JSON.stringify(paper)});
    const track = document.querySelector(${JSON.stringify(track)}).getBoundingClientRect();
    const left = parseFloat(getComputedStyle(page).getPropertyValue('--page-left')) || 0;
    const x = track.left + (left + 160) * track.width / page.offsetWidth;
    const y = track.top + Math.min(5, track.height / 2);
    const hit = document.elementFromPoint(x, y);
    return track.width > 0 && hit?.closest('.word-ruler-x') && { x, y };
  })()`), 'a fully measured empty mark on the actual horizontal ruler receives the pointer');
  const insertionHit = await evaluate(`(() => {
    const point = ${JSON.stringify(content)};
    const node = document.elementFromPoint(point.x, point.y);
    return { active: document.activeElement?.className, target: node?.outerHTML.slice(0, 280),
      inRuler: Boolean(node?.closest('.word-ruler-x')),
      paper: document.querySelector(${JSON.stringify(paper)}).getBoundingClientRect().toJSON() };
  })()`);
  assert.ok(insertionHit.inRuler, JSON.stringify(insertionHit));
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...content, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...content, button: 'left', clickCount: 1 });
  await observe(tab).catch(async error => {
    console.error('Tab stop insertion', insertionHit, await status(), await evaluate(`({
      notice: document.querySelector('#notice').textContent,
      state: document.querySelector('.word-ruler-tab-type')?.getAttribute('aria-label'),
      selection: getSelection().focusNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph,
    })`));
    throw error;
  });
  const label = () => evaluate(`document.querySelector(${JSON.stringify(tab)})?.getAttribute('aria-label')`);
  const initialTab = await label();
  assert.match(initialTab, /120(?:\.\d+)? pt$/u);
  let start = await mousePoint(tab);
  await drag(start, { x: start.x + 40 * scale, y: start.y }, true);
  assert.equal(await label(), initialTab);
  start = await mousePoint(tab);
  await drag(start, { x: start.x + 40 * scale, y: start.y });
  const movedTab = await until(async () => {
    const name = await label();
    return name && name !== initialTab && name;
  }, 'moving a tab updates its logical position');
  start = await mousePoint(tab);
  const deletingTab = await drag(start, { x: start.x, y: start.y + 44 }, false, async preview => {
    assert.match(preview, /松开删除制表位/u);
    assert.equal(await label(), movedTab);
    await shot('docx-ruler-tab-stop-delete-preview');
  });
  await until(async () => !(await label()), 'dragging outside the ruler removes the tab stop');
  await mouseClick(action('撤销'));
  await until(async () => (await label()) === movedTab, 'undo restores the deleted tab');
  await mouseClick(action('重做'));
  await until(async () => !(await label()), 'redo removes the tab');
  await mouseClick(action('撤销'));
  await until(async () => (await label()) === movedTab, 'restore the moved tab before saving');
  await shot('docx-ruler-indents-and-tabs');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  const p = xml.match(/<w:p\b[^>]*w14:paraId="00004603"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.ok(p?.includes('w:hanging="240"'));
  assert.match(p, /<w:tab w:val="center" w:pos="(?:29[89]0|30[01]0)"/u);
  await reopenSavedOffice(source, selector);
  await waitGeometry(right.result);
  await shot('docx-ruler-layout-reopened');
  if (context.savedChecklistSamples) copyFileSync(join(project, source),
    join(context.savedChecklistSamples, 'docx-46-single-paragraph-ruler.docx'));
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe('.document-body[data-word-paper-editor]');
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  if (await evaluate('document.querySelector(".office-ruler").hidden')) await mouseClick(action('标尺'));
  await observe('.office-ruler:not([hidden]) ' + track);
  const next = paragraph('04');
  const startSelection = await clickGlyph(selector, 1);
  const endSelection = await evaluate(`(() => {
    const run = document.querySelector(${JSON.stringify(next)}).querySelector('.word-run');
    const range = new Range();
    range.setStart(run.firstChild, 8);
    range.collapse(true);
    const box = range.getBoundingClientRect();
    return { x: box.left, y: box.top + box.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...startSelection, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...endSelection, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...endSelection, button: 'left', clickCount: 1 });
  await until(() => evaluate(`getSelection().toString().includes('keep the bold witness') && getSelection().toString().includes('Soft')`),
    'the ruler starts with one native selection across two formatted paragraphs');
  await observe(handle('first') + '[data-word-indent-mixed]').catch(async error => {
    console.error(await evaluate(`(() => {
      const selection = getSelection();
      const node = document.querySelector(${JSON.stringify(handle('first'))});
      return { focus: selection?.focusNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph,
        anchor: selection?.anchorNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph,
        value: node?.outerHTML, source: document.querySelector(${JSON.stringify(selector)})?.style.textIndent,
        end: document.querySelector(${JSON.stringify(next)})?.style.textIndent };
    })()`));
    throw error;
  });
  assert.match(await evaluate(`document.querySelector(${JSON.stringify(handle('first'))}).getAttribute("aria-valuetext")`), /2 个段落/u);
  const both = () => evaluate(`[${[selector, next].map(node => `document.querySelector(${JSON.stringify(node)})`).join(',')}]
    .map(p => ({ first: parseFloat(p.style.textIndent) || 0, left: parseFloat(p.style.marginLeft) || 0 }))`);
  const mixed = await both();
  assert.notDeepEqual(mixed[0], mixed[1]);
  const verify = rows => until(async () => JSON.stringify(await both()) === JSON.stringify(rows),
    'the selected paragraphs each retain their relative indent');
  const selectedStatus = (await status()).cursor;
  const firstDelta = mixed.map(row => ({ ...row, first: row.first + 8 }));
  await shift('first', 8, true, async preview => {
    await verify(firstDelta);
    assert.match(preview, /2 个段落/u);
    assert.equal((await status()).cursor, selectedStatus);
  });
  await verify(mixed);
  await shift('first', 8);
  await verify(firstDelta);
  const hangingDelta = firstDelta.map(row => ({ first: row.first - 12, left: row.left + 12 }));
  await shift('hanging', 12);
  await verify(hangingDelta);
  const leftDelta = hangingDelta.map(row => ({ ...row, left: row.left + 6 }));
  await shift('left', 6);
  await verify(leftDelta);
  assert.equal((await status()).cursor, selectedStatus + 3);
  await visit('撤销');
  await verify(hangingDelta);
  await visit('撤销');
  await verify(firstDelta);
  await visit('撤销');
  await verify(mixed);
  await visit('重做');
  await verify(firstDelta);
  await visit('重做');
  await verify(hangingDelta);
  await visit('重做');
  await verify(leftDelta);
  await shot('docx-ruler-mixed-paragraphs-applied');
  await saveDocument();
  const packageXml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  for (const [index, row] of leftDelta.entries()) {
    const id = index === 0 ? '00004603' : '00004604';
    const node = new RegExp('<w:p\\b[^>]*w14:paraId="' + id + '"[^>]*>[\\s\\S]*?<\\/w:p>', 'u').exec(packageXml)?.[0];
    assert.match(node, new RegExp('w:(?:left|start)="' + (row.left * 20) + '"', 'u'));
    const key = row.first >= 0 ? 'firstLine' : 'hanging';
    assert.ok(node.includes('w:' + key + '="' + (Math.abs(row.first) * 20) + '"'));
  }
  await reopenSavedOffice(source, selector);
  await verify(leftDelta);
  record('paper-ruler', source, { fixture: source, before, canceled, first, hanging, left, right, rightLimit,
    types, initialTab, movedTab, deletingTab, mixed, firstDelta, hangingDelta, leftDelta });
  passed('DOCX-004-to-009-ruler-geometry-mixed-paragraphs-and-tab-roundtrip');
}

export async function checkDocxPaperProjection(context) {
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, text, expect, typing, cursor, status, record } = driver(context);
  const zoom = '.word-zoom-controls';
  const slider = zoom + ' input[type=range]';
  const field = zoom + ' input[data-zoom]';
  const selector = paragraph('03');
  await resize(1440, 920);
  await scenario(source);
  const before = await text(selector);
  const baseline = await status();
  const percentage = () => evaluate(`document.querySelector(${JSON.stringify(field)}).value`);
  const change = (percent) => until(async () => (await percentage()) === percent + '%'
    && await evaluate(`document.querySelector(${JSON.stringify(slider)}).valueAsNumber === ${percent}`), 'zoom shows ' + percent + '%');
  await mouseClick(zoom + ' button[aria-label="原始大小"]');
  await change(100);
  await mouseClick(zoom + ' button[aria-label="放大"]');
  await change(110);
  await mouseClick(zoom + ' button[aria-label="缩小"]');
  await change(100);
  await mouseClick(field);
  const modifiers = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
    modifiers, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
  await typing('135');
  assert.equal(await percentage(), '135', 'typing replaces the editable percentage');
  await press('Enter', 'Enter', 13);
  await change(135);
  await mouseClick(slider);
  const beforeKey = parseInt(await percentage(), 10);
  await press(beforeKey < 400 ? 'ArrowRight' : 'ArrowLeft', beforeKey < 400 ? 'ArrowRight' : 'ArrowLeft', beforeKey < 400 ? 39 : 37);
  await change(beforeKey + (beforeKey < 400 ? 1 : -1));
  await mouseClick(zoom + ' button[aria-label="适应整页"]');
  await until(() => evaluate(`document.querySelector(${JSON.stringify(zoom + ' button[aria-label="适应整页"]')}).getAttribute('aria-pressed') === 'true'`),
    'fit-page action is selected');
  await mouseClick(zoom + ' button[aria-label="原始大小"]');
  await change(100);

  const offset = 'Break here: keep'.length;
  const click = await clickGlyph(selector, offset);
  const starting = await cursor();
  assert.equal(starting.offset, offset);
  const rect = () => evaluate(`(() => {
    const page = document.querySelector(${JSON.stringify(paper)});
    const box = page.getBoundingClientRect();
    return { left: box.left, top: box.top, width: box.width, height: box.height };
  })()`);
  const first = await rect();
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...click, deltaX: 0, deltaY: -160, modifiers: 2 });
  await change(131);
  const next = await rect();
  const anchorAfter = {
    x: next.left + (click.x - first.left) / first.width * next.width,
    y: next.top + (click.y - first.top) / first.height * next.height,
  };
  assert.ok(Math.abs(anchorAfter.x - click.x) <= 1, JSON.stringify({ click, anchorAfter, first, next }));
  assert.ok(Math.abs(anchorAfter.y - click.y) <= 1, JSON.stringify({ click, anchorAfter, first, next }));
  assert.deepEqual(await cursor(), starting);
  await shot('docx-paper-ctrl-wheel-anchor');

  await press('b', 'KeyB', 66, process.platform === 'darwin' ? 4 : 2);
  await until(() => evaluate(`document.querySelector(${JSON.stringify(action('加粗'))}).getAttribute('aria-pressed') === 'false'`),
    'the document formatting shortcut applies once at the collapsed caret');
  assert.equal((await status()).cursor, baseline.cursor);
  await typing('锚');
  const expected = before.slice(0, offset) + '锚' + before.slice(offset);
  await expect(selector, expected);
  const added = () => evaluate(`[...document.querySelector(${JSON.stringify(selector)}).children]
    .filter(node => node.textContent === '锚').map(node => [node.style.color, node.style.fontWeight])`);
  assert.deepEqual(await added(), [['rgb(150, 53, 81)', '']]);
  await mouseClick(action('撤销'));
  await expect(selector, before);
  await mouseClick(action('重做'));
  await expect(selector, expected);
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, source)));
  assert.match(strFromU8(archive['word/document.xml']),
    /<w:rPr><w:b w:val="0"\/><w:color w:val="963551"\/>[^<]*(?:<[^>]+\/>)*<\/w:rPr><w:t\b[^>]*>锚<\/w:t>/u);
  await reopenSavedOffice(source, selector);
  await expect(selector, expected);
  assert.deepEqual(await added(), [['rgb(150, 53, 81)', '']]);
  record('paper-projection', source, { fixture: source, click, anchorAfter, first, next, starting, expected });
  passed('DOCX-UI-012-zoom-and-pointer-anchor', 'DOCX-UI-026-typing-format-shortcut');
}

export async function checkDocxPaperNativeWindow(context) {
  const { call, desktopPid, evaluate, mouseClick, resize, shot, until, saveDocument, reopenSavedOffice, project } = context;
  const { scenario, clickGlyph, typing, expect, status, history, record } = driver(context);
  assert.equal(process.platform, 'darwin');
  assert.equal(process.env.MOKREW_TEST_DESKTOP_VISIBLE, '1');
  const shape = () => evaluate(`({ innerWidth, innerHeight, outerWidth, outerHeight, devicePixelRatio, screenX, screenY,
    scroll: document.querySelector('.document-body').scrollTop, selected: getSelection().toString(),
    zoom: document.querySelector('.word-zoom-controls input[data-zoom]').value })`);
  const size = async (width, height) => {
    assert.ok(Number.isInteger(desktopPid));
    await promisify(execFile)('/usr/bin/osascript', ['-e', 'tell application "System Events"',
      '-e', 'tell first application process whose unix id is ' + desktopPid,
      '-e', 'set size of window 1 to {' + width + ', ' + height + '}',
      '-e', 'end tell', '-e', 'end tell'], { timeout: 7000 });
    return until(async () => {
      const current = await shape();
      return current.outerWidth === width && current.outerHeight === height && current;
    }, 'the isolated macOS application is resized to ' + width + ' by ' + height);
  };
  await call('Emulation.clearDeviceMetricsOverride');
  await scenario(source);
  const line = paragraph('02');
  const selection = 'bravo';
  const first = await clickGlyph(line, 8, [1, 2]);
  const original = await shape();
  assert.equal(original.selected, selection);
  assert.ok(original.devicePixelRatio > 1);
  const baseline = await status();
  await shot('docx-native-retina-original-size');
  const narrow = await size(760, 705);
  assert.equal(narrow.devicePixelRatio, original.devicePixelRatio);
  assert.equal(narrow.selected, selection);
  assert.ok(parseInt(narrow.zoom, 10) < parseInt(original.zoom, 10), 'natural zoom fits the narrower native window');
  const narrowHit = await clickGlyph(line, 8, [1, 2]);
  assert.equal((await shape()).selected, selection);
  await shot('docx-native-retina-resized');
  await mouseClick('.word-zoom-controls button[aria-label="原始大小"]');
  await until(async () => (await shape()).zoom === '100%', 'a manual scale still applies in the resized window');
  const restored = await size(original.outerWidth, original.outerHeight);
  assert.equal(restored.selected, selection);
  assert.equal(restored.zoom, '100%');
  await resize(restored.innerWidth, restored.innerHeight);
  const emulatedHit = await clickGlyph(line, 8, [1, 2]);
  const emulated = await shape();
  assert.equal(emulated.devicePixelRatio, 1);
  assert.equal(emulated.selected, selection);
  assert.equal(emulated.zoom, restored.zoom);
  await call('Emulation.clearDeviceMetricsOverride');
  const returned = await shape();
  assert.equal(returned.devicePixelRatio, original.devicePixelRatio);
  assert.equal(returned.selected, selection);
  let displays;
  const displayFile = process.env.MOKREW_DOCX_SECOND_DISPLAY;
  if (displayFile) {
    const { main, secondary } = JSON.parse(readFileSync(displayFile, 'utf8'));
    assert.notEqual(main.id, secondary.id);
    const position = (x, y) => promisify(execFile)('/usr/bin/osascript', ['-e', 'tell application "System Events"',
      '-e', 'tell first application process whose unix id is ' + desktopPid,
      '-e', 'set position of window 1 to {' + x + ', ' + y + '}',
      '-e', 'end tell', '-e', 'end tell'], { timeout: 7000 });
    await position(secondary.x + 32, secondary.y + 52);
    const moved = await until(async () => {
      const current = await shape();
      return current.devicePixelRatio === 1 && current.screenX >= secondary.x && current.screenX < secondary.x + secondary.width && current;
    }, 'WindowServer moves the actual Electron window onto the second display at its native 1x scale');
    assert.equal(moved.selected, selection);
    assert.equal(moved.zoom, returned.zoom);
    const hit = await clickGlyph(line, 8, [1, 2]);
    assert.equal((await shape()).selected, selection);
    await shot('docx-actual-window-on-virtual-second-display');
    await position(main.x + 32, main.y + 52);
    const back = await until(async () => {
      const current = await shape();
      return current.devicePixelRatio === original.devicePixelRatio && current.screenX >= main.x && current.screenX < main.x + main.width && current;
    }, 'the window returns to the actual primary display and its HiDPI scale');
    assert.equal(back.selected, selection);
    assert.equal(back.zoom, returned.zoom);
    await shot('docx-actual-window-returned-from-second-display');
    const maximize = enabled => promisify(execFile)('/usr/bin/osascript', ['-e', 'tell application "System Events"',
      '-e', 'tell first application process whose unix id is ' + desktopPid,
      '-e', 'set value of attribute "AXFullScreen" of window 1 to ' + String(enabled),
      '-e', 'end tell', '-e', 'end tell'], { timeout: 7000 });
    let expanded;
    try {
      await maximize(true);
      expanded = await until(async () => {
        const current = await shape();
        return current.outerWidth >= main.width - 4 && current && current.devicePixelRatio === back.devicePixelRatio && current;
      }, 'the isolated native window fills the primary display');
      assert.equal(expanded.selected, selection);
      assert.equal(expanded.zoom, returned.zoom);
      await shot('docx-native-window-maximized-on-primary-display');
    } finally {
      await maximize(false);
    }
    const unmaximized = await until(async () => {
      const current = await shape();
      return current.outerWidth === back.outerWidth && current.outerHeight === back.outerHeight && current;
    }, 'the native window restores its size after leaving full screen');
    assert.equal(unmaximized.selected, selection);
    displays = { main, secondary, moved, hit, back, expanded, unmaximized };
  }
  assert.equal((await status()).revision, baseline.revision);
  const before = 'Alpha bravo charlie delta';
  const after = before.replace(selection, 'retina');
  await typing('retina');
  await expect(line, after);
  await history('撤销');
  await expect(line, before);
  await history('重做');
  await expect(line, after);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(xml, /<w:p\b[^>]*w14:paraId="00004602"[^>]*>[\s\S]*?retina/u);
  await reopenSavedOffice(source, line);
  await expect(line, after);
  await shot('docx-native-retina-saved-reopened');
  record('paper-native-window', source, { original, narrow, restored, emulated, returned, first, narrowHit, emulatedHit, displays, after });
  context.passed('DOCX-UI-001-native-retina-coordinate-hit', 'DOCX-UI-031-native-macos-window-resize');
}

export async function checkDocxPaperTouch(context) {
  const { evaluate, call, resize, until, shot, saveDocument, reopenSavedOffice, toggleMax, project, activeDocument, host, passed, ui } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const line = paragraph('02');
  const panel = '.word-touch-selection';
  const handle = panel + ' [data-word-touch-handle="end"]:not([hidden])';
  const emulation = enabled => call('Emulation.setTouchEmulationEnabled', { enabled, maxTouchPoints: 2 });
  const input = (type, touchPoints = []) => call('Input.dispatchTouchEvent', { type, touchPoints });
  const contact = (x, y, id = 1) => ({ x, y, id, radiusX: 5, radiusY: 5, force: .8 });
  const glyph = offset => evaluate(`(() => {
    const node = ${ui(line)};
    const text = document.createTreeWalker(node, NodeFilter.SHOW_TEXT).nextNode();
    const range = new Range();
    range.setStart(text, ${offset});
    range.collapse(true);
    const box = range.getBoundingClientRect();
    return { x: box.left + .2, y: box.top + box.height / 2 };
  })()`);
  const selection = () => evaluate('getSelection().toString()');
  const zoom = () => evaluate('document.querySelector(".word-zoom-controls input[data-zoom]").value');
  const outline = () => evaluate(`document.querySelector(${JSON.stringify(paper)}).getBoundingClientRect().toJSON()`);
  await resize(1500, 960);
  await scenario(source);
  await emulation(true);
  const initial = await status();
  const pressPoint = await glyph(8);
  await input('touchStart', [contact(pressPoint.x, pressPoint.y)]);
  await until(async () => await selection() === 'bravo', 'a trusted long press selects the touched word');
  await input('touchEnd');
  await observe('[role=menuitem][aria-label="复制"]');
  await observe(handle);
  assert.equal((await status()).cursor, initial.cursor);
  await shot('docx-touch-word-menu');
  await press('Escape', 'Escape', 27);
  const resizeHandle = await evaluate(`(() => {
    const box = ${ui(handle)}.getBoundingClientRect();
    return { x: box.left + box.width / 2, y: box.top + 7 };
  })()`);
  const extend = await glyph(19);
  await input('touchStart', [contact(resizeHandle.x, resizeHandle.y)]);
  await input('touchMove', [contact(extend.x, extend.y)]);
  await input('touchEnd');
  await until(async () => await selection() === 'bravo charlie', 'dragging the touch handle extends the original paper range');
  await shot('docx-touch-selection-handles');
  const startScale = await zoom();
  const before = await outline();
  const midpoint = await glyph(13);
  await input('touchStart', [contact(midpoint.x - 80, midpoint.y), contact(midpoint.x + 80, midpoint.y, 2)]);
  await input('touchMove', [contact(midpoint.x - 100, midpoint.y), contact(midpoint.x + 100, midpoint.y, 2)]);
  await input('touchEnd');
  const newScale = await until(async () => {
    const value = await zoom();
    return parseInt(value, 10) >= parseInt(startScale, 10) * 1.2 && value;
  }, 'the document pinch updates its own zoom controls');
  const after = await outline();
  const projected = { x: after.left + (midpoint.x - before.left) / before.width * after.width,
    y: after.top + (midpoint.y - before.top) / before.height * after.height };
  assert.ok(Math.hypot(projected.x - midpoint.x, projected.y - midpoint.y) <= 2);
  assert.equal(await selection(), 'bravo charlie');
  assert.equal((await status()).cursor, initial.cursor);
  await emulation(false);
  await toggleMax(false);
  await scenario(tableIme);
  const table = await evaluate(`Array.from(document.querySelectorAll('table[data-word-table]'))
    .find(node => node.textContent.includes('Primary seal check')).dataset.wordTable`);
  const grid = paper + ' table[data-word-table=' + JSON.stringify(table) + ']';
  const widths = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.blocks
    .find(block => block.id === table).columnWidths;
  const points = await evaluate(`(() => {
    const row = ${ui(grid)}.rows[1];
    row.scrollIntoView({ block: 'center' });
    const resize = row.cells[0].getBoundingClientRect();
    const select = row.cells[1].getBoundingClientRect();
    const viewport = row.closest('.document-body');
    return { boundary: { x: resize.right - 1, y: resize.top + resize.height / 2 },
      band: { x: select.left + 7, y: select.top + select.height / 2 }, cell: row.cells[1].dataset.wordCell,
      scroll: { left: viewport.scrollLeft, top: viewport.scrollTop, behavior: 'instant' } };
  })()`);
  const { boundary, band } = points;
  const startWidths = await widths();
  const beforePen = await status();
  await evaluate(`(() => {
    window.wordDeviceEvents = [];
    for (const type of ['pointerdown', 'pointerup', 'pointercancel', 'contextmenu']) window.addEventListener(type, event => wordDeviceEvents.push({
      type, x: event.clientX, y: event.clientY, device: event.pointerType, time: event.timeStamp, trusted: event.isTrusted }), { capture: true });
  })()`);
  const pointer = (pointerType, type, at, buttons) => call('Input.dispatchMouseEvent', { type, ...at, buttons, pointerType,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const wholeCells = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(grid + ' [data-word-cell-selected]')})]
    .map(cell => cell.dataset.wordCell)`);
  const noGuide = () => evaluate('!document.querySelector(".word-column-guide")');
  const target = { ...boundary, x: boundary.x + 24 };
  await emulation(true);
  await input('touchStart', [contact(boundary.x, boundary.y)]);
  await input('touchMove', [contact(target.x, target.y)]);
  assert.equal(await noGuide(), true);
  await input('touchEnd');
  await input('touchStart', [contact(band.x, band.y)]);
  await input('touchEnd');
  assert.deepEqual(await wholeCells(), []);
  assert.equal((await status()).cursor, beforePen.cursor);
  assert.deepEqual(await widths(), startWidths);
  const touchMenu = await evaluate('Boolean(' + ui('.menu [role=menuitem][aria-label="复制"]') + ')');
  if (touchMenu) await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".overlay-layer .backdrop")'), 'the touch context menu releases the paper before mouse replay');
  await emulation(false);
  await evaluate(`document.querySelector('.document-body').scrollTo(${JSON.stringify(points.scroll)})`);
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await pointer('mouse', 'mouseMoved', band, 0);
  await pointer('mouse', 'mouseMoved', boundary, 0);
  const hover = () => evaluate('document.querySelector(".document-body").dataset.wordTableEdge');
  await until(async () => await hover() === 'column', 'mouse hover at the shared coordinate hits the column edge').catch(async error => {
    console.error(await evaluate(`(() => {
      const cell = ${ui(grid)}.rows[1].cells[0];
      const viewport = cell.closest('.document-body');
      const hit = document.elementFromPoint(${boundary.x}, ${boundary.y});
      return { points: ${JSON.stringify(points)}, events: window.wordDeviceEvents,
        currentBox: cell.getBoundingClientRect().toJSON(), scroll: [viewport.scrollLeft, viewport.scrollTop],
        hit: hit?.outerHTML.slice(0, 260), edge: viewport.dataset.wordTableEdge };
    })()`));
    await shot('docx-shared-device-coordinate-diagnostic');
    throw error;
  });
  await pointer('mouse', 'mousePressed', boundary, 1);
  await pointer('mouse', 'mouseMoved', target, 1);
  await observe('.word-column-guide');
  await shot('docx-mouse-table-boundary-guide');
  await press('Escape', 'Escape', 27);
  await pointer('mouse', 'mouseReleased', target, 0);
  assert.equal(await noGuide(), true);
  assert.equal((await status()).cursor, beforePen.cursor);
  await pointer('mouse', 'mousePressed', band, 1);
  await pointer('mouse', 'mouseReleased', band, 0);
  await until(async () => (await wholeCells()).join(',') === points.cell, 'the mouse selects the whole cell at the same band');
  await shot('docx-mouse-table-adjacent-whole-cell-band');
  await press('Escape', 'Escape', 27);
  await press('Escape', 'Escape', 27);
  assert.deepEqual(await wholeCells(), []);
  await pointer('pen', 'mouseMoved', boundary, 0);
  await pointer('pen', 'mousePressed', boundary, 1);
  await pointer('pen', 'mouseMoved', target, 1);
  await observe('.word-column-guide');
  await shot('docx-pen-adjusts-near-touch-boundary');
  await pointer('pen', 'mouseReleased', target, 0);
  const finalWidths = await until(async () => {
    const current = await widths();
    return current[0] > startWidths[0] && current;
  }, 'the same boundary resizes through the pen route');
  assert.equal((await status()).cursor, beforePen.cursor + 1);
  const events = await evaluate('wordDeviceEvents');
  const hit = (device, point) => events.some(event => event.type === 'pointerdown' && event.device === device && event.trusted
    && Math.hypot(event.x - point.x, event.y - point.y) < 1.5);
  for (const device of ['touch', 'mouse', 'pen']) assert.ok(hit(device, boundary));
  for (const device of ['touch', 'mouse']) assert.ok(hit(device, band));
  await history('撤销');
  await until(async () => JSON.stringify(await widths()) === JSON.stringify(startWidths), 'undo restores the original native grid');
  await history('重做');
  await until(async () => JSON.stringify(await widths()) === JSON.stringify(finalWidths), 'redo restores the pen adjustment');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, tableIme)))['word/document.xml']);
  assert.match(xml, new RegExp('w:gridCol w:w="' + Math.round(finalWidths[0] * 20) + '"', 'u'));
  await reopenSavedOffice(tableIme, grid);
  assert.deepEqual(await widths(), finalWidths);
  await shot('docx-pen-grid-reopened');
  record('paper-touch-pen', tableIme, { source, tableIme, pressPoint, resizeHandle, extend, midpoint, projected, startScale,
    newScale, boundary, band, touchMenu, startWidths, finalWidths, events, device: 'Chromium touch and pen emulation on the desktop build' });
  passed('DOCX-UI-034-virtual-touch-selection-menu-pinch-and-shared-table-hit-points');
}

export async function checkDocxPaperMargins(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, cursor, status, record } = driver(context);
  await resize(1490, 960);
  await scenario(source);
  await clickGlyph(paragraph('03'), 5);
  const selected = await cursor();
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  const grip = side => '.word-ruler [data-word-ruler-margin=' + JSON.stringify(side) + ']:not([hidden])';
  await observe(grip('left'));
  const baseline = await status();
  const layout = () => evaluate(`(() => {
    const s = getComputedStyle(document.querySelector(${JSON.stringify(paper)}));
    return [s.paddingLeft, s.paddingTop, s.paddingRight, s.paddingBottom].map(value => Math.round(parseFloat(value) * .75 * 20) / 20);
  })()`);
  const prior = await layout();
  const drag = async (side, dx, dy, cancel) => {
    const origin = await until(() => mousePoint(grip(side)).catch(() => undefined),
      'the ' + side + ' ruler margin is visible and can receive pointer input').catch(async error => {
      console.error(await evaluate(`(() => {
        const control = document.querySelector(${JSON.stringify(grip(side))});
        const rect = control.getBoundingClientRect();
        return { side: control.dataset.wordRulerMargin, rect: rect.toJSON(), track: control.parentElement.getBoundingClientRect().toJSON(),
          target: document.elementFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2)?.outerHTML.slice(0, 240) };
      })()`));
      await shot('docx-margin-' + side + '-pointer-diagnostic');
      throw error;
    });
    const to = { x: origin.x + dx, y: origin.y + dy };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...origin, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, button: 'left', buttons: 1 });
    const value = await until(() => evaluate('document.querySelector(".word-margin-guide")?.innerText'), 'the margin guide has a point reading');
    if (cancel) await press('Escape', 'Escape', 27);
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
    return { side, origin, to, value };
  };
  const cancelled = await drag('left', 20, 0, true);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.deepEqual(await layout(), prior);
  const limit = await drag('left', 650, 0, true);
  assert.match(limit.value, /已达限值/u);
  assert.deepEqual(await layout(), prior);
  const left = await drag('left', 24, 0);
  const moved = await until(async () => {
    const value = await layout();
    return value[0] > prior[0] + 15 && value;
  }, 'dragging the horizontal margin changes the section geometry');
  assert.equal(moved[1], prior[1]);
  await mouseClick(action('撤销'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(prior), 'undo restores the original section margins');
  await mouseClick(action('重做'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(moved), 'redo restores the horizontal margin');
  const top = await drag('top', 0, 22);
  const topLayout = await until(async () => {
    const value = await layout();
    return value[1] > prior[1] + 13 && value;
  }, 'dragging the vertical ruler changes the same section top margin');
  assert.equal(topLayout[0], moved[0]);
  assert.equal((await cursor()).id, selected.id);
  assert.equal((await cursor()).offset, selected.offset);
  await mouseClick(action('撤销'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(moved), 'undo the top margin only');
  await mouseClick(action('重做'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(topLayout), 'redo the top margin');
  const right = await drag('right', -20, 0);
  const rightLayout = await until(async () => {
    const value = await layout();
    return value[2] > prior[2] + 12 && value;
  }, 'dragging the right control changes only the right section margin');
  assert.deepEqual([rightLayout[0], rightLayout[1], rightLayout[3]], [topLayout[0], topLayout[1], topLayout[3]]);
  await evaluate(`(() => {
    const root = document.querySelector('.document-body');
    const sheet = document.querySelector(${JSON.stringify(paper)});
    root.scrollTop += sheet.getBoundingClientRect().bottom - root.getBoundingClientRect().bottom + 42;
  })()`);
  const bottom = await drag('bottom', 0, -24);
  const complete = await until(async () => {
    const value = await layout();
    return value[3] > prior[3] + 15 && value;
  }, 'scrolling to the lower edge exposes an independent bottom margin');
  assert.deepEqual(complete.slice(0, 3), rightLayout.slice(0, 3));
  await mouseClick(action('撤销'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(rightLayout), 'undo the bottom margin only');
  await mouseClick(action('撤销'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(topLayout), 'undo the right margin only');
  await mouseClick(action('重做'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(rightLayout), 'redo the right margin');
  await mouseClick(action('重做'));
  await until(async () => JSON.stringify(await layout()) === JSON.stringify(complete), 'redo the bottom margin');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  const native = xml.match(/<w:pgMar\b[^>]*>/u)?.[0];
  assert.match(native, new RegExp('w:left="' + Math.round(complete[0] * 20) + '"', 'u'));
  assert.match(native, new RegExp('w:top="' + Math.round(complete[1] * 20) + '"', 'u'));
  assert.match(native, new RegExp('w:right="' + Math.round(complete[2] * 20) + '"', 'u'));
  assert.match(native, new RegExp('w:bottom="' + Math.round(complete[3] * 20) + '"', 'u'));
  await reopenSavedOffice(source, paper);
  assert.deepEqual(await layout(), complete);
  await shot('docx-section-margins-reopened');
  record('paper-section-margins', source, { fixture: source, selected, prior, complete, cancelled, limit, left, top, right, bottom });
  passed('DOCX-003-horizontal-and-vertical-margin-roundtrip', 'DOCX-010-vertical-ruler-top-margin');
}

export async function checkDocxPaperMixedRuler(context) {
  const [, fixture] = paperFormattingMarkFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, until, passed,
    host, activeDocument } = context;
  const { scenario, observe, clickGlyph, status, history, record } = driver(context);
  const y = '.word-ruler-y:not([hidden])';
  const bottom = y + ' [data-word-ruler-margin="bottom"]:not([hidden])';
  const title = text => paper + ' p[data-paragraph=' + JSON.stringify(text) + ']';
  const measure = paragraph => evaluate(`(() => {
    const anchor = document.querySelector(${JSON.stringify(paragraph)});
    const sheet = anchor?.closest('.office-page');
    const track = document.querySelector(${JSON.stringify(y)});
    if (!sheet || !track) return;
    const rect = sheet.getBoundingClientRect(), marker = track.getBoundingClientRect();
    return { page: sheet.dataset.documentPage, section: sheet.dataset.section, size: rect.height, scale: rect.width / sheet.offsetWidth,
      top: rect.top, rulerTop: marker.top, height: marker.height, ticks: track.querySelectorAll('[data-word-tick]').length };
  })()`);
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.word.sections.map(item => [item.id, item.pageLayout.margins.bottom]);
  const readTwips = () => [...strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml'])
    .matchAll(/<w:pgMar\b[^>]*w:bottom="(\d+)"/gu)].map(match => Number(match[1]));
  const aligned = selector => until(async () => {
    const value = await measure(selector);
    return value && Math.abs(value.top - value.rulerTop) < 1 && Math.abs(value.height - value.size) < 1 && value;
  }, 'the physical vertical ruler follows the current section paper height and position').catch(async error => {
    console.error({ target: await measure(selector), pages: await evaluate(`[...document.querySelectorAll('.office-page')]
      .map(node => [node.dataset.documentPage, node.dataset.section, node.getBoundingClientRect().top, node.getBoundingClientRect().height])`) });
    await shot('docx-mixed-sectional-ruler-position-diagnostic');
    throw error;
  });
  await resize(1540, 960);
  await scenario(fixture);
  const authored = readTwips();
  const ids = await evaluate(`[...document.querySelectorAll('.office-page p[data-paragraph]')].map(node => [node.textContent, node.dataset.paragraph])`);
  const portrait = title(ids.find(([value]) => value === '纵向记录')[1]);
  const landscape = title(ids.find(([value]) => value === '横向设备台账')[1]);
  await clickGlyph(portrait, 1);
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  if (await evaluate(`document.querySelector(${JSON.stringify(action('标尺'))}).getAttribute('aria-pressed') !== 'true'`)) {
    await mouseClick(action('标尺'));
  }
  const first = await aligned(portrait);
  await evaluate(`document.querySelector(${JSON.stringify(landscape)}).closest('.office-page').scrollIntoView({block:'center', inline:'nearest'})`);
  const second = await aligned(landscape);
  assert.notEqual(first.section, second.section);
  assert.ok(first.ticks > second.ticks);
  await evaluate(`(() => {
    const sheet = document.querySelector(${JSON.stringify(landscape)}).closest('.office-page');
    const root = document.querySelector('.document-body');
    root.scrollTop += sheet.getBoundingClientRect().bottom - root.getBoundingClientRect().bottom + 45;
  })()`);
  const scrolled = await aligned(landscape);
  assert.notEqual(scrolled.top, second.top);
  const start = await until(() => mousePoint(bottom).catch(() => undefined), 'only the bottom page ruler receives the pointer on the landscape section');
  const end = {x: start.x, y: start.y - 24 * scrolled.scale};
  const margins = await model();
  const index = margins.findIndex(([section]) => section === second.section);
  assert.ok(index >= 0);
  const baseline = (await status()).cursor;
  await call('Input.dispatchMouseEvent', {type:'mousePressed', ...start, button:'left', buttons:1, clickCount:1});
  await call('Input.dispatchMouseEvent', {type:'mouseMoved', ...end, button:'left', buttons:1});
  await observe('.word-margin-guide');
  await shot('docx-landscape-section-bottom-margin-guide');
  await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...end, button:'left', clickCount:1});
  const expected = margins.map(([id, offset], i) => [id, offset + (i === index ? 18 : 0)]);
  const hasMargins = desired => until(async () => JSON.stringify(await model()) === JSON.stringify(desired),
    'only the selected section has the expected native bottom margin');
  await hasMargins(expected);
  assert.equal((await status()).cursor, baseline + 1);
  await history('撤销');
  await hasMargins(margins);
  await history('重做');
  await hasMargins(expected);
  await saveDocument();
  const native = readTwips();
  assert.deepEqual(native, authored.map((value, i) => i === index ? expected[i][1] * 20 : value));
  await reopenSavedOffice(fixture, '.office-page');
  await hasMargins(expected);
  await shot('docx-landscape-section-margin-reopened');
  record('paper-mixed-vertical-ruler', fixture, { fixture, first, second, scrolled, margins, expected, authored, native });
  passed('DOCX-010-mixed-section-vertical-scale-and-bottom-margin-native-roundtrip');
}

export async function checkDocxPaperGeometryTransactions(context) {
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, toggleMax, until, project, passed, host, activeDocument, ui } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const title = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  const paperRoot = '.document-body[data-word-paper-editor]';
  const guide = '.word-column-guide';
  await resize(1500, 940);
  await scenario(source);
  await toggleMax(false);
  await scenario(tableIme);
  const fixture = join(project, tableIme);
  const id = await evaluate(`Array.from(document.querySelectorAll('.document-body table[data-word-table]'))
    .find(table => table.textContent.includes('Primary seal check')).dataset.wordTable`);
  const table = paper + ' table[data-word-table=' + JSON.stringify(id) + ']';
  const native = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.blocks
    .find(item => item.id === id).columnWidths;
  const before = await status();
  const initial = await native();
  const modelEquals = expected => until(async () => JSON.stringify(await native()) === JSON.stringify(expected), 'native table geometry matches the accepted transaction');
  const event = (type, at, buttons) => call('Input.dispatchMouseEvent', { type, ...at, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const locate = column => evaluate(`(() => {
    const cell = ${ui(table)}.rows[1].cells[${column}];
    const root = ${ui(paperRoot)};
    root.scrollTop += cell.getBoundingClientRect().top - (root.getBoundingClientRect().top + root.clientHeight * .47);
    const box = cell.getBoundingClientRect();
    return { x: box.right - 1, y: box.top + box.height / 2 };
  })()`);
  await evaluate(`window.addEventListener('pointerdown', event => {
    if (event.target instanceof Element && event.target.closest(${JSON.stringify(paperRoot)})) window.docxCaptureId = event.pointerId;
  }, { capture: true })`);
  const held = () => evaluate(`${ui(paperRoot)}?.hasPointerCapture(window.docxCaptureId)`);
  const label = () => evaluate(`${ui(guide)}?.textContent`);
  const gone = () => until(() => evaluate(`!${ui(guide)}`), 'the stopped resize leaves no guide on the paper');
  const start = async (column, distance) => {
    const from = await locate(column);
    const to = { ...from, x: from.x + distance };
    await event('mouseMoved', from, 0);
    await event('mousePressed', from, 1);
    assert.equal(await held(), false);
    await event('mouseMoved', { ...from, x: from.x + 2 }, 1);
    assert.equal(await held(), false);
    await event('mouseMoved', to, 1);
    await observe(guide);
    await until(held, 'the real dragged edge captures the pointer after the threshold');
    return { from, to, proposed: await until(label, 'the captured edge displays its native width') };
  };
  const settle = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const first = await start(0, 24);
  await event('mouseMoved', { ...first.to, x: first.to.x - 11 }, 1);
  await until(async () => (await label()) !== first.proposed, 'a different dragged position takes effect');
  await event('mouseMoved', first.to, 1);
  await until(async () => (await label()) === first.proposed, 'returning to the same pointer repeats the original preview');
  const repeated = await evaluate(`[${ui(guide)}.style.left, ${ui(guide)}.style.top, ${ui(guide)}.textContent]`);
  await settle();
  assert.deepEqual(await evaluate(`[${ui(guide)}.style.left, ${ui(guide)}.style.top, ${ui(guide)}.textContent]`), repeated);
  const outside = await evaluate(`({ x: ${first.to.x + 16}, y: ${ui(paperRoot)}.getBoundingClientRect().top - 12 })`);
  await event('mouseMoved', outside, 1);
  const outsideWidth = await until(async () => {
    const value = await label();
    return value !== first.proposed && value;
  }, 'the captured guide follows the pointer beyond the paper viewport');
  assert.equal(await held(), true);
  await shot('docx-grid-capture-outside-viewport');
  await evaluate(`${ui(paperRoot)}.releasePointerCapture(window.docxCaptureId)`);
  await event('mouseMoved', { ...outside, x: outside.x - 3 }, 1);
  await gone();
  await event('mouseReleased', outside, 0);
  assert.equal(await held(), false);
  await modelEquals(initial);
  assert.equal((await status()).cursor, before.cursor);

  const tabDrag = await start(0, 21);
  await evaluate(`${ui(title(source))}.focus({ preventScroll: true })`);
  await press(' ', 'Space', 32);
  await until(() => evaluate(`document.querySelector('.tab[data-active=true] button.title')?.getAttribute('aria-label') === ${JSON.stringify(source)}`),
    'changing the active file during the drag leaves the original page');
  await gone();
  await event('mouseReleased', tabDrag.to, 0);
  await mouseClick(title(tableIme));
  await observe(paperRoot);
  await modelEquals(initial);
  assert.equal((await status()).cursor, before.cursor);

  await evaluate(`(() => {
    const fetch = window.fetch;
    let release;
    const wait = new Promise(resolve => { release = resolve });
    window.docxGeometryDelay = { ready: false, release };
    window.fetch = async (url, options) => {
      if (typeof options?.body !== 'string' || !options.body.includes('"action":"document.command"')) return fetch(url, options);
      window.fetch = fetch;
      const result = await fetch(url, options);
      window.docxGeometryDelay.ready = true;
      await wait;
      return result;
    };
  })()`);
  let accepted, stale;
  try {
    accepted = await start(0, 24);
    await event('mouseReleased', accepted.to, 0);
    await until(() => evaluate('docxGeometryDelay.ready'), 'the first geometry write is applied before the UI receives the response');
    const engine = await native();
    assert.ok(engine[0] > initial[0] && engine[1] < initial[1]);
    stale = await start(2, -22);
    await event('mouseReleased', stale.to, 0);
    await settle();
  } finally { await evaluate('docxGeometryDelay.release()') }
  const rejection = await until(() => evaluate('document.querySelector("#notice")?.textContent'), 'the stale geometry transaction reports the changed target');
  assert.match(rejection, /表格已更新/u);
  const committed = await native();
  assert.ok(committed[0] > initial[0] && committed[1] < initial[1]);
  assert.deepEqual(committed.slice(2), initial.slice(2));
  assert.equal((await status()).cursor, before.cursor + 1);
  await assert.rejects(host.runtime.dispatch('document.command', {
    id: await activeDocument(), revision: before.revision,
    command: { kind: 'word.resizeTableColumn', tableId: id, column: 2, measuredColumns: initial, delta: -16.5 },
  }), /版本|操作修改/u);
  assert.deepEqual(await native(), committed);
  await gone();
  await history('撤销');
  await modelEquals(initial);
  await history('重做');
  await modelEquals(committed);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(fixture))['word/document.xml']);
  assert.match(xml, new RegExp('<w:gridCol w:w="' + Math.round(committed[0] * 20) + '"', 'u'));
  await reopenSavedOffice(tableIme, table);
  await modelEquals(committed);
  await shot('docx-accepted-geometry-after-rejected-transaction');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(paperRoot);
  const open = await status();
  const hold = await start(0, 18);
  const protectedView = await host.runtime.dispatch('document.command', {
    id: await activeDocument(), revision: open.revision,
    command: { kind: 'word.setDocumentProtection', protection: { edit: 'readOnly', enforcement: true, formatting: false } },
  });
  assert.equal(protectedView.cursor, open.cursor + 1);
  await event('mouseReleased', hold.to, 0);
  await gone();
  await settle();
  await modelEquals(committed);
  assert.equal((await status()).revision, protectedView.revision);
  const readMode = 'button.document-mode[aria-label="只读"]';
  await observe(readMode);
  await mouseClick(readMode);
  await observe('button.document-mode[aria-label="编辑"]');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(paperRoot);
  const lockedEdge = await locate(0);
  await event('mouseMoved', lockedEdge, 0);
  assert.equal(await evaluate(`${ui(paperRoot)}.dataset.wordTableEdge`), undefined);
  const offered = await evaluate(`getComputedStyle(document.elementFromPoint(${lockedEdge.x}, ${lockedEdge.y})).cursor`);
  assert.notEqual(offered, 'col-resize');
  await shot('docx-table-protection-updated-after-held-gesture');
  await evaluate(`window.protectedGeometryTable = ${ui(table)}`);
  await history('撤销');
  await until(() => evaluate('!window.protectedGeometryTable.isConnected'), 'the workbench renders the undone permission state');
  await event('mouseMoved', await locate(0), 0);
  await until(() => evaluate(`${ui(paperRoot)}.dataset.wordTableEdge === 'column'`), 'undo restores the physical edge action');
  await evaluate(`window.permittedGeometryTable = ${ui(table)}`);
  await history('重做');
  await until(() => evaluate('!window.permittedGeometryTable.isConnected'), 'the workbench renders the restored protection');
  await event('mouseMoved', await locate(0), 0);
  assert.equal(await evaluate(`${ui(paperRoot)}.dataset.wordTableEdge`), undefined);
  await saveDocument();
  const settings = strFromU8(unzipSync(readFileSync(fixture))['word/settings.xml']);
  assert.match(settings, /<w:documentProtection\b[^>]*w:enforcement="1"/u);
  await reopenSavedOffice(tableIme, table);
  await modelEquals(committed);
  record('paper-geometry-transactions', tableIme, { first, outside, outsideWidth, repeated, tabDrag, initial, accepted, stale, rejection, committed,
    protection: { open: open.revision, changed: protectedView.revision, offered } });
  passed('DOCX-UI-007-threshold-outside-lost-capture-and-tab-cancel', 'DOCX-UI-028-protection-change-during-table-gesture',
    'DOCX-UI-029-stale-geometry-rejected-without-overwriting');
}

export async function checkDocxPaperRowLimits(context) {
  const [fixture] = paperTableHandleFixtures;
  const { evaluate, call, resize, shot, saveDocument, reopenSavedOffice, project, passed, until, host, activeDocument, ui } = context;
  const { scenario, clickGlyph, typing, status, history, record } = driver(context);
  const rows = paper + ' tr[data-word-row]';
  const byText = async label => rows + '[data-word-row=' + JSON.stringify(await evaluate(`[...document.querySelectorAll(${JSON.stringify(rows)})]
    .find(row => row.cells[0].textContent.startsWith(${JSON.stringify(label)})).dataset.wordRow`)) + ']';
  const measure = row => evaluate(`(() => {
    const row = ${ui(row)};
    const page = row.closest('.office-page');
    return row.getBoundingClientRect().height * .75 * page.offsetWidth / page.getBoundingClientRect().width;
  })()`);
  const native = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.blocks
    .filter(table => table.type === 'table').map(table => table.rows.map(row => [row.id, row.height ?? null, row.heightRule ?? null]));
  const pointer = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const hover = async selector => {
    const point = await evaluate(`(() => {
      const root = document.querySelector('.document-body');
      const row = ${ui(selector)};
      const view = root.getBoundingClientRect();
      root.scrollTop += row.getBoundingClientRect().bottom - (view.top + view.height * .6);
      const rect = row.getBoundingClientRect();
      return { x: row.cells[0].getBoundingClientRect().left + 32, y: rect.bottom - 1 };
    })()`);
    await pointer('mouseMoved', point, 0);
    return point;
  };
  const guide = () => evaluate(`(() => {
    const guide = document.querySelector('.word-column-guide');
    return guide?.textContent && { label: guide.textContent, limited: guide.hasAttribute('data-word-table-resize-limit') };
  })()`);
  const edge = () => evaluate('document.querySelector(".document-body").dataset.wordTableEdge');
  const expect = expected => until(async () => JSON.stringify(await native()) === JSON.stringify(expected), 'the expected native table row properties remain');
  await resize(1536, 960);
  await scenario(fixture);
  const fixed = await byText('Deferred valve check');
  const original = await native();
  const height = await measure(fixed);
  const baseline = await status();
  const start = await hover(fixed);
  await until(async () => await edge() === 'row', 'the exact authored row exposes its own height boundary');
  const end = { ...start, y: start.y - 145 };
  await pointer('mousePressed', start, 1);
  await pointer('mouseMoved', end, 1);
  const preview = await until(guide, 'the row limit guide displays actual content height');
  assert.equal(preview.limited, true);
  assert.match(preview.label, /固定行高.*已达限值/u);
  const minimum = parseFloat(preview.label);
  assert.ok(minimum > 10 && height > minimum + 5);
  await shot('docx-exact-row-content-limit');
  await pointer('mouseReleased', end, 0);
  const clamped = await until(async () => {
    const layout = await native();
    return JSON.stringify(layout) !== JSON.stringify(original) && layout;
  }, 'the content-limited edit changes the same native row');
  assert.equal((await status()).cursor, baseline.cursor + 1);
  assert.deepEqual(clamped.map(table => table.map(([id, , rule]) => [id, rule])), original.map(table => table.map(([id, , rule]) => [id, rule])));
  assert.ok(Math.abs(clamped[1][2][1] - minimum) <= .1);
  const finalHeight = await until(async () => {
    const current = await measure(fixed);
    return Math.abs(current - minimum) <= 1 && current;
  }, 'the released row height matches the guide within one point');
  await history('撤销');
  await expect(original);
  await history('重做');
  await expect(clamped);

  const tall = await byText('Qualified reading row');
  const fragment = tall + '[data-word-row-fragment="continuation"]';
  const additionalText = Array(75).fill(' Calibration notes follow.').join('');
  const first = tall + ' :is(td,th):first-child [data-word-paper-text]';
  const beforeFragments = await evaluate(`document.querySelectorAll(${JSON.stringify(fragment)}).length`);
  if (!beforeFragments) {
    await clickGlyph(first, 'Qualified reading row'.length);
    await typing(additionalText);
    await until(async () => (await status()).cursor === baseline.cursor + 2, 'the tall source row is prepared by a single real paper edit');
  }
  await until(() => evaluate(`Boolean(${ui(fragment)})`), 'the long row occupies actual continuation pages');
  const fragmented = await native();
  assert.deepEqual(fragmented, clamped);
  const seam = await hover(fragment);
  assert.notEqual(await edge(), 'row');
  await pointer('mousePressed', seam, 1);
  await pointer('mouseMoved', { ...seam, y: seam.y + 28 }, 1);
  assert.equal(await guide(), undefined);
  await pointer('mouseReleased', { ...seam, y: seam.y + 28 }, 0);
  assert.deepEqual(await native(), fragmented);
  assert.equal((await status()).cursor, baseline.cursor + (beforeFragments ? 1 : 2));
  await shot('docx-continuation-row-boundary-blocked');
  if (!beforeFragments) {
    await history('撤销');
    await until(() => evaluate(`!${ui(fragment)}`), 'undo returns to the original unsplit row');
    await history('重做');
    await until(() => evaluate(`Boolean(${ui(fragment)})`), 'redo recreates the same row continuation');
  }
  await saveDocument();
  const packed = unzipSync(readFileSync(join(project, fixture)));
  const xml = strFromU8(packed['word/document.xml']);
  assert.match(xml, new RegExp('<w:trHeight w:val="' + Math.round(clamped[1][2][1] * 20) + '" w:hRule="exact"', 'u'));
  if (!beforeFragments) assert.equal(xml.split('Calibration notes follow.').length - 1, 75);
  await reopenSavedOffice(fixture, fragment);
  await expect(clamped);
  assert.ok(Math.abs(await measure(fixed) - finalHeight) <= 1);
  await shot('docx-exact-and-continuation-rows-reopened');
  record('paper-row-content-limits', fixture, { start, end, height, finalHeight, preview, original, clamped, fragment, seam, beforeFragments });
  passed('DOCX-057-exact-height-limit-and-split-row-safe-roundtrip');
}

export async function checkDocxPaperTableIntersection(context) {
  const [fixture] = paperTableHandleFixtures;
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until, host, activeDocument } = context;
  const { scenario, clickGlyph, press, cursor: paperCaret, status, record } = driver(context);
  await resize(1536, 960);
  await scenario(fixture);
  const table = await evaluate(`[...document.querySelectorAll('table[data-word-table]')]
    .find(node => node.textContent.includes('Primary seal check')).dataset.wordTable`);
  const frame = paper + ' table[data-word-table=' + JSON.stringify(table) + ']';
  const rowId = await evaluate(`[...document.querySelectorAll(${JSON.stringify(frame + ' tr[data-word-row]')})]
    .find(row => row.textContent.includes('Primary seal check')).dataset.wordRow`);
  const rowSelector = frame + ' tr[data-word-row=' + JSON.stringify(rowId) + ']';
  const corner = async () => {
    await evaluate(`(() => {
      const root = document.querySelector('.document-body');
      const row = [...document.querySelectorAll(${JSON.stringify(rowSelector)})]
        .find(row => row.textContent.includes('Primary seal check'));
      const view = root.getBoundingClientRect();
      root.scrollTop += row.getBoundingClientRect().bottom - (view.top + view.height * .55);
    })()`);
    return until(() => evaluate(`(() => {
      const row = [...document.querySelectorAll(${JSON.stringify(rowSelector)})]
        .find(row => row.textContent.includes('Primary seal check'));
      const cell = row.cells[0];
      const bounds = cell.getBoundingClientRect();
      const y = row.getBoundingClientRect().bottom;
      return [document.elementFromPoint(bounds.right - 3, y - 1), document.elementFromPoint(bounds.right - 1, y - 3)]
        .every(hit => cell.contains(hit))
        && { x: bounds.right, y, cell: cell.dataset.wordCell };
    })()`), 'an actual boundary of the target row is visible in the paper viewport');
  };
  const model = async () => {
    const { content } = await host.runtime.dispatch('document.preview', { id: await activeDocument() });
    const block = content.word.blocks.find(item => item.id === table);
    return { widths: block.columnWidths, heights: block.rows.map(row => row.height ?? null) };
  };
  const pointer = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', buttons,
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const mode = () => evaluate('document.querySelector(".document-body").dataset.wordTableEdge');
  const painted = () => evaluate(`(() => {
    const guide = document.querySelector('.word-column-guide');
    return guide && [guide.style.width,guide.style.height,guide.textContent];
  })()`);
  const available = label => until(() => evaluate(`document.querySelector(${JSON.stringify(action(label))})?.disabled === false`), label + ' is available after the native table refresh');
  const original = await model();
  const evidence = [];
  for (const axis of ['column','row']) {
    const cross = await corner();
    const start = axis === 'column' ? { x: cross.x - 1, y: cross.y - 3 } : { x: cross.x - 3, y: cross.y - 1 };
    await pointer('mouseMoved', start, 0);
    await until(async () => await mode() === axis, 'the mouse resolves the closer table edge').catch(async error => {
      await shot('docx-grid-crossing-missed-' + axis);
      console.error({ axis, cross, start, actual: await mode(), geometry: await evaluate(`({
        hit: document.elementFromPoint(${start.x},${start.y})?.outerHTML.slice(0, 450),
        copies: [...document.querySelectorAll(${JSON.stringify(rowSelector)})].map(row => ({
          cell: row.cells[0].getBoundingClientRect().toJSON(), row: row.getBoundingClientRect().toJSON(),
          page: row.closest('[data-document-page]')?.dataset.documentPage, fragment: row.dataset.wordRowFragment,
        })),
      })`) });
      throw error;
    });
    const before = await model();
    const cursor = (await status()).cursor;
    const target = { x: start.x + 23, y: start.y + 26 };
    await pointer('mousePressed', start, 1);
    await pointer('mouseMoved', target, 1);
    const preview = await until(painted, 'the table paints a guide for the chosen axis');
    assert.equal(await mode(), axis, 'moving diagonally keeps the axis from pointerdown');
    assert.equal(preview[axis === 'column' ? 0 : 1], '1px');
    assert.match(preview[2], /pt/u);
    assert.equal((await status()).cursor, cursor);
    await shot('docx-grid-crossing-' + axis);
    await pointer('mouseReleased', target, 0);
    await until(async () => (await status()).cursor === cursor + 1, 'the chosen grid boundary is written once');
    const changed = await model();
    const edited = axis === 'column' ? 'widths' : 'heights';
    const fixed = axis === 'column' ? 'heights' : 'widths';
    assert.notDeepEqual(changed[edited], before[edited]);
    assert.deepEqual(changed[fixed], before[fixed]);
    await available('撤销');
    await mouseClick(action('撤销'));
    await until(async () => JSON.stringify(await model()) === JSON.stringify(before), 'undo restores only the chosen axis');
    await available('重做');
    await mouseClick(action('重做'));
    await until(async () => JSON.stringify(await model()) === JSON.stringify(changed), 'redo restores only the chosen axis');
    await until(() => evaluate(`document.querySelector(${JSON.stringify(action('重做'))})?.disabled === true`),
      'the native refresh completes before resolving the next grid intersection');
    evidence.push({ axis, cross, start, preview, changed });
  }
  const cross = await corner();
  const cellSelector = frame + ' [data-word-cell=' + JSON.stringify(cross.cell) + '] p[data-paragraph]';
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  const keyboardParagraph = await evaluate(`document.querySelector(${JSON.stringify(cellSelector)}).dataset.paragraph`);
  await clickGlyph(cellSelector, 1);
  await until(async () => (await paperCaret())?.id === keyboardParagraph, 'the edited table is the current paper target');
  const keyTarget = '.word-ruler-x [data-word-ruler-table-edge="column"][data-word-ruler-table-index="0"]';
  await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(keyTarget)}))`), 'the table column can be adjusted by keyboard from the ruler')
    .catch(async error => {
      await shot('docx-grid-ruler-unavailable');
      console.error({ caret: await paperCaret(), keyboardParagraph,
        ruler: await evaluate(`Array.from(document.querySelectorAll('.word-ruler-x'), node =>
          [node.hidden, ...Array.from(node.querySelectorAll('[data-word-ruler-table-index]'), handle => handle.dataset.wordRulerTableIndex)])`) });
      throw error;
    });
  await evaluate(`document.querySelector(${JSON.stringify(keyTarget)}).focus({ preventScroll: true })`);
  const prior = await model();
  await press('ArrowRight', 'ArrowRight', 39);
  const adjusted = await until(async () => {
    const current = await model();
    return JSON.stringify(current.widths) !== JSON.stringify(prior.widths) && current;
  }, 'keyboard writes the precise table boundary adjustment');
  await available('撤销');
  await mouseClick(action('撤销'));
  await until(async () => JSON.stringify(await model()) === JSON.stringify(prior), 'undo the ruler adjustment');
  await available('重做');
  await mouseClick(action('重做'));
  await until(async () => JSON.stringify(await model()) === JSON.stringify(adjusted), 'redo the ruler adjustment');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(xml, /<w:gridCol w:w="[0-9]+"/u);
  assert.match(xml, new RegExp('<w:trHeight w:val="' + Math.round(adjusted.heights[1] * 20) + '" w:hRule="exact"', 'u'));
  await reopenSavedOffice(fixture, frame);
  assert.deepEqual(await model(), adjusted);
  await shot('docx-grid-intersection-reopened');
  record('paper-table-intersection', fixture, { fixture, table, original, evidence, adjusted });
  passed('DOCX-059-table-intersection-axis-lock-and-keyboard');
}

export async function checkDocxPaperBandSelection(context) {
  const [long, nestedMerges] = paperBandSelectionFixtures;
  const originalMergeFile = readFileSync(join(context.project, nestedMerges));
  const { evaluate, call, mousePoint, resize, toggleMax, project, shot, passed, until, ui } = context;
  const { scenario, clickGlyph, observe, status, record } = driver(context);
  const current = paper + ' table[data-word-table]';
  const band = axis => '.word-table-handles:not([hidden]) .word-table-' + axis + '-band:not([hidden])';
  const pointer = (type, at, buttons) => call('Input.dispatchMouseEvent', { type, ...at, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const hover = at => pointer('mouseMoved', at, 0);
  const drag = async (from, to = from) => {
    await pointer('mousePressed', from, 1);
    if (to !== from) await pointer('mouseMoved', to, 1);
    await pointer('mouseReleased', to, 0);
  };
  const getTable = async token => current + '[data-word-table=' + JSON.stringify(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(current)}))
    .find(table => table.textContent.includes(${JSON.stringify(token)})).dataset.wordTable`)) + ']';
  const str = selector => JSON.stringify(selector);
  const lines = table => table + ' tr[data-word-row]:not([data-word-repeated-header])';
  const matching = (table, term) => evaluate(`Array.from(document.querySelectorAll(${str(lines(table))}))
    .find(row => row.textContent.includes(${str(term)})).dataset.wordRow`);
  const rowSelector = async (table, term) => lines(table) + '[data-word-row=' + str(await matching(table, term)) + ']';
  const rowPoint = selector => evaluate(`(() => {
    const box = ${ui(selector)}.getBoundingClientRect();
    return { x: box.left + 30, y: box.top + box.height / 2 };
  })()`);
  const position = selector => evaluate(`(() => {
    const row = ${ui(selector)};
    const body = document.querySelector('.document-body');
    body.scrollTop += row.getBoundingClientRect().top - (body.getBoundingClientRect().top + body.clientHeight * .3);
  })()`);
  const chosen = table => evaluate(`Array.from(new Set([...document.querySelectorAll(${str(table + ' [data-word-cell-selected]')})]
    .map(cell => cell.dataset.wordCell))).sort()`);
  const expect = (table, ids) => until(async () => JSON.stringify(await chosen(table)) === JSON.stringify(ids), 'paint exactly the logical cells in the selection');
  const rowsCells = (table, from, to) => evaluate(`(() => {
    const rows = Array.from(document.querySelectorAll(${str(lines(table))})).slice(${from}, ${to});
    return rows.flatMap(row => [...row.cells].map(cell => cell.dataset.wordCell).filter(Boolean)).sort();
  })()`);
  await resize(1530, 950);
  await scenario(nestedMerges);
  const staggered = await getTable('Handoff field');
  const mergedRow = await rowSelector(staggered, 'Shift log');
  const lastRow = await rowSelector(staggered, '02  Cabinet seal');
  const initial = await status();
  await position(mergedRow);
  await hover(await rowPoint(mergedRow));
  await observe(band('row'));
  const bandX = (await mousePoint(band('row'))).x;
  await drag({ x: bandX, y: (await rowPoint(mergedRow)).y });
  const mergedRows = await rowsCells(staggered, 0, 2);
  assert.equal(mergedRows.length, 5);
  await expect(staggered, mergedRows);
  assert.equal(await evaluate('getSelection().toString()'), '');
  const cellInLast = lastRow + ' p[data-word-paper-text]';
  await clickGlyph(cellInLast, 3);
  await hover(await rowPoint(lastRow));
  const reach = (await mousePoint(band('row'))).x;
  const reverseRows = await rowsCells(staggered, 0, 4);
  await drag({ x: reach, y: (await rowPoint(lastRow)).y }, { x: reach, y: (await rowPoint(mergedRow)).y });
  await expect(staggered, reverseRows);
  await shot('docx-table-row-band-includes-vertical-merges');
  const body = paper + ' p[data-word-paper-text]:not(table p)';
  await clickGlyph(body, 3);
  assert.deepEqual(await chosen(staggered), []);
  assert.equal((await status()).cursor, initial.cursor);
  assert.deepEqual(readFileSync(join(project, nestedMerges)), originalMergeFile);
  record('paper-row-band-merges', undefined, { fixture: nestedMerges, mergedRows, reverseRows, bandX, reach });

  await toggleMax(false);
  await scenario(long);
  const firstCopy = readFileSync(join(project, long));
  const baseline = await status();
  const table = await getTable('NB-004');
  const first = await rowSelector(table, '记录编号');
  await position(first);
  await hover(await rowPoint(first));
  const columnY = (await mousePoint(band('column'))).y;
  const colPoint = index => evaluate(`(() => {
    const col = ${ui(table)}.querySelectorAll(':scope > colgroup > col')[${index}];
    const rect = col.getBoundingClientRect();
    return { x: rect.left + rect.width / 2, y: ${columnY} };
  })()`);
  await drag(await colPoint(2), await colPoint(1));
  const cols = await evaluate(`Array.from(new Set([...document.querySelectorAll(${str(table + ' [data-word-cell]')})]
    .filter(cell => Number(cell.dataset.wordColumn) >= 1).map(cell => cell.dataset.wordCell))).sort()`);
  await expect(table, cols);
  const repeated = await evaluate(`(() => {
    const header = ${ui(first)};
    const headers = [...document.querySelectorAll(${str(table + ' [data-word-repeated-header]')})]
      .filter(row => row.dataset.wordRow === header.dataset.wordRow);
    const selected = headers.flatMap(row => [...row.querySelectorAll('[data-word-cell-selected]')].map(cell => cell.dataset.wordCell));
    return { copies: headers.length, selected: [...new Set(selected)].sort() };
  })()`);
  assert.ok(repeated.copies > 1);
  assert.equal(repeated.selected.length, 3);
  await shot('docx-table-column-band-across-repeated-headers');
  const next = await rowSelector(table, 'NB-005');
  const wide = await rowSelector(table, '同批数据联合复核');
  const src = next + ' [data-word-column="3"]';
  const dest = wide + ' [data-word-column="2"]';
  await position(wide);
  const hit = (selector, start) => evaluate(`(() => {
    const rect = ${ui(selector)}.getBoundingClientRect();
    return { x: ${start ? 'rect.left + 7' : 'rect.right - 18'}, y: rect.bottom - 6 };
  })()`);
  const reverse = { from: await hit(src, true), to: await hit(dest, false) };
  await drag(reverse.from, reverse.to);
  const rectangle = await evaluate(`[...document.querySelectorAll(${str(src + ', ' + next + ' [data-word-column="2"], ' + dest)})]
    .map(cell => cell.dataset.wordCell).sort()`);
  await expect(table, rectangle);
  assert.equal(await evaluate(`${ui(dest)}.colSpan`), 2);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.deepEqual(readFileSync(join(project, long)), firstCopy);
  await shot('docx-table-reverse-rectangle-merged-cell');
  record('paper-multiband-selection', undefined, { fixture: long, cols, repeated, reverse, rectangle });
  passed('DOCX-053-055-merged-and-cross-page-table-bands');

}

export async function checkDocxPaperTableBandReorder(context) {
  const [fixture, restricted] = paperTableBandFixtures;
  const { evaluate, call, mouseClick, resize, saveDocument, reopenSavedOffice, shot, project, until, toggleMax, passed, activeDocument, host } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const band = axis => '.word-table-handles:not([hidden]) .word-table-' + axis + '-band:not([hidden])';
  const guide = '.word-table-band-drop';
  const key = process.platform === 'darwin' ? 1 : 2;
  const mouse = (type, at, buttons, modifiers = 0) => call('Input.dispatchMouseEvent', { type, ...at, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', modifiers,
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const actual = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.blocks;
  const tableId = prefix => evaluate(`[...document.querySelectorAll('table[data-word-table]')]
    .find(node => node.textContent.includes(${JSON.stringify(prefix)})).dataset.wordTable`);
  const selector = id => paper + ' table[data-word-table=' + JSON.stringify(id) + ']';
  const center = async (table, row = 0) => {
    await evaluate(`document.querySelector(${JSON.stringify(table)}).rows[${row}].scrollIntoView({ block: 'center', inline: 'nearest' })`);
    return evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
  };
  const point = (table, axis, index, after) => evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(table)});
    const band = document.querySelector(${JSON.stringify(band(axis))}).getBoundingClientRect();
    const geometry = (${axis === 'row'} ? table.rows[${index}] : table.rows[0].cells[${index}]).getBoundingClientRect();
    const ratio = ${after} ? .75 : .25;
    const pick = ${axis === 'row'} ? { x: band.left + band.width / 2, y: geometry.top + geometry.height * ratio }
      : { x: geometry.left + geometry.width * ratio, y: band.top + band.height / 2 };
    return pick;
  })()`);
  const over = async (table, axis, row) => {
    await center(table, row);
    const where = await evaluate(`(() => {
      const cell = document.querySelector(${JSON.stringify(table)}).rows[${row}].cells[0];
      const r = cell.getBoundingClientRect();
      return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
    })()`);
    await mouse('mouseMoved', where, 0);
    await observe(band(axis));
  };
  const work = [];
  const drag = async (table, axis, source, dest, after, mode, cancel = false) => {
    await over(table, axis, axis === 'row' ? source : 0);
    const start = await point(table, axis, source, false);
    const target = await point(table, axis, dest, after);
    const modifiers = mode === 'copy' ? key : 0;
    await mouse('mousePressed', start, 1);
    await mouse('mouseReleased', start, 0);
    await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(table + ' [data-word-cell-selected]')}))`),
      'the corresponding complete band is selected before dragging');
    const before = (await status()).cursor;
    await mouse('mousePressed', start, 1, modifiers);
    await mouse('mouseMoved', target, 1, modifiers);
    const preview = await until(() => evaluate(`(() => {
      const node = document.querySelector(${JSON.stringify(guide)});
      return node && { action: node.dataset.wordBandAction, text: node.textContent,
        width: node.getBoundingClientRect().width, height: node.getBoundingClientRect().height };
    })()`), 'the selected band previews its native drop position');
    assert.equal(preview.action, mode);
    if (mode !== 'blocked') assert.equal(preview[axis === 'row' ? 'height' : 'width'], 2);
    await shot('docx-table-band-' + axis + '-' + mode + '-' + (cancel ? 'cancel' : 'drop'));
    if (cancel) await press('Escape', 'Escape', 27);
    await mouse('mouseReleased', target, 0, modifiers);
    await until(() => evaluate('!document.querySelector(' + JSON.stringify(guide) + ')'), 'the insertion guide and hit overlay are removed');
    await until(async () => (await status()).cursor === before + Number(!cancel && mode !== 'blocked'),
      'only a valid completed drag writes one native command');
    work.push({ axis, source, dest, after, mode, cancel, before, preview, start, target });
  };
  await resize(1536, 960);
  await scenario(fixture);
  const id = await tableId('Primary seal check');
  const table = selector(id);
  const model = async () => {
    const table = (await actual()).find(block => block.id === id);
    return { widths: table.columnWidths, rows: table.rows.map(row => row.cells.map(cell =>
      ({ id: cell.id, text: cell.blocks.map(block => block.text).join('\n') }))) };
  };
  const sourceBytes = unzipSync(readFileSync(join(project, fixture)));
  const unchanged = await model();
  await drag(table, 'row', 1, 3, true, 'move', true);
  assert.deepEqual(await model(), unchanged);
  const step = async (axis, start, destination, after, mode, assertNative) => {
    const original = await model();
    await drag(table, axis, start, destination, after, mode);
    const modified = await model();
    assertNative(modified, original);
    await history('撤销');
    await until(async () => JSON.stringify(await model()) === JSON.stringify(original), 'undo restores the previous grid');
    await history('重做');
    await until(async () => JSON.stringify(await model()) === JSON.stringify(modified), 'redo restores the new grid');
    await until(() => evaluate(`document.querySelector(${JSON.stringify(action('重做'))})?.disabled === true`),
      'the renderer completes its native grid refresh');
  };
  await step('row', 1, 3, true, 'move', (state, original) => {
    assert.deepEqual(state.rows, [original.rows[0], original.rows[2], original.rows[3], original.rows[1]]);
    assert.deepEqual(state.widths, original.widths);
  });
  await step('column', 0, 2, true, 'move', (state, original) => {
    const keys = [1, 2, 0, 3];
    assert.deepEqual(state.widths, keys.map(index => original.widths[index]));
    assert.deepEqual(state.rows, original.rows.map(row => keys.map(index => row[index])));
  });
  await step('row', 1, 2, true, 'copy', (state, original) => {
    assert.deepEqual(state.rows[3].map(item => item.text), original.rows[1].map(item => item.text));
    assert.ok(state.rows[3].every((item, index) => item.id !== original.rows[1][index].id));
  });
  await step('column', 0, 0, true, 'copy', (state, original) => {
    assert.equal(state.widths.length, original.widths.length + 1);
    for (const [index, row] of state.rows.entries()) {
      assert.equal(row[1].text, original.rows[index][0].text);
      assert.notEqual(row[1].id, original.rows[index][0].id);
    }
  });
  const final = await model();
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  for (const name of Object.keys(sourceBytes).filter(name => name !== 'word/document.xml')) assert.deepEqual(archive[name], sourceBytes[name]);
  assert.match(strFromU8(archive['word/document.xml']), /Primary seal check/u);
  await reopenSavedOffice(fixture, table);
  assert.deepEqual(await model(), final);
  await shot('docx-table-band-reorder-reopened');
  record('paper-table-band-reorder', fixture, { fixture, unchanged, work: [...work], final });
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await mouseClick('[role=tab][aria-label="审阅"]');
  await mouseClick(action('设置保护'));
  const confirmation = '.form-popover button[type=submit]';
  await observe(confirmation);
  await until(() => evaluate(`(() => {
    const submit = document.querySelector(${JSON.stringify(confirmation)});
    if (!submit?.form || submit.form.querySelector('select')?.value !== 'readOnly') return;
    submit.form.requestSubmit(submit);
    return true;
  })()`), 'enable the document’s read-only protection from the ribbon form');
  const guarded = await until(async () => {
    const current = await status();
    return current.dirty && await evaluate('!document.querySelector(".word-table-handles")') && current;
  }, 'protection removes the table selection and reorder handles');
  await center(table, 1);
  const prohibited = await evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(table)}).getBoundingClientRect();
    return { x: table.left - 8, y: table.top + 35 };
  })()`);
  await pointerOverProtectedBand(prohibited);
  const fromId = final.rows[1][0].id, toId = final.rows[2][2].id;
  await assert.rejects(host.runtime.dispatch('document.command', { id: await activeDocument(), revision: guarded.revision,
    command: { kind: 'word.reorderTableBand', tableId: id, axis: 'column', fromId, toId, position: 'after' } }), /保护/u);
  assert.equal((await status()).cursor, guarded.cursor);
  assert.deepEqual(await model(), final);
  await history('撤销');
  await observe('.word-table-handles');
  await history('重做');
  await until(() => evaluate('!document.querySelector(".word-table-handles")'), 'redo restores the protected table surface');
  await saveDocument();
  const protectedArchive = unzipSync(readFileSync(join(project, fixture)));
  assert.match(strFromU8(protectedArchive['word/settings.xml']), /w:documentProtection[^>]*w:edit="readOnly"/u);
  await reopenSavedOffice(fixture, table);
  assert.deepEqual(await model(), final);
  await shot('docx-table-band-protection-reopened');
  record('paper-table-band-reorder-protection', undefined, { fixture, prohibited, guarded: guarded.cursor });

  await toggleMax(false);
  await scenario(restricted);
  const repeated = await evaluate(`document.querySelector('tr[data-word-repeat-header]').closest('table').dataset.wordTable`);
  await drag(selector(repeated), 'row', 0, 1, true, 'blocked');
  record('paper-table-band-reorder-restricted', undefined, { restricted, repeated, blocked: work.at(-1) });
  passed('DOCX-072-native-row-and-column-reorder-copy-cancel-header-and-protection');

  async function pointerOverProtectedBand(start) {
    const end = { x: start.x, y: start.y + 36 };
    await mouse('mousePressed', start, 1);
    await mouse('mouseMoved', end, 1);
    await mouse('mouseReleased', end, 0);
    assert.equal(await evaluate('Boolean(document.querySelector(".word-table-band-drop"))'), false);
  }
}

export async function checkDocxPaperTableRuler(context) {
  const [fixture] = paperTableHandleFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, cursor, status, record, typing, history: visit } = driver(context);
  const table = paper + ' table[data-word-table]';
  const cell = table + ' tr:first-of-type :is(td,th):first-of-type p[data-paragraph]';
  const grab = (axis, index) => '.word-ruler [data-word-ruler-table-edge=' + JSON.stringify(axis) + '][data-word-ruler-table-index="' + index + '"]';
  const shape = () => evaluate(`(() => {
    const table = document.querySelector(${JSON.stringify(table)});
    const page = table.closest('.office-page');
    const units = .75 * page.offsetWidth / page.getBoundingClientRect().width;
    return { columns: Array.from(table.querySelectorAll(':scope > colgroup > col'), col => Math.round(col.getBoundingClientRect().width * units)),
      rows: Array.from(table.rows, row => Math.round(row.getBoundingClientRect().height * units)) };
  })()`);
  const drag = async (axis, index, x, y, cancel = false) => {
    const grip = grab(axis, index);
    const from = await until(() => mousePoint(grip).catch(() => undefined), 'the visible ' + axis + ' ruler marker receives pointer input');
    const to = { x: from.x + x, y: from.y + y };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, buttons: 1, button: 'left', clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, buttons: 1, button: 'left' });
    const value = await until(() => evaluate('document.querySelector(".word-column-guide .word-table-resize-value")?.textContent'),
      'table ruler marker previews the logical size');
    if (cancel) await press('Escape', 'Escape', 27);
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
    return { axis, index, from, to, value };
  };
  await resize(1520, 960);
  await scenario(fixture);
  await observe(cell);
  await clickGlyph(cell, 1);
  const caret = await cursor();
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  await evaluate(`document.querySelector(${JSON.stringify(cell)}).closest('tr').scrollIntoView({block:"center",inline:"nearest"})`);
  await observe(grab('column', 0));
  await observe(grab('row', 0)).catch(async error => {
    console.error(await evaluate(`({ rows: [...document.querySelector(${JSON.stringify(table)}).rows]
      .map(row => [row.rowIndex, row.getBoundingClientRect().bottom, row.hasAttribute('data-word-row-fragment')]),
      markers: [...document.querySelectorAll('[data-word-ruler-table-edge="row"]')].map(marker => marker.dataset.wordRulerTableIndex),
      view: document.querySelector('.document-body').getBoundingClientRect().toJSON() })`));
    await shot('docx-table-ruler-marker-diagnostic');
    throw error;
  });
  const initial = await shape();
  const baseline = await status();
  const cancelled = await drag('column', 0, 24, 0, true);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.deepEqual(await shape(), initial);
  const movedColumn = await drag('column', 0, 24, 0);
  const adjacent = await until(async () => {
    const current = await shape();
    return current.columns[0] > initial.columns[0] + 12 && current;
  }, 'the ruler rebalances the two neighboring native columns');
  assert.equal(adjacent.columns[0] + adjacent.columns[1], initial.columns[0] + initial.columns[1]);
  assert.equal((await cursor()).id, caret.id);
  const movedRow = await drag('row', 0, 0, 26);
  const final = await until(async () => {
    const current = await shape();
    return current.rows[0] > adjacent.rows[0] + 12 && current;
  }, 'the vertical ruler increases the selected native row height');
  assert.deepEqual(final.columns, adjacent.columns);
  assert.equal((await cursor()).offset, caret.offset);
  await shot('docx-table-ruler-axes');
  const waitShape = (expected, description) => until(async () => JSON.stringify(await shape()) === JSON.stringify(expected), description);
  await mouseClick(action('撤销'));
  await waitShape(adjacent, 'undo changes only the vertical table dimension');
  await mouseClick(action('撤销'));
  await waitShape(initial, 'undo restores both original dimensions');
  await mouseClick(action('重做'));
  await waitShape(adjacent, 'redo the column ruler change');
  await mouseClick(action('重做'));
  await waitShape(final, 'redo the row ruler change');
  await mouseClick(ribbon + ' .office-file-menu');
  await mouseClick('[role=menuitem][aria-label="文档属性"]');
  const width = '.office-properties input[aria-label="列宽"]';
  await observe(width);
  const display = Number(await evaluate(`document.querySelector(${JSON.stringify(width)}).value`));
  const preciseWidth = Math.round((display + 3.05) * 20) / 20;
  await mouseClick(width);
  const modifiers = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
    modifiers, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
  await typing(String(preciseWidth));
  await press('Enter', 'Enter', 13);
  const precise = await until(async () => {
    const next = await shape();
    return next.columns[0] > final.columns[0] + 2 && next;
  }, 'the property field refines the same logical column');
  assert.equal(await evaluate(`Number(document.querySelector(${JSON.stringify(width)}).value)`), preciseWidth);
  assert.deepEqual(precise.rows, final.rows);
  await visit('撤销');
  await waitShape(final, 'undo restores the column measurement before the property edit');
  await visit('重做');
  await waitShape(precise, 'redo restores the precise property value');
  await shot('docx-table-column-inspector-precision');
  await mouseClick('.office-properties button[aria-label="关闭窗格"]');
  const body = paper + ' p[data-word-paper-text]:not(table p)';
  await clickGlyph(body, 1);
  await until(() => evaluate('!document.querySelector(".word-ruler [data-word-ruler-table-edge]")'), 'leaving the table clears both sets of table ruler markers');
  await observe('.word-ruler .word-indent-handle:not([hidden])');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(xml, new RegExp('<w:gridCol w:w="' + Math.round(preciseWidth * 20) + '"', 'u'));
  assert.match(xml, /<w:trHeight w:val="\d+" w:hRule="atLeast"/u);
  await reopenSavedOffice(fixture, table);
  assert.deepEqual(await shape(), precise);
  await shot('docx-table-ruler-reopened');
  record('paper-table-ruler', fixture, { fixture, caret, initial, final, precise, preciseWidth, cancelled, movedColumn, movedRow });
  passed('DOCX-060-horizontal-table-grid-marker', 'DOCX-061-vertical-row-marker', 'DOCX-010-independent-table-ruler-handles');
}

export async function checkDocxPaperRepeatedRuler(context) {
  const { call, evaluate, resize, mouseClick, mousePoint, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, observe, status, record, history: visit } = driver(context);
  await resize(1510, 910);
  await scenario(repeatedTable);
  const continuation = paper + '[data-document-page="2"] tr[data-word-repeated-header]';
  const paragraph = continuation + ' :is(td,th):first-child p[data-paragraph]';
  await observe(paragraph);
  await clickGlyph(paragraph, 1);
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  await clickGlyph(paragraph, 1);
  const marker = '.word-ruler-y:not([hidden]) [data-word-ruler-table-edge="row"][data-word-ruler-table-index="0"]';
  const id = await evaluate(`document.querySelector(${JSON.stringify(continuation)}).dataset.wordRow`);
  const rows = 'tr[data-word-row=' + JSON.stringify(id) + ']';
  const sizes = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(rows)}), row => ({
    height: row.getBoundingClientRect().height, page: Number(row.closest('.office-page').dataset.documentPage),
    repeated: row.hasAttribute('data-word-repeated-header'),
  }))`);
  const before = await sizes();
  assert.ok(before.length >= 2 && before[0].repeated === false && before[1].repeated === true);
  const { line, ...origin } = await until(async () => {
    const point = await mousePoint(marker).catch(() => undefined);
    const line = await evaluate(`document.querySelector(${JSON.stringify(continuation)}).getBoundingClientRect().bottom`);
    return point && Math.abs(point.y - line) < 1 && { ...point, line };
  }, 'the continuation header aligns with a reachable row ruler mark').catch(async error => {
    console.error(await evaluate(`(() => {
      const marker = document.querySelector(${JSON.stringify(marker)});
      const bounds = marker?.getBoundingClientRect();
      return {
        marker: bounds?.toJSON(), hit: bounds && document.elementFromPoint(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2)?.outerHTML.slice(0, 170),
        row: document.querySelector(${JSON.stringify(continuation)})?.getBoundingClientRect().toJSON(),
        viewport: document.querySelector('.document-body').getBoundingClientRect().toJSON(),
        track: document.querySelector('.word-ruler-y')?.outerHTML.slice(0, 800), focus: getSelection().focusNode?.parentElement?.outerHTML.slice(0, 220),
      };
    })()`));
    await shot('docx-repeated-ruler-hit-diagnostic');
    throw error;
  });
  const finish = { x: origin.x, y: origin.y + 16 };
  const baseline = (await status()).cursor;
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...origin, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...finish, button: 'left', buttons: 1 });
  await observe('.word-column-guide .word-table-resize-value');
  await shot('docx-repeated-header-logical-ruler-preview');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...finish, button: 'left', clickCount: 1 });
  const enlarged = await until(async () => {
    const rows = await sizes();
    return rows.length >= 2 && rows.every(row => row.height > before[0].height + 10) && rows;
  }, 'resizing a repeated ruler mark updates the native source row and every continuation');
  assert.equal((await status()).cursor, baseline + 1);
  await visit('撤销');
  await until(async () => JSON.stringify(await sizes()) === JSON.stringify(before), 'undo restores the original repeated row height');
  await visit('重做');
  await until(async () => JSON.stringify(await sizes()) === JSON.stringify(enlarged), 'redo restores the repeated row height');
  await mouseClick(action('标尺'));
  await until(() => evaluate('!document.querySelector(".word-ruler-y:not([hidden])")'),
    'disabling the ruler removes its row controls');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, repeatedTable)))['word/document.xml']);
  const source = [...xml.matchAll(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/gu)].find(row => row[0].includes('<w:tblHeader'))?.[0];
  assert.match(source, /<w:trHeight\b[^>]*w:val="\d+"/u);
  await reopenSavedOffice(repeatedTable, continuation);
  assert.deepEqual(await sizes(), enlarged);
  await shot('docx-repeated-header-ruler-edit-reopened');
  record('paper-repeated-ruler', repeatedTable, { fixture: repeatedTable, id, origin, line, before, enlarged });
  passed('DOCX-061-ruler-maps-repeated-header-to-native-row');
}

export async function checkDocxPaperCleanup(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, toggleMax, passed, until } = context;
  const { scenario, observe, clickGlyph, press, cursor, status, record } = driver(context);
  const [fixture] = paperPictureFixtures;
  const picture = paper + ' [data-word-picture="1"]';
  const handles = picture + ' .word-picture-handles';
  const grip = handles + ' [data-word-resize="1,1"]';
  const active = '.document-body[data-word-place-text-box]';
  const clickAt = async (point) => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
  };
  const visible = selector => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(selector)}))
    .some(node => node.getClientRects().length > 0 && getComputedStyle(node).visibility === 'visible')`);
  await resize(1560, 960);
  await scenario(fixture);
  await evaluate(`document.querySelector(${JSON.stringify(picture)}).scrollIntoView({block: 'center'})`);
  const baseline = await status();
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await mousePoint(picture) });
  await until(() => evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(picture + ' .word-picture-surface')})).outlineStyle === 'dashed'`),
    'hover highlights the picture without creating resize handles');
  assert.equal(await visible(handles), false);
  assert.equal((await status()).cursor, baseline.cursor);
  const picturePoint = await mousePoint(picture);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: picturePoint.x, y: 80 });
  await until(() => evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(picture + ' .word-picture-surface')})).outlineStyle === 'none'`),
    'moving out of the picture and its controls removes the hover outline');
  await mouseClick(picture);
  await observe(picture + '[data-selected]');
  await until(() => visible(handles), 'the active picture shows its controls');
  const retired = await mousePoint(grip);
  await shot('docx-paper-before-clearing-picture');
  const blank = await evaluate(`(() => {
    const drawing = document.querySelector(${JSON.stringify(picture)});
    const page = drawing.closest('.office-page');
    const bounds = page.getBoundingClientRect();
    const picture = drawing.getBoundingClientRect();
    const x = bounds.left + 18, y = picture.top + picture.height / 2;
    const recipient = document.elementFromPoint(x, y);
    if (!page.contains(recipient) || recipient.closest('[data-paragraph], [data-word-picture], button'))
      throw new Error('the picture sample margin is obscured');
    return { x, y };
  })()`);
  await clickAt(blank);
  await until(async () => !(await visible(handles)), 'clicking the paper margin removes the old picture handles');
  assert.equal(await evaluate(`Boolean(document.elementFromPoint(${retired.x}, ${retired.y})?.closest('.word-picture-resize'))`), false,
    'the old resize grip cannot consume input at its former coordinates');
  const at = await cursor();
  assert.ok(at?.id && at.visible);
  assert.ok(await evaluate(`[...document.querySelectorAll('.office-active-object')].every(node => getComputedStyle(node).outlineStyle === 'none')`),
    'the caret replaces the former paragraph selection outline');
  await shot('docx-paper-after-clearing-picture');

  await mouseClick(picture);
  await until(() => visible(handles), 'the picture can be selected again');
  const dimensions = () => evaluate(`(() => {
    const at = document.querySelector(${JSON.stringify(picture)}).getBoundingClientRect();
    return { width: at.width, height: at.height };
  })()`);
  const originalSize = await dimensions();
  const grab = await mousePoint(grip);
  const previewPoint = { x: grab.x + 36, y: grab.y + 22 };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...grab, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...previewPoint, button: 'left', buttons: 1 });
  await until(async () => (await dimensions()).width > originalSize.width + 10, 'the open drag previews the new picture size');
  const provisional = await dimensions();
  const reading = 'button.document-mode[aria-label="只读"]';
  await evaluate(`document.querySelector(${JSON.stringify(reading)}).focus({ preventScroll: true })`);
  assert.equal(await evaluate(`document.activeElement.matches(${JSON.stringify(reading)})`), true);
  await press(' ', 'Space', 32);
  await observe('.document-reading-controls:not([hidden])');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...previewPoint, button: 'left', buttons: 0, clickCount: 1 });
  assert.equal(await visible(handles), false);
  assert.equal(await evaluate('document.querySelector(".document-body").isContentEditable'), false);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.deepEqual(await dimensions(), originalSize);
  await shot('docx-picture-mode-switch-cancels-drag');
  await toggleMax(false);

  await scenario(source);
  await clickGlyph(paragraph('03'), 7);
  const bodyBefore = await status();
  await mouseClick(ribbon + ' [role=tab][aria-label="插入"]');
  await mouseClick(action('插入文本框'));
  await observe(active);
  await mouseClick(ribbon + ' [role=tab][aria-label="开始"]');
  await until(async () => !(await visible(active)), 'switching ribbon tabs clears the abandoned placement tool');
  assert.equal(await evaluate('Boolean(document.querySelector(".word-text-box-placement"))'), false);
  assert.equal((await status()).cursor, bodyBefore.cursor);
  await clickGlyph(paragraph('02'), 8, [1, 2]);
  assert.equal(await evaluate('getSelection().toString()'), 'bravo');
  await press('ArrowRight', 'ArrowRight', 39);
  await until(() => evaluate('getSelection().isCollapsed'), 'moving out of a selected word clears the selection');
  await mouseClick(ribbon + ' [role=tab][aria-label="插入"]');
  await mouseClick(action('插入文本框'));
  await observe(active);
  const tab = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  await mouseClick(tab(fixture));
  await observe(picture);
  assert.equal(await evaluate(`Boolean(document.querySelector(${JSON.stringify(active)}))`), false);
  await mouseClick(tab(source));
  await observe(paragraph('02'));
  assert.equal(await evaluate(`Boolean(document.querySelector(${JSON.stringify(active)}))`), false);
  assert.equal((await status()).cursor, bodyBefore.cursor);
  record('paper-overlay-cleanup', undefined, { samples: [fixture, source], retired, blank, at, picturePoint,
    modeSwitch: { originalSize, provisional, grab, previewPoint } });
  passed('DOCX-UI-003-hover-clear', 'DOCX-UI-004-picture-to-paper-and-read-mode', 'DOCX-UI-030-retired-handles-and-placement-cursor',
    'DOCX-100-switch-document-clears-placement', 'DOCX-UI-037-read-mode-cancels-active-geometry-drag');
}

export async function checkDocxPaperPersistence(context) {
  const { evaluate, mouseClick, resize, shot, reopenSavedOffice, project, passed, until, toggleMax, activeDocument } = context;
  const { scenario, observe, clickGlyph, press, text, expect, typing, cursor, status, history, record } = driver(context);
  const selector = paragraph('03');
  const dirty = '.tab[data-active=true] .tab-dirty:not([hidden])';
  const edit = 'button.document-mode[aria-label="编辑"]';
  const reading = 'button.document-mode[aria-label="只读"]';
  const file = join(project, source);
  await resize(1420, 920);
  await scenario(source);
  const originalBytes = readFileSync(file);
  const original = await text(selector);
  const offset = 'Break here: keep'.length;
  await clickGlyph(selector, offset);
  await typing('草稿');
  const expected = original.slice(0, offset) + '草稿' + original.slice(offset);
  await expect(selector, expected);
  await observe(dirty);
  assert.deepEqual(readFileSync(file), originalBytes);
  await mouseClick(action('撤销'));
  await expect(selector, original);
  assert.equal((await status()).dirty, false);
  await mouseClick(action('重做'));
  await expect(selector, expected);
  await observe(dirty);
  const anchored = await cursor();
  assert.equal(anchored.offset, offset + '草稿'.length);
  await mouseClick(reading);
  await observe('.document-reading-controls:not([hidden])');
  await expect(selector, expected);
  assert.equal((await status()).dirty, true);
  assert.equal(await evaluate('document.querySelector(".document-body").isContentEditable'), false);
  await mouseClick(edit);
  await observe(ribbon);
  await until(async () => (await cursor())?.offset === anchored.offset, 'return to the same draft caret');
  assert.equal((await cursor()).id, anchored.id);
  await shot('docx-draft-position-after-mode-change');
  await typing('即存');
  await press('s', 'KeyS', 83, process.platform === 'darwin' ? 4 : 2);
  const saved = expected.slice(0, anchored.offset) + '即存' + expected.slice(anchored.offset);
  await until(async () => {
    const doc = strFromU8(unzipSync(readFileSync(file))['word/document.xml']);
    return doc.includes('即存') && !(await status()).dirty;
  }, 'the document shortcut saves the text that just reached the paper');
  await expect(selector, saved);
  assert.equal(await evaluate('Boolean(document.querySelector(' + JSON.stringify(dirty) + '))'), false);
  const native = unzipSync(readFileSync(file));
  assert.deepEqual(native['word/styles.xml'], unzipSync(originalBytes)['word/styles.xml']);
  await reopenSavedOffice(source, selector);
  await expect(selector, saved);
  await shot('docx-keyboard-save-reopened');
  const activeFile = '.tab[data-active=true] button.title[aria-label=' + JSON.stringify(source) + ']';
  const close = activeFile + ' ~ .tab-close';
  const confirm = '.editor-close-dialog[open][aria-label="有未保存的改动"]';
  const title = '.tab button.title[aria-label=' + JSON.stringify(source) + ']';
  const choose = async label => {
    await observe(confirm);
    await mouseClick(confirm + ' button[aria-label=' + JSON.stringify(label) + ']');
  };
  const discard = '留作放弃';
  await mouseClick(edit);
  await observe(ribbon);
  await clickGlyph(selector, saved.length);
  await typing(discard);
  await expect(selector, saved + discard);
  await observe(dirty);
  const unsavedDocument = await activeDocument();
  await mouseClick(close);
  await choose('取消');
  await until(() => evaluate('!document.querySelector(' + JSON.stringify(confirm) + ')'), 'cancel keeps the current file open');
  await expect(selector, saved + discard);
  assert.equal(await activeDocument(), unsavedDocument);
  assert.equal((await status()).dirty, true);
  assert.deepEqual(unzipSync(readFileSync(file))['word/document.xml'], native['word/document.xml']);
  await shot('docx-cancel-close-keeps-draft');
  await mouseClick(close);
  await choose('放弃');
  await until(() => evaluate('!document.querySelector(' + JSON.stringify(title) + ')'), 'discard closes the document tab');
  assert.deepEqual(unzipSync(readFileSync(file))['word/document.xml'], native['word/document.xml']);
  await toggleMax(false);
  await scenario(source);
  await expect(selector, saved);
  assert.notEqual(await activeDocument(), unsavedDocument);
  const final = saved + '关闭保存';
  await clickGlyph(selector, saved.length);
  await typing('关闭保存');
  await expect(selector, final);
  await history('撤销');
  await expect(selector, saved);
  await history('重做');
  await expect(selector, final);
  await mouseClick(close);
  await choose('保存并关闭');
  await until(() => evaluate('!document.querySelector(' + JSON.stringify(title) + ')'), 'save and close removes the saved document tab');
  const after = unzipSync(readFileSync(file));
  assert.match(strFromU8(after['word/document.xml']), /关闭保存/u);
  assert.deepEqual(after['word/styles.xml'], native['word/styles.xml']);
  await toggleMax(false);
  await scenario(source);
  await expect(selector, final);
  await shot('docx-save-and-close-reopened');
  record('paper-persistence', source, { fixture: source, offset, anchored, saved, discarded: discard, final });
  passed('DOCX-UI-037-editor-reader-roundtrip', 'DOCX-UI-039-immediate-keyboard-save-and-close-decisions');
}

export async function checkDocxPaperPasteResult(context) {
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, status, text, expect, record } = driver(context);
  const target = paragraph('09');
  const result = '.word-paste-result button[aria-label="粘贴选项"]';
  await resize(1440, 940);
  await scenario(source);
  const original = await text(target);
  const added = 'Clipboard witness ';
  const html = '<span style="color:#8B1266; font-size:18pt; font-style:italic">' + added + '</span>';
  const primary = process.platform === 'darwin' ? 4 : 2;
  await clickGlyph(paragraph('02'), 8, [1, 2]);
  await call('Page.bringToFront');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'c', code: 'KeyC', windowsVirtualKeyCode: 67,
    modifiers: primary, commands: ['copy'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'c', code: 'KeyC', windowsVirtualKeyCode: 67, modifiers: primary });
  const copiedSelection = await evaluate('navigator.clipboard.readText()');
  assert.equal(copiedSelection, 'bravo');
  assert.equal(await evaluate('getSelection().toString()'), copiedSelection);
  await clickGlyph(target, 0);
  await evaluate(`navigator.clipboard.write([new ClipboardItem({
    'text/plain': new Blob([${JSON.stringify(added)}], {type:'text/plain'}),
    'text/html': new Blob([${JSON.stringify(html)}], {type:'text/html'})
  })]).then(() => true)`);
  const initial = (await status()).cursor;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86,
    modifiers: primary, commands: ['paste'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'v', code: 'KeyV', windowsVirtualKeyCode: 86, modifiers: primary });
  await expect(target, added + original);
  await observe(result);
  const style = () => evaluate(`(() => {
    const r = document.querySelector(${JSON.stringify(target)}).querySelector('span');
    return [getComputedStyle(r).color, getComputedStyle(r).fontSize, getComputedStyle(r).fontStyle];
  })()`);
  const copied = await style();
  assert.equal(copied[0], 'rgb(139, 18, 102)');
  const menu = async label => {
    await mouseClick(result);
    await mouseClick('[role=menuitemradio][aria-label=' + JSON.stringify(label) + ']');
  };
  const before = await status();
  await menu('匹配目标格式');
  const matched = await until(async () => {
    const value = await style();
    return value[0] === 'rgb(35, 68, 31)' && value;
  }, 'paste result applies the destination appearance without repeating the text');
  await expect(target, added + original);
  assert.equal(matched[2], 'italic');
  assert.equal((await status()).cursor, initial + 1);
  assert.ok((await status()).revision > before.revision);
  await menu('仅保留文本');
  const plain = await until(async () => {
    const value = await style();
    return value[2] !== 'italic' && value;
  }, 'paste result can retain only text at the original insertion point');
  await expect(target, added + original);
  assert.equal((await status()).cursor, initial + 1);
  await shot('docx-paste-result-options');
  await mouseClick(action('撤销'));
  await expect(target, original);
  assert.equal((await status()).cursor, initial);
  await mouseClick(action('重做'));
  await expect(target, added + original);
  assert.deepEqual(await style(), plain);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  const p = xml.match(/<w:p\b[^>]*w14:paraId="00004609"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(p, /Clipboard witness/u);
  assert.doesNotMatch(p, /8B1266|<w:i\s*\/>/u);
  await reopenSavedOffice(source, target);
  await expect(target, added + original);
  assert.deepEqual(await style(), plain);
  record('paper-paste-result', source, { fixture: source, original, added, copiedSelection, copied, matched, plain });
  passed('DOCX-UI-027-paste-result-options-one-transaction');
}

export async function checkDocxPaperGrammar(context) {
  const fixture = 'docx-64-cedar-well-proofreading.docx';
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, until, passed } = context;
  const { scenario, observe, clickGlyph, typing, status, text, expect, history, record } = driver(context);
  const locale = process.platform === 'darwin';
  assert.ok(locale, 'the native grammar provider requires the macOS desktop build');
  const line = paper + ' p[data-paragraph="word:para:00006401"]';
  const duplicate = ' The pump is is ready.';
  const corrected = ' The pump is ready.';
  const query = () => evaluate(`[...CSS.highlights.get('word-grammar-error') ?? []].map(range => {
    const node = range.startContainer.parentElement.closest('[data-paragraph]');
    return [node?.dataset.paragraph, range.toString(), range.getBoundingClientRect().top];
  })`);
  await resize(1520, 953);
  await scenario(fixture);
  assert.equal(await evaluate('typeof window.mokrew?.checkWordGrammar'), 'function');
  const prior = await text(line);
  const before = (await status()).cursor;
  await clickGlyph(line, prior.length);
  await typing(duplicate);
  await expect(line, prior + duplicate);
  const observed = await until(async () => {
    const result = await query();
    return result.find(([, text]) => text === 'is is');
  }, 'the native AppKit grammar result colors the actual repeated words');
  const point = await clickGlyph(line, prior.length + duplicate.indexOf('is is') + 2);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'right', clickCount: 1 });
  await mouseClick('[role=menuitem][aria-label="语法建议"]');
  await observe('[role=menuitem][aria-label="is"]');
  await shot('docx-native-grammar-suggestion');
  await mouseClick('[role=menuitem][aria-label="is"]');
  await expect(line, prior + corrected);
  assert.equal((await status()).cursor, before + 2);
  await until(async () => !(await query()).some(([, text]) => text === 'is is'), 'the previous grammar candidate disappears after the text changes');
  await history('撤销');
  await expect(line, prior + duplicate);
  await until(async () => (await query()).some(([, text]) => text === 'is is'), 'undo restores the relevant native grammar mark');
  await history('重做');
  await expect(line, prior + corrected);
  await saveDocument();
  const native = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.doesNotMatch(native, /is is/u);
  await reopenSavedOffice(fixture, line);
  await expect(line, prior + corrected);
  await shot('docx-native-grammar-correction-reopened');
  record('paper-grammar', fixture, { fixture, prior, observed, expected: prior + corrected });
  passed('DOCX-032-native-grammar-mark-context-replacement-history-and-reopen');
}

export async function checkDocxPaperSpellingMarks(context) {
  const fixture = 'docx-64-cedar-well-proofreading.docx';
  const { call, evaluate, mouseClick, project, reopenSavedOffice, resize, saveDocument, shot, until, ui, valueOf, passed } = context;
  const { scenario, observe, clickGlyph, text, expect, status, history, record } = driver(context);
  const line = paper + ' p[data-paragraph="word:para:00006402"]';
  const zoom = '.word-zoom-controls input[data-zoom]';
  const native = () => unzipSync(readFileSync(join(project, fixture)));
  const before = native();
  const marks = () => evaluate(`(() => {
    const parent = ${ui(line)};
    return [...CSS.highlights.get('word-spelling-error') ?? []].filter(range => parent.contains(range.startContainer)).map(range => ({
      word: range.toString(), box: range.getBoundingClientRect().toJSON(),
      ink: getComputedStyle(range.startContainer.parentElement, '::highlight(word-spelling-error)').textDecorationColor,
      wave: getComputedStyle(range.startContainer.parentElement, '::highlight(word-spelling-error)').textDecorationStyle,
    }));
  })()`);
  const errors = count => until(async () => {
    const found = (await marks()).filter(mark => mark.word === 'speling');
    return found.length === count && found;
  }, 'the spelling provider has painted the current native ranges');
  await resize(1500, 950);
  await scenario(fixture);
  const baseline = await status();
  const original = await text(line);
  const initial = await errors(2);
  assert.ok(initial.every(hit => hit.wave === 'wavy'));
  await valueOf(zoom, '125%');
  const resized = await until(async () => {
    const found = await marks();
    return found.some(item => item.word === 'speling' && item.box.width > initial[0].box.width * 1.18) && found;
  }, 'the underline follows the reprojected native text');
  const target = await clickGlyph(line, 3, [1, 2]);
  assert.equal(await evaluate('getSelection().toString()'), 'speling');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...target, button: 'right', buttons: 2, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...target, button: 'right', clickCount: 1 });
  const group = '[role=menuitem][aria-label="拼写建议"][aria-haspopup=menu]';
  await observe(group);
  await mouseClick(group);
  const choice = '[role=menuitem][aria-label="spelling"]';
  await observe(choice);
  await shot('docx-native-spelling-wave-and-context-choice');
  await mouseClick(choice);
  const changed = original.replace('speling', 'spelling');
  await expect(line, changed);
  const remaining = await errors(1);
  assert.equal((await status()).cursor, baseline.cursor + 1);
  await history('撤销');
  await expect(line, original);
  await errors(2);
  await history('重做');
  await expect(line, changed);
  await errors(1);
  await saveDocument();
  const after = native();
  const nativeParagraph = strFromU8(after['word/document.xml']).match(/<w:p\b[^>]*w14:paraId="00006402"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(nativeParagraph, /<w:b\b[^>]*\/>[\s\S]*?<w:color w:val="0E628B"\/>[\s\S]*?<w:t[^>]*>spelling<\/w:t>/u);
  assert.deepEqual(after['word/styles.xml'], before['word/styles.xml']);
  await reopenSavedOffice(fixture, line);
  await expect(line, changed);
  assert.ok(await evaluate('!CSS.highlights.has("word-spelling-error")'));
  await mouseClick('.document-reading-controls [aria-label="打印预览"]');
  await observe('.word-print-preview[open] .office-page');
  assert.ok(await evaluate('!CSS.highlights.has("word-spelling-error")'));
  await shot('docx-native-spelling-print-without-marks');
  record('paper-spelling-marks', fixture, { initial, resized, remaining, changed });
  passed('DOCX-032-native-spelling-mark-context-history-and-print');
}

export async function checkDocxPaperLigature(context) {
  const { evaluate, mouseClick, resize, until, shot, saveDocument, reopenSavedOffice, project, passed, ui } = context;
  const { scenario, clickGlyph, typing, press, text, expect, cursor, history, observe, status, record } = driver(context);
  const line = paragraph('02');
  const family = ribbon + ' input[aria-label="字体"]';
  const search = '.word-font-combo-menu input[role=combobox]';
  const file = join(project, source);
  const at = 5;
  await resize(1460, 940);
  await scenario(source);
  const baseline = await status();
  const original = await text(line);
  const measured = await evaluate(`(() => {
    const make = (family, sample, ligatures) => {
      const element = document.createElement('span');
      element.textContent = sample;
      Object.assign(element.style, { fontFamily: family, fontSize: '44px', fontKerning: 'none',
        fontVariantLigatures: ligatures, position: 'absolute', visibility: 'hidden' });
      document.body.append(element);
      try { return element.getBoundingClientRect().width }
      finally { element.remove() }
    };
    const fonts = ['Baskerville', 'Hoefler Text', 'Palatino', 'Didot', 'Big Caslon', 'Times New Roman', 'Georgia', 'Cambria'];
    return fonts.flatMap(family => ['ffi', 'ffl', 'fi', 'fl'].map(sample => ({ family, sample,
      normal: make(family, sample, 'common-ligatures'), separate: make(family, sample, 'none') })));
  })()`);
  const font = measured.find(item => Math.abs(item.normal - item.separate) > .1);
  assert.ok(font, JSON.stringify(measured));
  const statement = ' ' + font.sample + ' ﬃ ';
  await clickGlyph(line, at);
  await mouseClick(family);
  await observe(search);
  await typing(font.family);
  await press('ArrowDown', 'ArrowDown', 40);
  await press('Enter', 'Enter', 13);
  await until(async () => (await cursor())?.offset === at, 'choosing the document font restores the original caret');
  assert.equal((await status()).cursor, baseline.cursor);
  await typing(statement);
  const changed = original.slice(0, at) + statement + original.slice(at);
  await expect(line, changed);
  const run = await evaluate(`Array.from(${ui(line)}.querySelectorAll('.word-run')).find(node => node.textContent === ${JSON.stringify(statement)})?.style.fontFamily`);
  assert.ok(run.includes(font.family));
  const visual = () => evaluate(`(() => {
    const selected = getSelection();
    const box = selected.getRangeAt(0).getBoundingClientRect();
    return { x: box.left, y: box.top };
  })()`);
  await clickGlyph(line, at + 1);
  const path = [];
  const last = at + 1 + font.sample.length;
  for (let offset = at + 1; offset <= last; offset++) {
    const point = await cursor();
    assert.equal(point.offset, offset);
    const location = await visual();
    if (path.length) assert.ok(location.x >= path.at(-1).x);
    path.push({ offset, ...location });
    if (offset < last) await press('ArrowRight', 'ArrowRight', 39);
  }
  const compatibility = changed.indexOf('ﬃ');
  await clickGlyph(line, compatibility);
  await press('Delete', 'Delete', 46);
  const deleted = changed.slice(0, compatibility) + changed.slice(compatibility + 1);
  await expect(line, deleted);
  await history('撤销');
  await expect(line, changed);
  await history('重做');
  await expect(line, deleted);
  await history('撤销');
  await expect(line, changed);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(file))['word/document.xml']);
  assert.ok(xml.includes(statement));
  assert.match(xml, new RegExp('w:ascii="' + font.family + '"', 'u'));
  await reopenSavedOffice(source, line);
  await expect(line, changed);
  await shot('docx-font-ligature-and-logical-caret-reopened');
  record('paper-ligature', source, { font, measured, run, path, compatibility });
  passed('DOCX-027-rendered-ligature-logical-steps-and-roundtrip');
}

export async function checkDocxPaperGraphemes(context) {
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed } = context;
  const { scenario, clickGlyph, press, text, expect, typing, cursor, record } = driver(context);
  const paragraphSelector = paragraph('02');
  const accent = 'e\u0301';
  const emoji = '👩‍💻';
  const offset = 6;
  await resize(1400, 920);
  await scenario(source);
  const original = await text(paragraphSelector);
  const model = (value) => original.slice(0, offset) + value + original.slice(offset);
  await clickGlyph(paragraphSelector, offset);
  await typing(accent + emoji);
  await expect(paragraphSelector, model(accent + emoji));
  const inserted = await cursor();
  assert.equal(inserted.offset, offset + accent.length + emoji.length);
  await press('ArrowLeft', 'ArrowLeft', 37);
  assert.equal((await cursor()).offset, offset + accent.length);
  await press('ArrowLeft', 'ArrowLeft', 37);
  assert.equal((await cursor()).offset, offset);
  await press('ArrowRight', 'ArrowRight', 39, 8);
  assert.equal(await evaluate('getSelection().toString()'), accent);
  await press('ArrowLeft', 'ArrowLeft', 37, 8);
  assert.equal((await cursor()).offset, offset);
  await press('ArrowRight', 'ArrowRight', 39);
  await press('Backspace', 'Backspace', 8);
  await expect(paragraphSelector, model(emoji));
  assert.equal((await cursor()).offset, offset);
  await mouseClick(action('撤销'));
  await expect(paragraphSelector, model(accent + emoji));
  await mouseClick(action('重做'));
  await expect(paragraphSelector, model(emoji));
  await press('Delete', 'Delete', 46);
  await expect(paragraphSelector, original);
  await mouseClick(action('撤销'));
  await expect(paragraphSelector, model(emoji));
  await mouseClick(action('重做'));
  await expect(paragraphSelector, original);
  await mouseClick(action('撤销'));
  await expect(paragraphSelector, model(emoji));
  await shot('docx-unicode-grapheme-geometry');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, source)));
  const xml = strFromU8(archive['word/document.xml']);
  assert.ok(xml.includes(emoji));
  assert.ok(!xml.includes(accent));
  await reopenSavedOffice(source, paragraphSelector);
  await expect(paragraphSelector, model(emoji));
  record('paper-graphemes', source, { fixture: source, offset, inserted, accent, emoji, saved: model(emoji) });
  passed('DOCX-027-emoji-and-combining-grapheme-edit-roundtrip', 'DOCX-019-keyboard-shift-anchor');
}

export async function checkDocxPaperWritingDirections(context) {
  const { evaluate, resize, toggleMax, mouseClick, shot, saveDocument, reopenSavedOffice, project, until, passed } = context;
  const { scenario, clickGlyph, press, status, typing, record } = driver(context);
  const at = () => evaluate(`(() => {
    const selection = getSelection();
    const node = selection?.focusNode, paragraph = node?.parentElement?.closest('p[data-paragraph]');
    if (!paragraph || !selection.isCollapsed || !selection.rangeCount) return;
    const style = getComputedStyle(paragraph);
    const rect = selection.getRangeAt(0).getBoundingClientRect();
    return { id: paragraph.dataset.paragraph, offset: selection.focusOffset, x: rect.left, y: rect.top,
      direction: style.direction, writingMode: style.writingMode };
  })()`);
  const find = async match => {
    const id = await until(() => evaluate(`[...document.querySelectorAll('.document-body p[data-word-paper-text]')].find(paragraph =>
      paragraph.textContent.startsWith(${JSON.stringify(match)}))?.dataset.paragraph`), 'find the authored run ' + match);
    return paper + ' p[data-paragraph=' + JSON.stringify(id) + ']';
  };
  await resize(1536, 960);
  await scenario(paperWritingDirectionFixtures[0]);
  const rtl = await find('مختبر');
  const initial = (await status()).cursor;
  await clickGlyph(rtl, 3);
  const before = await at();
  assert.equal(before.direction, 'rtl');
  await press('ArrowRight', 'ArrowRight', 39);
  const right = await at();
  assert.equal(right.id, before.id);
  assert.ok(right.x > before.x + 1 && right.offset < before.offset);
  await press('ArrowLeft', 'ArrowLeft', 37);
  assert.deepEqual(await at(), before);
  await press('ArrowRight', 'ArrowRight', 39, 8);
  const selected = await evaluate(`(() => {
    const selection = getSelection();
    const bounds = selection.getRangeAt(0).getBoundingClientRect();
    return { text: selection.toString(), left: bounds.left, right: bounds.right, anchor: selection.anchorOffset, focus: selection.focusOffset };
  })()`);
  assert.equal([...selected.text].length, 1);
  assert.equal(selected.anchor, before.offset);
  assert.equal(selected.focus, right.offset);
  assert.ok(selected.left >= before.x - 1 && selected.right <= right.x + 1);
  assert.equal((await status()).cursor, initial);
  await shot('docx-rtl-caret-selection');
  record('paper-rtl-caret', undefined, { fixture: paperWritingDirectionFixtures[0], before, right, selected });

  await toggleMax(false);
  const fixture = paperWritingDirectionFixtures[1];
  await scenario(fixture);
  const vertical = await find('潮闸开合');
  const baseline = (await status()).cursor;
  await clickGlyph(vertical, 3);
  const verticalBefore = await at();
  assert.equal(verticalBefore.writingMode, 'vertical-rl');
  await press('ArrowDown', 'ArrowDown', 40);
  const below = await at();
  assert.equal(below.id, verticalBefore.id);
  assert.ok(below.y > verticalBefore.y + 1);
  assert.equal(below.offset, verticalBefore.offset + 1);
  await press('ArrowUp', 'ArrowUp', 38, 8);
  assert.equal(await evaluate('getSelection().toString().length'), 1);
  await shot('docx-vertical-caret-selection');
  await press('ArrowDown', 'ArrowDown', 40);
  await typing('验');
  const visible = value => until(() => evaluate(`document.querySelector(${JSON.stringify(vertical)}).innerText.includes('验') === ${value}`), 'paint the vertical native text');
  await visible(true);
  assert.equal((await status()).cursor, baseline + 1);
  await mouseClick(action('撤销'));
  await visible(false);
  await mouseClick(action('重做'));
  await visible(true);
  await saveDocument();
  const saved = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(saved, /<w:textDirection\b[^>]*w:val="tbRlV"/u);
  assert.match(saved, /潮闸开合[\s\S]{0,400}验/u);
  await reopenSavedOffice(fixture, vertical);
  await visible(true);
  assert.equal(await evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(vertical)})).writingMode`), 'vertical-rl');
  await shot('docx-vertical-edited-reopened');
  record('paper-vertical-caret', fixture, { fixture, verticalBefore, below });
  passed('DOCX-027-bidirectional-and-vertical-caret-and-selection-roundtrip');
}

export async function checkDocxPaperWhitespace(context) {
  const { call, evaluate, mouseClick, openOffice, resize, shot, project, passed, until } = context;
  const { status, record } = driver(context);
  const stack = '.document-pages[data-word-pages]';
  const toggle = '.document-reading-controls button[aria-label="折叠页间白边"]';
  const sourceFile = join(project, source);
  const original = readFileSync(sourceFile);
  await resize(1420, 920);
  await openOffice(source, paper);
  const start = await status();
  const geometry = () => evaluate(`(() => {
    const page = document.querySelector(${JSON.stringify(paper)});
    const viewport = page.closest('.document-body');
    const root = document.querySelector(${JSON.stringify(stack)});
    const box = page.getBoundingClientRect(), style = getComputedStyle(page);
    const compact = root.hasAttribute('data-word-trim-whitespace');
    const top = parseFloat(style.paddingTop), bottom = parseFloat(style.paddingBottom);
    const overlap = compact ? Math.max(0, bottom - 4) * box.width / page.offsetWidth : 0;
    return { compact, top, bottom, visibleHeight: box.height - overlap - (compact ? Math.max(0, top - 4) * box.width / page.offsetWidth : 0),
      scrollHeight: viewport.scrollHeight, x: box.left + 15, y: box.bottom - overlap - 2 };
  })()`);
  const double = async ({ x, y }) => {
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x, y });
    await until(() => evaluate(`document.querySelector(${JSON.stringify(stack)}).hasAttribute('data-word-whitespace-edge')`),
      'the paper boundary exposes a whitespace control');
    for (const clickCount of [1, 2]) {
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', clickCount, buttons: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x, y, button: 'left', clickCount });
    }
  };
  const expanded = await geometry();
  await double(expanded);
  const folded = await until(async () => {
    const layout = await geometry();
    return layout.compact && layout.visibleHeight < expanded.visibleHeight - 20 && layout;
  }, 'folding whitespace changes the true visible paper extent');
  assert.ok(folded.scrollHeight < expanded.scrollHeight);
  assert.deepEqual([folded.top, folded.bottom], [expanded.top, expanded.bottom]);
  await shot('docx-paper-whitespace-folded');
  await double(folded);
  await until(async () => {
    const layout = await geometry();
    return !layout.compact && layout.scrollHeight === expanded.scrollHeight;
  }, 'double-click restores the complete paper and scrollbar');
  await mouseClick(toggle);
  await until(async () => (await geometry()).compact, 'the accessible view control applies the same setting');
  await mouseClick(toggle);
  await until(async () => !(await geometry()).compact, 'the accessible view control restores whitespace');
  assert.equal((await status()).revision, start.revision);
  assert.deepEqual(readFileSync(sourceFile), original);
  record('paper-whitespace', undefined, { fixture: source, expanded, folded });
  passed('DOCX-002-paper-whitespace-roundtrip');
}

export async function checkDocxPaperGridlines(context) {
  const [fixture] = paperGridlineFixtures;
  const { call, evaluate, mouseClick, resize, shot, project, passed, until } = context;
  const { scenario, observe, press, status, record } = driver(context);
  const cell = paper + ' table[data-word-borderless] [data-word-cell]';
  const toggle = action('表格网格线');
  const state = () => evaluate(`(() => {
    const cell = document.querySelector(${JSON.stringify(cell)});
    const css = getComputedStyle(cell);
    const rect = cell.getBoundingClientRect();
    return { outline: css.outlineStyle, color: css.outlineColor, token: css.getPropertyValue('--word-grid').trim(),
      width: rect.width, height: rect.height, border: css.borderTopStyle };
  })()`);
  const original = readFileSync(join(project, fixture));
  await resize(1520, 960);
  await scenario(fixture);
  await observe(cell);
  const before = await status();
  const originalState = await state();
  assert.equal(originalState.border, 'none');
  assert.equal(originalState.outline, 'none');
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  await mouseClick(toggle);
  const marked = await until(async () => {
    const result = await state();
    return result.outline === 'dashed' && result;
  }, 'the edit view shows dashed gridlines around the borderless cells');
  assert.deepEqual([marked.width, marked.height, marked.border], [originalState.width, originalState.height, originalState.border]);
  const tokenColor = await evaluate(`(() => {
    const cell = document.querySelector(${JSON.stringify(cell)});
    const canvas = document.createElement('canvas').getContext('2d');
    canvas.fillStyle = getComputedStyle(cell).getPropertyValue('--word-grid');
    return canvas.fillStyle;
  })()`);
  assert.equal(tokenColor, marked.token);
  await shot('docx-borderless-gridlines-on');
  await mouseClick(toggle);
  await until(async () => (await state()).outline === 'none', 'turning gridlines off removes the edit overlay');
  const edge = await evaluate(`(() => {
    const box = document.querySelector(${JSON.stringify(cell)}).getBoundingClientRect();
    return { x: box.right - .5, y: box.top + box.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...edge });
  await until(() => evaluate('document.querySelector(".document-body").dataset.wordTableEdge === "column"'),
    'a hidden gridline retains its original column resize target');
  await mouseClick(toggle);
  await mouseClick('button.document-mode[aria-label="只读"]');
  await until(async () => (await state()).outline === 'none', 'reading mode excludes the edit gridlines');
  await mouseClick('.document-reading-controls button[aria-label="打印预览"]');
  const preview = '.word-print-preview[open] .word-print-paper table';
  await observe(preview);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(preview)}).hasAttribute('data-word-borderless')`), false);
  await shot('docx-borderless-gridlines-print-preview');
  await press('Escape', 'Escape', 27);
  const after = await status();
  assert.deepEqual([after.cursor, after.dirty], [before.cursor, before.dirty]);
  assert.deepEqual(readFileSync(join(project, fixture)), original);
  record('paper-gridlines', undefined, { fixture, originalState, marked, edge });
  passed('DOCX-068-nonprinting-themed-table-gridlines');
}

export async function checkDocxPaperScrolling(context) {
  const { call, evaluate, mouseClick, resize, shot, project, passed, until } = context;
  const { scenario, clickGlyph, press, cursor, status, record, typing } = driver(context);
  const root = '.document-body';
  const measure = () => evaluate(`(() => {
    const view = document.querySelector(${JSON.stringify(root)});
    const rect = view.getBoundingClientRect();
    return { x: view.scrollLeft, y: view.scrollTop, width: view.clientWidth, height: view.clientHeight,
      scrollWidth: view.scrollWidth, scrollHeight: view.scrollHeight, left: rect.left, top: rect.top, right: rect.right,
      page: document.querySelector('.word-page-status')?.textContent };
  })()`);
  const mouse = (type, x, y, extra = {}) => call('Input.dispatchMouseEvent', { type, x, y, ...extra });
  const click = async (x, y) => {
    await mouse('mousePressed', x, y, { button: 'left', buttons: 1, clickCount: 1 });
    await mouse('mouseReleased', x, y, { button: 'left', clickCount: 1 });
  };
  const stable = async description => {
    let prior = await measure();
    return until(async () => {
      const next = await measure();
      const same = next.y === prior.y;
      prior = next;
      return same && next;
    }, description);
  };
  await resize(1280, 780);
  await scenario(authoredPage);
  const file = join(project, authoredPage);
  const bytes = readFileSync(file);
  const history = await status();
  const p = paper + ' p[data-word-paper-text]';
  await clickGlyph(p, 3);
  const originalCaret = await cursor();
  const beginning = await measure();
  const x = beginning.left + beginning.width / 2, y = beginning.top + beginning.height / 2;
  await mouse('mouseWheel', x, y, { deltaX: 0, deltaY: Math.min(1400, beginning.scrollHeight - beginning.height - 30) });
  await until(async () => {
    const current = await measure();
    return current.y > beginning.y + 250 && current.page !== beginning.page && current;
  }, 'scroll wheel advances the paginated DOCX status');
  const wheel = await stable('wheel scrolling settles before moving the native scrollbar');
  assert.equal((await cursor()).id, originalCaret.id);
  assert.equal((await cursor()).offset, originalCaret.offset);
  const scrollbarX = wheel.left + wheel.width + (wheel.right - wheel.left - wheel.width) / 2;
  assert.ok(wheel.right - wheel.left > wheel.width);
  const clickY = wheel.y + wheel.height * 1.5 > wheel.scrollHeight ? wheel.top + 3 : wheel.top + wheel.height - 6;
  await click(scrollbarX, clickY);
  await until(async () => {
    const current = await measure();
    return Math.abs(current.y - wheel.y) > 120 && current;
  }, 'clicking the actual scrollbar track changes the reading position');
  const track = await stable('the scrollbar stops after the track click');
  const thumbLength = Math.max(26, track.height ** 2 / track.scrollHeight);
  const thumbY = track.top + thumbLength / 2 + track.y / (track.scrollHeight - track.height) * (track.height - thumbLength);
  const delta = track.y > 0 ? -Math.min(90, thumbY - track.top - 9) : 90;
  await mouse('mousePressed', scrollbarX, thumbY, { button: 'left', buttons: 1, clickCount: 1 });
  await mouse('mouseMoved', scrollbarX, thumbY + delta, { buttons: 1 });
  await mouse('mouseReleased', scrollbarX, thumbY + delta, { button: 'left', clickCount: 1 });
  const dragged = await until(async () => {
    const current = await measure();
    return Math.abs(current.y - track.y) > 50 && current;
  }, 'dragging the scrollbar thumb moves the actual paper viewport').catch(async error => {
    console.error({ wheel, track, scrollbarX, thumbLength, thumbY, delta, current: await measure() });
    await shot('docx-scrollbar-thumb-diagnostic');
    throw error;
  });
  const zoom = '.word-zoom-controls input[data-zoom]';
  await mouseClick(zoom);
  const primary = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
    modifiers: primary, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers: primary });
  await typing('200');
  await press('Enter', 'Enter', 13);
  const enlarged = await until(async () => {
    const current = await measure();
    return current.scrollWidth > current.width + 100 && current;
  }, 'enlarged Word paper makes the horizontal scrollbar available');
  await mouse('mouseWheel', x, y, { deltaX: 0, deltaY: 120, modifiers: 8 });
  const shifted = await until(async () => {
    const current = await measure();
    return current.x > enlarged.x + 70 && current;
  }, 'shift-wheel maps real input to the horizontal paper scrollbar');
  assert.ok(Math.abs(shifted.y - enlarged.y) < 2);
  assert.equal((await status()).cursor, history.cursor);
  assert.deepEqual(readFileSync(file), bytes);
  await shot('docx-paper-scrollbar-state');
  record('paper-scrolling', undefined, { fixture: authoredPage, beginning, wheel, track, dragged, enlarged, shifted, originalCaret });
  passed('DOCX-UI-010-wheel-track-thumb-horizontal');
}

export async function checkDocxPaperGlyphHits(context) {
  const [fixture] = paperGlyphHitFixtures;
  const { evaluate, call, resize, shot, saveDocument, reopenSavedOffice, project, passed, ui } = context;
  const { scenario, cursor, text, expect, typing, history, status, record } = driver(context);
  await resize(1430, 930);
  await scenario(fixture);
  const line = paper + ' p[data-paragraph="word:para:38100005"]';
  const original = await text(line);
  const file = join(project, fixture);
  const originalArchive = unzipSync(readFileSync(file));
  await evaluate(`${ui(line)}.scrollIntoView({ block: 'center' })`);
  const points = await evaluate(`(() => {
    const line = ${ui(line)};
    const glyphs = [...line.querySelectorAll('.word-run')];
    const plain = glyphs[0].getBoundingClientRect();
    return ['sub','super'].map(align => {
      const run = glyphs.find(item => getComputedStyle(item).verticalAlign === align);
      const prefix = new Range();
      prefix.selectNodeContents(line);
      prefix.setEndBefore(run);
      const bounds = run.getBoundingClientRect();
      return { align, label: run.textContent, left: bounds.left, right: bounds.right, y: bounds.y + bounds.height / 2,
        offset: prefix.toString().length, baseline: plain.y + plain.height / 2 };
    });
  })()`);
  assert.ok(points[0].y > points[0].baseline && points[1].y < points[1].baseline);
  const before = await status();
  const trace = [];
  for (const glyph of points) for (const trailing of [false, true]) {
    const x = trailing ? glyph.right - 1 : glyph.left + 1;
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', x, y: glyph.y, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x, y: glyph.y, button: 'left', clickCount: 1 });
    const position = await cursor();
    assert.equal(position.id, 'word:para:38100005');
    assert.equal(position.offset, glyph.offset + (trailing ? glyph.label.length : 0));
    trace.push({ align: glyph.align, trailing, x, y: glyph.y, position });
  }
  assert.equal((await status()).cursor, before.cursor);
  const end = trace.at(-1).position.offset;
  const edited = original.slice(0, end) + '5' + original.slice(end);
  const format = () => evaluate(`Array.from(${ui(line)}.querySelectorAll('.word-run'))
    .filter(run => ['sub','super'].includes(getComputedStyle(run).verticalAlign))
    .map(run => [getComputedStyle(run).verticalAlign, run.textContent])`);
  await typing('5');
  await expect(line, edited);
  const expectedFormatting = await format();
  assert.equal(expectedFormatting.filter(([align]) => align === 'super').map(([, value]) => value).join(''), '35');
  await history('撤销');
  await expect(line, original);
  await history('重做');
  await expect(line, edited);
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['word/styles.xml'], originalArchive['word/styles.xml']);
  const xml = strFromU8(saved['word/document.xml']);
  assert.match(xml, /<w:vertAlign w:val="subscript"\/>[\s\S]*?>2<\/w:t>/u);
  assert.match(xml, /<w:vertAlign w:val="superscript"\/>[\s\S]*?>3?5<\/w:t>/u);
  await reopenSavedOffice(fixture, line);
  await expect(line, edited);
  assert.deepEqual(await format(), expectedFormatting);
  await shot('docx-superscript-subscript-caret-reopened');
  record('paper-raised-lowered-glyphs', fixture, { points, trace, original, edited, expectedFormatting });
  passed('DOCX-015-glyph-hits-around-native-subscript-and-superscript');
}

export async function checkDocxPaperKeyboardLines(context) {
  const { evaluate, call, resize, until, shot, saveDocument, reopenSavedOffice, project, passed, ui } = context;
  const { scenario, clickGlyph, typing, press, cursor, text, expect, status, history, record } = driver(context);
  const target = paragraph('12');
  const first = target + ':not([data-word-fragment-start])';
  const continued = target + '[data-word-fragment-start]';
  const screen = async () => ({ ...await cursor(), ...await evaluate(`(() => {
    const range = getSelection().getRangeAt(0);
    const box = range.getClientRects()[0];
    const viewport = document.querySelector('.document-body').getBoundingClientRect();
    return { x: box?.left, y: box?.top, h: box?.height, top: viewport.top, bottom: viewport.bottom,
      scroll: document.querySelector('.document-body').scrollTop,
      container: (range.startContainer instanceof Element ? range.startContainer : range.startContainer.parentElement)?.outerHTML.slice(0, 180) };
  })()`) });
  const arrow = (name, mods = 0) => press('Arrow' + name, 'Arrow' + name, { Left: 37, Up: 38, Right: 39, Down: 40 }[name], mods);
  const mac = process.platform === 'darwin';
  await resize(1500, 960);
  await scenario(source);
  const before = await status();
  const simple = paragraph('02');
  await clickGlyph(simple, 2);
  const origin = await cursor();
  await arrow('Right', mac ? 1 : 2);
  const wordEnd = await cursor();
  assert.equal(wordEnd.id, origin.id);
  assert.ok(wordEnd.offset >= 5 && wordEnd.offset <= 6);
  await arrow('Left', mac ? 1 : 2);
  const wordStart = await cursor();
  assert.equal(wordStart.offset, 0);
  assert.equal((await status()).cursor, before.cursor);

  const original = await text(target);
  const filler = 'Measured visual lines with baseline spacing and the same editing coordinate. '.repeat(42);
  const start = 10;
  await clickGlyph(first, start);
  await typing(filler);
  const expanded = original.slice(0, start) + filler + original.slice(start);
  await expect(target, expanded);
  const seam = await until(() => evaluate(`Number(${ui(continued)}?.dataset.wordFragmentStart)`), 'the long logical paragraph spans a rendered page boundary');
  const firstLength = await text(first).then(value => value.length);
  assert.equal(seam, firstLength);
  const checkpoints = [];
  await clickGlyph(first, seam - 3);
  for (let index = 0; index < 8; index++) {
    const current = await screen();
    assert.equal(current.id, 'word:para:00004612', JSON.stringify({ index, seam, current, checkpoints }));
    assert.ok(current.offset >= (checkpoints.at(-1)?.offset ?? seam - 4));
    checkpoints.push(current);
    if (current.offset >= seam + 2) break;
    await arrow('Right');
  }
  const leadingPage = checkpoints[0].page, following = checkpoints.find(point => point.page > leadingPage);
  assert.ok(following && checkpoints.at(-1).offset >= seam + 2, JSON.stringify(checkpoints));
  await until(async () => {
    const current = await screen();
    return current.page > leadingPage && current.y >= current.top && current.y + current.h <= current.bottom;
  }, 'keyboard crossing the page boundary keeps the caret visible');
  const reverse = [];
  for (let index = 0; index < 8; index++) {
    const current = await screen();
    assert.ok(current.offset <= (reverse.at(-1)?.offset ?? seam + 5));
    reverse.push(current);
    if (current.offset < seam && current.page === leadingPage) break;
    await arrow('Left');
  }
  assert.ok(reverse.at(-1).offset < seam && reverse.at(-1).page === leadingPage, JSON.stringify(reverse));
  await shot('docx-keyboard-caret-first-page-fragment');

  const lineStart = await clickGlyph(continued, 17);
  const firstVisual = await screen();
  assert.ok(firstVisual.offset >= seam + 15);
  await arrow('Down');
  const down = await screen();
  assert.ok(down.y > firstVisual.y && down.offset > firstVisual.offset);
  assert.ok(Math.abs(down.x - firstVisual.x) <= 11, JSON.stringify({ firstVisual, down }));
  await arrow('Down');
  const downTwice = await screen();
  assert.ok(downTwice.y > down.y && Math.abs(downTwice.x - firstVisual.x) <= 11);
  await arrow('Up');
  const up = await screen();
  assert.equal(up.offset, down.offset);
  await arrow('Up');
  assert.equal((await screen()).offset, firstVisual.offset);
  if (mac) await arrow('Left', 4);
  else await press('Home', 'Home', 36);
  const startOfLine = await screen();
  assert.equal(startOfLine.offset, seam);
  assert.equal(startOfLine.page, firstVisual.page);
  if (mac) await arrow('Right', 4);
  else await press('End', 'End', 35);
  const endOfLine = await screen();
  assert.ok(endOfLine.offset > firstVisual.offset && endOfLine.page === firstVisual.page);
  if (mac) await arrow('Up', 4);
  else await press('Home', 'Home', 36, 2);
  const startOfBody = await screen();
  assert.equal(startOfBody.id, 'word:para:00004601');
  assert.equal(startOfBody.offset, 0);
  if (mac) await arrow('Down', 4);
  else await press('End', 'End', 35, 2);
  const endOfBody = await screen();
  assert.equal(endOfBody.id, 'word:para:00004615');
  assert.equal(endOfBody.offset, (await text(paragraph('15'))).length);
  await clickGlyph(continued, 17);
  if (mac) await arrow('Right', 4);
  else await press('End', 'End', 35);
  assert.equal((await screen()).offset, endOfLine.offset);
  assert.equal((await status()).cursor, before.cursor + 1);
  const selection = await evaluate('getSelection().isCollapsed');
  assert.equal(selection, true);
  await typing('行尾');
  const saved = expanded.slice(0, endOfLine.offset) + '行尾' + expanded.slice(endOfLine.offset);
  await expect(target, saved);
  await history('撤销');
  await expect(target, expanded);
  await history('撤销');
  await expect(target, original);
  await history('重做');
  await expect(target, expanded);
  await history('重做');
  await expect(target, saved);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(xml, /<w:p\b[^>]*w14:paraId="00004612"[\s\S]*?行尾/u);
  await reopenSavedOffice(source, target);
  await expect(target, saved);
  await shot('docx-keyboard-caret-saved-reopened');
  record('paper-keyboard-lines', source, { origin, wordEnd, wordStart, seam, checkpoints, reverse, lineStart, firstVisual, down, downTwice, up,
    startOfLine, endOfLine, startOfBody, endOfBody });
  passed('DOCX-023-024-native-word-and-line-caret-step-across-page');
}

export async function checkDocxPaperCaretBoundaries(context) {
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, press, cursor, typing, text, expect, status, history, record } = driver(context);
  const line = paragraph('04');
  const last = paragraph('12');
  const next = paragraph('13');
  const sourcePosition = () => evaluate(`(() => {
    const selection = getSelection();
    if (!selection.isCollapsed || !selection.rangeCount) return;
    const range = selection.getRangeAt(0);
    const paragraph = (range.startContainer.parentElement?.closest('[data-paragraph]') ??
      (range.startContainer instanceof Element && range.startContainer.closest('[data-paragraph]')));
    if (!paragraph) return;
    const prefix = new Range();
    prefix.selectNodeContents(paragraph);
    prefix.setEnd(range.startContainer, range.startOffset);
    const measure = node => {
      if (node.nodeType === Node.TEXT_NODE) return node.length;
      if (node.nodeType === Node.ELEMENT_NODE && node.hasAttribute('data-word-inline-length')) return Number(node.dataset.wordInlineLength);
      return [...node.childNodes].reduce((total, child) => total + measure(child), 0);
    };
    const caret = range.getClientRects()[0];
    return { id: paragraph.dataset.paragraph, page: Number(paragraph.closest('[data-document-page]').dataset.documentPage),
      offset: Number(paragraph.dataset.wordFragmentStart ?? 0) + measure(prefix.cloneContents()), y: caret?.top };
  })()`);
  await resize(1500, 990);
  await scenario(source);
  const original = await text(line);
  await clickGlyph(line, 10);
  const position = await sourcePosition();
  const has = nested => evaluate(`Boolean(document.querySelector(${JSON.stringify(line + ' ' + nested)}))`);
  await press('Enter', 'Enter', 13, 8);
  const downstream = await until(async () => {
    const current = await sourcePosition();
    return await has('[data-word-soft-break]') && current?.offset === position.offset + 1 && current;
  }, 'a soft break places the caret at the start of the next line');
  await press('ArrowLeft', 'ArrowLeft', 37);
  const upstream = await sourcePosition();
  assert.equal(upstream.offset, position.offset);
  await press('ArrowRight', 'ArrowRight', 39);
  const returned = await sourcePosition();
  assert.equal(returned.offset, downstream.offset);
  if (returned.y !== undefined && upstream.y !== undefined) assert.ok(returned.y > upstream.y);
  await press('Tab', 'Tab', 9);
  await until(() => has('[data-word-tab]'), 'body Tab creates one native tab on the continuation line');
  await typing('续行');
  const expected = original.slice(0, position.offset) + '续行' + original.slice(position.offset);
  await until(async () => (await text(line)).replace(/[\n\t]/gu, '') === expected, 'typing continues at the post-break caret');
  for (const check of [
    async () => (await text(line)).replace(/[\n\t]/gu, '') === original,
    async () => !(await has('[data-word-tab]')),
    async () => !(await has('[data-word-soft-break]')),
  ]) {
    await mouseClick(action('撤销'));
    await until(check, 'undo restores the prior soft-break editing state');
  }
  for (const check of [() => has('[data-word-soft-break]'), () => has('[data-word-tab]'),
    async () => (await text(line)).replace(/[\n\t]/gu, '') === expected]) {
    await mouseClick(action('重做'));
    await until(check, 'redo restores the post-break controls and text');
  }
  await clickGlyph(last, (await text(last)).length - 2);
  await press('End', 'End', 35);
  const lastPage = await cursor();
  assert.equal(lastPage.id, 'word:para:00004612');
  await clickGlyph(next, 0);
  const nextPage = await cursor();
  assert.equal(nextPage.page, lastPage.page + 1);
  assert.equal(nextPage.offset, 0);
  assert.notEqual(nextPage.id, lastPage.id);
  const lastParagraph = paragraph('15');
  const finalText = await text(lastParagraph);
  const blankPoint = async (selector, below) => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(selector)});
    node.scrollIntoView({ block: 'center', inline: 'nearest' });
    const box = node.getBoundingClientRect();
    return { x: box.left + (box.width / 2), y: ${below} ? box.bottom + 24 : box.top + (box.height / 2) };
  })()`);
  const click = async point => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', buttons: 0, clickCount: 1 });
  };
  const beforeBlank = await status();
  const finalBlank = await blankPoint(lastParagraph, true);
  await click(finalBlank);
  const ending = await cursor();
  assert.equal(ending.id, 'word:para:00004615');
  assert.equal(ending.offset, finalText.length);
  assert.equal((await status()).cursor, beforeBlank.cursor);
  await press('Enter', 'Enter', 13);
  const empty = await until(async () => {
    const point = await cursor();
    return point && point.id !== ending.id && point.offset === 0 && point;
  }, 'Enter moves into a new empty paragraph at the end of the Word document');
  const emptyLine = paper + ' p[data-paragraph=' + JSON.stringify(empty.id) + ']';
  await clickGlyph(lastParagraph, 2);
  const emptyClick = await blankPoint(emptyLine, false);
  await click(emptyClick);
  assert.equal((await cursor()).id, empty.id);
  assert.equal((await cursor()).offset, 0);
  assert.equal((await status()).cursor, beforeBlank.cursor + 1);
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('显示格式标记'));
  await until(() => evaluate('Boolean(document.querySelector(".word-format-mark[data-word-format-mark=paragraph]"))'), 'paragraph marks are painted over the current viewport');
  await click(await blankPoint(emptyLine, false));
  await press('ArrowLeft', 'ArrowLeft', 37, 8);
  const paragraphBoundary = await evaluate(`(() => {
    const selected = getSelection();
    const paragraph = node => (node instanceof Element ? node : node.parentElement).closest('[data-paragraph]').dataset.paragraph;
    return { anchor: paragraph(selected.anchorNode), focus: paragraph(selected.focusNode), value: selected.toString(),
      marking: document.querySelector('.word-format-mark[data-word-format-mark="paragraph"]')?.textContent };
  })()`);
  assert.deepEqual([paragraphBoundary.anchor, paragraphBoundary.focus], [empty.id, ending.id]);
  assert.equal(paragraphBoundary.marking, '¶');
  await shot('docx-empty-paragraph-selection-markers');
  await press('ArrowRight', 'ArrowRight', 39);
  await until(async () => (await cursor())?.id === empty.id, 'the insertion point returns to the empty paragraph');
  await typing('空段落检查');
  await expect(emptyLine, '空段落检查');
  await history('撤销');
  await expect(emptyLine, '');
  await history('重做');
  await expect(emptyLine, '空段落检查');
  await saveDocument();
  const bytes = unzipSync(readFileSync(join(project, source)));
  const xml = strFromU8(bytes['word/document.xml']);
  const native = xml.match(/<w:p\b[^>]*w14:paraId="00004604"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(native, /<w:br\/>[\s\S]*?<w:tab\/>[\s\S]*?续行/u);
  assert.match(xml, /空段落检查/u);
  await reopenSavedOffice(source, line);
  assert.equal((await text(line)).replace(/[\n\t]/gu, ''), expected);
  assert.ok(await has('[data-word-soft-break]') && await has('[data-word-tab]'));
  await expect(emptyLine, '空段落检查');
  await shot('docx-soft-break-and-tab-reopened');
  record('paper-caret-boundaries', source, { fixture: source, position, downstream, upstream, returned, lastPage, nextPage,
    finalBlank, ending, emptyClick, empty, paragraphBoundary });
  passed('DOCX-024-soft-break-caret-and-page-boundaries', 'DOCX-UI-026-body-Enter-Shift-Enter-Tab',
    'DOCX-016-paper-end-and-empty-paragraph-targets');
}

export async function checkDocxPaperHeadingFold(context) {
  const [fixture] = paperHeadingTreeFixtures;
  const { call, evaluate, mouseClick, resize, project, shot, until, passed } = context;
  const { scenario, clickGlyph, cursor, observe, record, status } = driver(context);
  const heading = title => evaluate(`[...document.querySelectorAll('p[data-word-outline-level][data-paragraph]')]
    .find(node => node.textContent.trim() === ${JSON.stringify(title)}).dataset.paragraph`);
  const paperLine = id => '.document-body p[data-paragraph=' + JSON.stringify(id) + ']';
  const toggle = id => '[data-word-paper-heading-toggle=' + JSON.stringify(id) + ']';
  const shown = selector => evaluate(`Boolean(document.querySelector(${JSON.stringify(selector)}))`);
  await resize(1500, 950);
  await scenario(fixture);
  const original = readFileSync(join(project, fixture));
  const first = await heading('Check the tide board');
  const child = await heading('Record the reading');
  const second = await heading('Issue access permit');
  const line = paperLine(first);
  const grip = toggle(first);
  const baseline = (await status()).cursor;
  const glyph = await clickGlyph(line, 3);
  const caret = await cursor();
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...glyph });
  await until(() => evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(grip)})).opacity === '1'`),
    'only the real heading exposes its paper disclosure when hovered');
  const top = () => evaluate(`document.querySelector(${JSON.stringify(line)}).getBoundingClientRect().top
    - document.querySelector('.document-body').getBoundingClientRect().top`);
  const before = await top();
  await mouseClick(grip);
  await observe(grip + '[aria-expanded="false"][data-word-fold-count]');
  assert.equal(await shown(paperLine(child)), false);
  assert.equal(await shown(toggle(second)), true);
  assert.deepEqual(await cursor(), caret);
  assert.ok(Math.abs(await top() - before) < 2);
  await shot('docx-paper-heading-folded');
  await mouseClick(grip);
  await observe(paperLine(child));
  await observe(grip + '[aria-expanded="true"]');
  assert.deepEqual(await cursor(), caret);
  assert.ok(Math.abs(await top() - before) < 2);
  await shot('docx-paper-heading-unfolded');
  await mouseClick(grip);
  await observe(grip + '[aria-expanded="false"]');
  await mouseClick('button.document-mode[aria-label="退出编辑"], button.document-mode[aria-label="只读"]');
  const printControl = '.document-reading-controls button[aria-label="打印预览"]';
  await observe(printControl);
  await mouseClick(printControl);
  const preview = '.word-print-preview[open]';
  await observe(preview + ' .word-print-paper');
  const printed = await until(() => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(preview)});
    return node?.textContent.includes('Record the reading') && node.querySelectorAll('.word-print-paper').length;
  })()`), 'print preview includes the folded original document content');
  assert.equal(await shown(preview + ' [data-word-paper-heading-toggle]'), false);
  assert.equal((await status()).cursor, baseline);
  assert.deepEqual(readFileSync(join(project, fixture)), original);
  await shot('docx-paper-heading-print-complete');
  record('paper-heading-fold', undefined, { fixture, first, child, second, before, caret, printed });
  passed('DOCX-037-heading-fold-with-caret-scroll-and-original-print');
}

export async function checkDocxPaperHeadingTree(context) {
  const [fixture] = paperHeadingTreeFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until,
    host, activeDocument } = context;
  const { scenario, clickGlyph, press, status, history: visit, observe, record } = driver(context);
  await resize(1580, 940);
  await scenario(fixture);
  const word = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
  const entries = () => evaluate(`[...document.querySelectorAll('.word-heading-tree [data-word-heading]')]
    .map(heading => heading.dataset.wordHeading)`);
  const initial = (await word()).outline;
  const first = initial.find(heading => heading.text === 'Check the tide board');
  const nested = initial.find(heading => heading.text === 'Record the reading');
  const second = initial.find(heading => heading.text === 'Issue access permit');
  assert.ok(first && nested && second);
  const key = heading => '.word-heading-tree [data-word-heading=' + JSON.stringify(heading.paragraphId) + ']';
  const row = heading => '.word-heading-row:has([data-word-heading=' + JSON.stringify(heading.paragraphId) + '])';
  await mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  await mouseClick(action('导航窗格'));
  await observe(key(first));
  const firstParagraph = paper + ' p[data-paragraph=' + JSON.stringify(first.paragraphId) + ']';
  const native = firstParagraph + ' .word-run';
  await observe(native);
  await clickGlyph(firstParagraph, 3, [1, 2]);
  const selected = await evaluate('getSelection().toString()');
  assert.ok(selected.trim());
  await mouseClick(key(first));
  assert.equal(await evaluate('getSelection().toString()'), selected);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(key(first))}).getAttribute('aria-current')`), 'location');
  await press('ArrowLeft', 'ArrowLeft', 37);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(row(nested))}).hidden`), true);
  await press('ArrowRight', 'ArrowRight', 39);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(row(nested))}).hidden`), false);
  await press('ArrowDown', 'ArrowDown', 40);
  assert.equal(await evaluate(`document.activeElement === document.querySelector(${JSON.stringify(key(nested))})`), true);
  await press('ArrowLeft', 'ArrowLeft', 37);
  assert.equal(await evaluate(`document.activeElement === document.querySelector(${JSON.stringify(key(first))})`), true);
  const original = await entries();
  const baseline = (await status()).cursor;
  const close = '.word-heading-move-dialog[open]';
  const drag = async () => {
    const grip = row(second) + ' .word-heading-grip';
    const from = await mousePoint(grip);
    const to = await evaluate(`(() => {
      const rect = document.querySelector(${JSON.stringify(row(first))}).getBoundingClientRect();
      return { x: rect.left + rect.width / 2, y: rect.top + 3 };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...to, button: 'left', buttons: 1 });
    await observe(row(first) + '[data-word-heading-drop="before"]');
    await shot('docx-heading-tree-reorder-target');
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
    await observe(close);
  };
  await drag();
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!document.querySelector(".word-heading-move-dialog")'), 'cancel closes heading reorder confirmation');
  assert.equal((await status()).cursor, baseline);
  assert.deepEqual(await entries(), original);
  await drag();
  await mouseClick(close + ' button[aria-label="确认"]');
  const ordered = await until(async () => {
    const ids = await entries();
    return ids.indexOf(second.paragraphId) < ids.indexOf(first.paragraphId) && ids;
  }, 'the moved heading and its descendants are ordered in the native document');
  assert.equal((await status()).cursor, baseline + 1);
  await visit('撤销');
  await until(async () => JSON.stringify(await entries()) === JSON.stringify(original), 'undo restores the original native heading order');
  await visit('重做');
  await until(async () => JSON.stringify(await entries()) === JSON.stringify(ordered), 'redo restores the new chapter order');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.ok(xml.indexOf('Issue access permit') < xml.indexOf('Notify shift supervisor'));
  assert.ok(xml.indexOf('Notify shift supervisor') < xml.indexOf('Check the tide board'));
  await reopenSavedOffice(fixture, firstParagraph);
  const reopened = (await word()).outline.map(heading => heading.paragraphId);
  assert.deepEqual(reopened, ordered);
  await shot('docx-native-heading-order-reopened');
  record('paper-heading-tree', fixture, { fixture, selected, original, ordered });
  passed('DOCX-011-heading-tree-and-native-chapter-movement');
}

export async function checkDocxPaperMixedChapter(context) {
  const [fixture] = paperTableHandleFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, until, passed,
    host, activeDocument } = context;
  const { scenario, observe, history, status, record } = driver(context);
  const title = 'Readings awaiting signoff', other = 'Inspection context';
  const contents = async () => host.runtime.dispatch('document.preview', { id: await activeDocument() });
  const view = () => mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  const archives = () => unzipSync(readFileSync(join(project, fixture)));
  const sheetTables = word => word.blocks.filter(block => block.type === 'table').map(table => ({
    id: table.id, widths: table.columnWidths, rows: table.rows.map(row => row.cells.map(cell =>
      cell.blocks.map(item => item.text).filter(Boolean).join('\n'))),
  }));
  const order = async () => (await contents()).content.word.blocks.filter(block => block.type === 'table' || block.outlineLevel === 0)
    .map(block => block.type === 'table' ? block.id : block.text);
  await resize(1540, 960);
  await scenario(fixture);
  const before = archives();
  const baseline = (await status()).cursor;
  const original = await order();
  const tableId = original[original.indexOf(title) + 1];
  const tables = sheetTables((await contents()).content.word);
  assert.ok(tables.some(table => table.id === tableId && table.rows.some(row => row.some(text => text.startsWith('Qualified reading row')))));
  await view();
  const nav = action('导航窗格');
  if (await evaluate(`document.querySelector(${JSON.stringify(nav)}).getAttribute('aria-pressed') === 'false'`)) await mouseClick(nav);
  const ids = await evaluate(`[...document.querySelectorAll('.word-heading-tree [data-word-heading]')].map(node => [node.textContent.trim(), node.dataset.wordHeading])`);
  const rows = title => '.word-heading-row:has([data-word-heading=' + JSON.stringify(ids.find(([text]) => text.includes(title))?.[1]) + '])';
  const from = await mousePoint(rows(title) + ' .word-heading-grip');
  const to = await mousePoint(rows(other) + ' [role=treeitem]');
  to.y -= 4;
  await call('Input.dispatchMouseEvent', { type:'mousePressed', ...from, button:'left', buttons:1, clickCount:1 });
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...to, button:'left', buttons:1 });
  await observe(rows(other) + '[data-word-heading-drop="before"]');
  await shot('docx-mixed-chapter-insertion-line');
  await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...to, button:'left', clickCount:1 });
  const dialog = 'dialog.word-heading-move-dialog[open]';
  await observe(dialog);
  await mouseClick(dialog + ' button.primary-button');
  const expected = [title, tableId, ...original.filter(item => item !== title && item !== tableId)];
  const matches = list => until(async () => JSON.stringify(await order()) === JSON.stringify(list), 'the native chapter and its table keep the correct order');
  await matches(expected);
  assert.equal((await status()).cursor, baseline + 1);
  assert.deepEqual(sheetTables((await contents()).content.word), tables);
  await history('撤销');
  await matches(original);
  await history('重做');
  await matches(expected);
  await saveDocument();
  const written = archives();
  assert.deepEqual(written['word/styles.xml'], before['word/styles.xml']);
  assert.deepEqual(written['word/_rels/document.xml.rels'], before['word/_rels/document.xml.rels']);
  const xml = strFromU8(written['word/document.xml']);
  assert.ok(xml.indexOf(title) < xml.indexOf('Qualified reading row') && xml.indexOf('Qualified reading row') < xml.indexOf(other));
  await reopenSavedOffice(fixture, '.office-page');
  await matches(expected);
  assert.deepEqual(sheetTables((await contents()).content.word), tables);
  await shot('docx-mixed-chapter-and-table-reopened');
  record('paper-mixed-chapter', fixture, { fixture, original, expected, tableId, tables });
  passed('DOCX-011-native-heading-move-including-its-original-table');
}

export async function checkDocxPaperKeyboardAccess(context) {
  const { call, evaluate, mouseClick, resize, shot, passed, until, project, toggleMax } = context;
  const { scenario, clickGlyph, cursor, press, status, observe, record } = driver(context);
  const line = paragraph('03');
  const before = readFileSync(join(project, source));
  await resize(1470, 920);
  await scenario(source);
  await clickGlyph(line, 11);
  const original = await cursor();
  const initial = await status();
  await mouseClick(ribbon + ' .office-file-menu');
  await mouseClick('[role=menuitem][aria-label="文档属性"]');
  await observe('.office-properties:not([hidden])');
  await clickGlyph(line, 11);
  const accessible = async (selector) => {
    const expression = selector ? 'document.querySelector(' + JSON.stringify(selector) + ')' : 'document.activeElement';
    const { result } = await call('Runtime.evaluate', { expression });
    const response = await call('Accessibility.getPartialAXTree', { objectId: result.objectId, fetchRelatives: false });
    const node = response.nodes[0];
    return { role: node.role?.value, name: node.name?.value,
      states: Object.fromEntries((node.properties ?? []).map(property => [property.name, property.value?.value])) };
  };
  const routes = [];
  const move = async (scope, backwards = false) => {
    await press('F6', 'F6', 117, backwards ? 8 : 0);
    const found = await until(() => evaluate(`(() => {
      const node = document.activeElement;
      const css = getComputedStyle(node);
      return node.closest(${JSON.stringify(scope)}) && {
        focus: node.matches(':focus-visible'), outline: css.outlineStyle, color: css.outlineColor,
        motion: matchMedia('(prefers-reduced-motion: reduce)').matches, contrast: matchMedia('(forced-colors: active)').matches,
      };
    })()`), 'the keyboard moves focus to ' + scope);
    routes.push({ scope, backwards, ...found, accessible: await accessible() });
    return found;
  };
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'forced-colors', value: 'active' },
    { name: 'prefers-reduced-motion', value: 'reduce' }] });
  const toolbar = await move('.document-ribbon');
  assert.ok(toolbar.focus && toolbar.motion && toolbar.contrast && toolbar.outline === 'solid');
  const panel = await move('.office-properties');
  assert.ok(panel.focus && panel.outline === 'solid');
  await move('.document-ribbon', true);
  await move('.office-properties');
  await move('.document-body[data-word-paper-editor]');
  assert.deepEqual(await cursor(), original);
  await shot('docx-f6-focus-return-system-contrast-and-reduced-motion');
  await call('Emulation.setEmulatedMedia', { features: [] });
  await clickGlyph(line, 1);
  await press('Home', 'Home', 36);
  await press('End', 'End', 35, 8);
  const bold = action('加粗');
  await observe(bold + '[aria-pressed="mixed"]');
  const mixed = await accessible(bold);
  assert.equal(mixed.name, '加粗');
  assert.ok(['button', 'toggleButton'].includes(mixed.role));
  assert.equal(mixed.states.pressed, 'mixed');
  const font = ribbon + ' input[aria-label="字体"]';
  const closed = await accessible(font);
  await mouseClick(font);
  await observe('.word-font-combo-menu input[role=combobox]');
  const opened = await accessible('.word-font-combo-menu input[role=combobox]');
  assert.ok(opened.states.focused && opened.states.expanded && closed.states.expanded === false);
  assert.equal(opened.name, '筛选字体');
  await press('Escape', 'Escape', 27);
  await mouseClick('.office-properties:not([hidden]) .word-properties-fold');
  const folded = await accessible('.office-properties:not([hidden]) .word-properties-fold');
  assert.equal(folded.name, '展开属性窗格');
  assert.equal(folded.states.expanded, false);
  await mouseClick('button.document-mode[aria-label="只读"]');
  const print = '.document-reading-controls:not([hidden]) button[aria-label="打印预览"]';
  await observe('button.document-mode[aria-label="编辑"]');
  await observe(print);
  await evaluate(`document.querySelector(${JSON.stringify(print)}).focus({ preventScroll: true })`);
  await until(() => evaluate(`document.activeElement === document.querySelector(${JSON.stringify(print)})`),
    'the print preview trigger has native focus');
  await press(' ', 'Space', 32);
  await observe('.word-print-preview[open]');
  await press('Escape', 'Escape', 27);
  await until(() => evaluate(`!document.querySelector('.word-print-preview[open]')
    && document.activeElement === document.querySelector(${JSON.stringify(print)})`),
  'closing the print dialog restores focus to the labeled trigger');
  assert.equal((await status()).cursor, initial.cursor);
  assert.deepEqual(readFileSync(join(project, source)), before);
  const modal = await accessible();
  await toggleMax(false);
  const [, fixture] = paperKeyboardFixtures;
  await scenario(fixture);
  const picture = paper + ' [data-word-picture="2"][role=group]';
  await observe(picture);
  await evaluate(`document.querySelector(${JSON.stringify(picture)}).focus()`);
  const object = await accessible();
  assert.equal(object.role, 'group');
  assert.ok(object.states.focused && object.name.length > 0);
  await press('Enter', 'Enter', 13);
  const layoutControl = picture + ' button[aria-label="布局选项"]';
  await until(() => evaluate(`document.querySelector(${JSON.stringify(layoutControl)})?.getBoundingClientRect().height > 0`),
    'keyboard focus exposes the named object controls');
  await shot('docx-focusable-named-floating-object');
  record('paper-keyboard-access', undefined, { fixture: source, routes, original, modal, mixed, closed, opened, folded, object, objectFixture: fixture });
  passed('DOCX-UI-040-keyboard-focus-surfaces-forced-colors-reduced-motion-and-modal-return');
}

export async function checkDocxPaperShortcuts(context) {
  const { call, evaluate, mouseClick, resize, shot, reopenSavedOffice, project, passed, until, toggleMax, host, activeDocument, ui, desktopPid } = context;
  const { scenario, observe, clickGlyph, press: dispatchKey, typing, cursor, status, record } = driver(context);
  const emulated = process.env.MOKREW_DOCX_KEYS === 'win32';
  const nativeMac = process.env.MOKREW_DOCX_MACOS_KEYS === '1';
  if (nativeMac) {
    assert.equal(process.platform, 'darwin');
    assert.equal(process.env.MOKREW_TEST_DESKTOP_VISIBLE, '1');
    assert.ok(!emulated && Number.isInteger(desktopPid));
  }
  const systemEvents = script => promisify(execFile)('/usr/bin/osascript', ['-e',
    'tell application "System Events"\n' + script + '\nend tell'], { timeout: 8000 });
  const systemKey = (code, modifiers) => systemEvents(
    'set recipient to first application process whose unix id is ' + desktopPid + '\n'
    + 'if frontmost of recipient is false then\nset frontmost of recipient to true\ndelay 0.15\nend if\n'
    + 'if frontmost of recipient is false then error "The isolated DOCX window could not regain keyboard focus"\n'
    + 'key code ' + code + (modifiers.length ? ' using {' + modifiers.join(', ') + '}' : ''));
  const scanCodes = { Tab: 48, Enter: 36, Escape: 53, ArrowDown: 125, ArrowLeft: 123, Delete: 117 };
  const press = (key, code, virtual, modifiers = 0) => nativeMac
    ? systemKey(scanCodes[key], modifiers & 8 ? ['shift down'] : [])
    : dispatchKey(key, code, virtual, modifiers);
  if (emulated) await evaluate('Object.defineProperty(navigator, "platform", { value: "Win32", configurable: true })');
  const platform = await evaluate('navigator.platform');
  const mac = platform.startsWith('Mac');
  const modifier = mac ? 4 : 2;
  const letterScanCodes = { a: 0, b: 11, c: 8, i: 34, u: 32, z: 6, v: 9, s: 1 };
  const key = async (letter, shift = false, commands) => {
    if (nativeMac) {
      await systemKey(letterScanCodes[letter], shift ? ['command down', 'shift down'] : ['command down']);
      return;
    }
    const code = 'Key' + letter.toUpperCase();
    const options = { key: shift ? letter.toUpperCase() : letter, code, windowsVirtualKeyCode: code.charCodeAt(3),
      modifiers: modifier | (shift ? 8 : 0) };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...options, commands });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...options });
  };
  const first = paragraph('02'), second = paragraph('03');
  const font = ribbon + ' input[aria-label="字体"]';
  const search = '.word-font-combo-menu input[aria-label="筛选字体"]';
  const format = () => evaluate(`(() => {
    const run = Array.from(document.querySelector(${JSON.stringify(first)}).querySelectorAll('.word-run'))
      .find(node => node.textContent === 'bravo');
    if (!run) return {};
    const style = getComputedStyle(run);
    return { bold: style.fontWeight === '700', italic: style.fontStyle === 'italic',
      underline: style.textDecorationLine.includes('underline') };
  })()`);
  const remains = () => until(() => evaluate('getSelection().toString() === "bravo"'), 'the shortcut keeps the original paper word selected');
  const fontSelection = () => evaluate(`(() => {
    const field = document.querySelector(${JSON.stringify(search)});
    return { active: field === document.activeElement, value: field?.value, start: field?.selectionStart, end: field?.selectionEnd,
      focus: document.activeElement?.getAttribute('aria-label') };
  })()`);
  await resize(1530, 930);
  await scenario(source);
  if (nativeMac) {
    await systemEvents('set frontmost of (first application process whose unix id is ' + desktopPid + ') to true');
    await until(() => evaluate('document.hasFocus()'), 'the isolated native window is focused');
    await evaluate(`window.wordSystemKeyEvents = [];
      window.addEventListener('keydown', event => wordSystemKeyEvents.push({
        code: event.code, value: event.key, meta: event.metaKey, shift: event.shiftKey, trusted: event.isTrusted,
        focus: event.target.getAttribute('aria-label'),
      }), {capture: true}); true`);
  }
  await clickGlyph(first, 8, [1, 2]);
  await remains();
  const baseline = (await status()).cursor;
  await mouseClick(font);
  await observe(search);
  await typing('Georgia');
  await until(async () => (await fontSelection()).value === 'Georgia' && (await fontSelection()).active, 'the font search receives text focus');
  await key('a', false, ['selectAll']);
  await until(async () => {
    const field = await fontSelection();
    return field.active && field.start === 0 && field.end === field.value.length;
  }, 'Select All is handled by the font search that owns the focus').catch(async error => {
    console.error({ field: await fontSelection(), nativeMac, keys: await evaluate('window.wordSystemKeyEvents ?? []') });
    await shot('docx-system-shortcut-font-search-diagnostic');
    throw error;
  });
  await press('Escape', 'Escape', 27);
  await remains();
  assert.equal((await status()).cursor, baseline);
  const steps = [];
  for (const [index, [letter, appearance]] of [['b', 'bold'], ['i', 'italic'], ['u', 'underline']].entries()) {
    await key(letter);
    await until(async () => (await format())[appearance] && (await status()).cursor === baseline + index + 1,
      'one platform format shortcut changes only the selected native run');
    await remains();
    steps.push(await format());
  }
  await key('z');
  await until(async () => !(await format()).underline && (await status()).cursor === baseline + 2, 'platform undo reverses one Word edit');
  await key(mac ? 'z' : 'y', mac);
  await until(async () => (await format()).underline && (await status()).cursor === baseline + 3, 'platform redo restores the native underline');
  await remains();
  await evaluate('navigator.clipboard.writeText("Mokrew shortcut clipboard origin")');
  await key('c', false, ['copy']);
  await until(() => evaluate('navigator.clipboard.readText().then(value => value === "bravo")'), 'the native clipboard receives the paper word');
  const start = (await evaluate(`document.querySelector(${JSON.stringify(second)}).textContent`));
  const expected = start.slice(0, 11) + 'bravo' + start.slice(11);
  await clickGlyph(second, 11);
  await key('v', false, ['paste']);
  await until(() => evaluate(`document.querySelector(${JSON.stringify(second)}).textContent === ${JSON.stringify(expected)}`),
    'one platform paste inserts the clipboard text at the paper caret');
  assert.equal((await status()).cursor, baseline + 4);
  await key('s');
  await until(async () => !(await status()).dirty, 'the platform Save shortcut writes the current DOCX');
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(xml, /<w:b\s*\/>[\s\S]*?<w:i\s*\/>[\s\S]*?<w:u\b[^>]*w:val="single"[^>]*>[\s\S]*?<w:t[^>]*>bravo<\/w:t>/u);
  await reopenSavedOffice(source, first);
  assert.deepEqual(await format(), { bold: true, italic: true, underline: true });
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(second)}).textContent`), expected);
  await shot('docx-platform-shortcuts-reopened');
  await toggleMax(false);
  await scenario(tableIme);
  const cells = paper + ' table[data-word-table] tr:first-of-type > :is(td, th)';
  const cell = index => cells + ':nth-child(' + index + ') p[data-paragraph]';
  const ids = await evaluate(`[1, 2].map(index => document.querySelector(${JSON.stringify(cells)}
    + ':nth-child(' + index + ') p[data-paragraph]').dataset.paragraph)`);
  await clickGlyph(cell(1), 1);
  assert.equal((await cursor()).id, ids[0]);
  await press('Tab', 'Tab', 9);
  await until(async () => (await cursor())?.id === ids[1], 'Tab moves to the next original cell');
  await press('Tab', 'Tab', 9, 8);
  await until(async () => (await cursor())?.id === ids[0], 'Shift Tab returns to the previous original cell');
  await shot('docx-platform-shortcuts-table-tab');
  record('paper-shortcuts', source, { platform, emulated, nativeMac, steps, ids, expected, baseline,
    systemKeyEvents: nativeMac ? await evaluate('window.wordSystemKeyEvents') : undefined });
  const tableId = await evaluate(`[...document.querySelectorAll('table[data-word-table]')]
    .find(table => table.textContent.includes('Primary seal check'))?.dataset.wordTable`);
  assert.ok(tableId);
  const table = paper + ' table[data-word-table=' + JSON.stringify(tableId) + ']';
  const preview = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() }))
    .content.word.blocks.find(block => block.id === tableId);
  const beforeTable = await preview();
  const row = beforeTable.rows[1];
  const firstParagraph = cell => cell.blocks.find(block => block.type === 'paragraph').id;
  const archive = () => unzipSync(readFileSync(join(project, tableIme)));
  const originalArchive = archive();
  const rowIds = row.cells.map(cell => cell.id);
  const selectedCells = () => evaluate(`[...new Set([...document.querySelectorAll(${JSON.stringify(table + ' [data-word-cell-selected]')})]
    .map(cell => cell.dataset.wordCell))]`);
  const rowBand = '.word-table-handles:not([hidden]) .word-table-row-band:not([hidden])';
  const toolbar = '.word-table-selection-toolbar';
  const selectRow = async () => {
    await clickGlyph(table + ' tr[data-word-row="' + row.id + '"] td p', 3);
    const point = await evaluate(`(() => {
      const box = ${ui(table + ' tr[data-word-row="' + row.id + '"] td')}.getBoundingClientRect();
      return { x: box.left + 32, y: box.top + box.height / 2 };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
    const band = await until(() => evaluate(`(() => {
      const node = ${ui(rowBand)};
      if (!node) return;
      const rect = node.getBoundingClientRect();
      const x = rect.left + rect.width / 2, y = ${point.y};
      if (node.contains(document.elementFromPoint(x, y))) return { x, y };
    })()`), 'the row selection band is clickable beside the target row');
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...band, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...band, button: 'left', clickCount: 1 });
    assert.deepEqual(await selectedCells(), rowIds);
  };
  const caretIn = async cell => {
    const position = await until(async () => {
      const value = await cursor();
      return value?.id === firstParagraph(cell) && value.offset === 0 && value;
    }, 'the shortcut restores the caret to the intended logical table cell');
    assert.deepEqual(await selectedCells(), []);
    return position;
  };
  await selectRow();
  await press('ArrowDown', 'ArrowDown', 40, 8);
  const extended = [...rowIds, ...beforeTable.rows[2].cells.map(cell => cell.id)];
  await until(async () => (await selectedCells()).join(',') === extended.join(','), 'Shift Down extends the existing row selection');
  await press('Enter', 'Enter', 13);
  const entered = await caretIn(row.cells[0]);
  await selectRow();
  await press('ArrowLeft', 'ArrowLeft', 37);
  const arrow = await caretIn(row.cells.at(-2));
  await selectRow();
  await press('Tab', 'Tab', 9);
  const nextRow = await caretIn(beforeTable.rows[2].cells[0]);
  await selectRow();
  await press('Tab', 'Tab', 9, 8);
  const previousRow = await caretIn(beforeTable.rows[0].cells.at(-1));
  await selectRow();
  await observe(toolbar);
  await press('Escape', 'Escape', 27);
  await until(() => evaluate('!' + ui(toolbar)), 'Escape closes the table toolbar before clearing the selected cells');
  assert.deepEqual(await selectedCells(), rowIds);
  await press('Escape', 'Escape', 27);
  await caretIn(row.cells[0]);
  await selectRow();
  const tableCursor = (await status()).cursor;
  await press('Delete', 'Delete', 46);
  const cleared = await until(async () => {
    const current = await preview();
    return current.rows[1].cells.every(cell => cell.blocks.every(block => !block.text)) && current;
  }, 'Delete clears the editable text in the selected logical cells');
  assert.equal((await status()).cursor, tableCursor + 1);
  assert.deepEqual(await selectedCells(), rowIds);
  const structure = value => ({
    columns: value.columnWidths, rows: value.rows.map(row => ({
      id: row.id, height: row.height, heightRule: row.heightRule, repeatHeader: row.repeatHeader,
      cells: row.cells.map(({ id, colSpan, verticalMerge, shading, borders, margins, blocks }) => ({
        id, colSpan, verticalMerge, shading, borders, margins,
        paragraphs: blocks.map(({ id, type, styleId, paragraphFormat }) => ({ id, type, styleId, paragraphFormat })),
      })),
    })),
  });
  assert.deepEqual(structure(cleared), structure(beforeTable));
  for (const [index, other] of beforeTable.rows.entries()) {
    if (index !== 1) assert.deepEqual(cleared.rows[index], other);
  }
  const texts = value => value.rows.map(row => row.cells.map(cell => cell.blocks.map(block => block.text)));
  const originalTexts = texts(beforeTable), clearedTexts = texts(cleared);
  await shot('docx-whole-cell-delete-keeps-native-grid');
  await key('z');
  await until(async () => JSON.stringify(texts(await preview())) === JSON.stringify(originalTexts)
    && (await status()).cursor === tableCursor, 'undo restores all selected cell texts in one step');
  await key(mac ? 'z' : 'y', mac);
  await until(async () => JSON.stringify(texts(await preview())) === JSON.stringify(clearedTexts)
    && (await status()).cursor === tableCursor + 1, 'redo clears the same row in one step');
  await key('s');
  await until(async () => !(await status()).dirty, 'save writes the cleared selected row');
  const saved = archive();
  for (const part of ['word/styles.xml', 'word/_rels/document.xml.rels']) assert.deepEqual(saved[part], originalArchive[part]);
  const tableXml = strFromU8(saved['word/document.xml']);
  assert.doesNotMatch(tableXml, /<w:t\b[^>]*>Primary seal check<\/w:t>/u);
  assert.match(tableXml, /<w:t\b[^>]*>Deferred valve check<\/w:t>/u);
  await reopenSavedOffice(tableIme, table);
  const reopened = await preview();
  assert.deepEqual(structure(reopened), structure(beforeTable));
  assert.deepEqual(texts(reopened), clearedTexts);
  await shot('docx-whole-cell-delete-native-reopened');
  record('paper-cell-shortcuts', tableIme, { platform, emulated, nativeMac, tableId, rowIds, entered, arrow, nextRow, previousRow,
    tableCursor, originalTexts, clearedTexts, structure: structure(reopened) });
  passed('DOCX-UI-026-platform-scope-format-clipboard-history-save-and-table-tab');
  passed('DOCX-UI-026-whole-cell-arrow-extend-tab-escape-and-clear-native-roundtrip');
}

export async function checkDocxPaperTripleBounds(context) {
  const [plain, linked, pictureFile] = paperTripleFixtures;
  const { call, evaluate, resize, shot, project, passed, until, toggleMax } = context;
  const { scenario, clickGlyph, status, record } = driver(context);
  const capture = () => evaluate(`(() => {
    const selected = getSelection();
    const range = selected.getRangeAt(0);
    const start = range.startContainer;
    const owner = (start instanceof Element ? start : start.parentElement)?.closest('p[data-paragraph]');
    return { selected: selected.toString(), paragraph: owner?.textContent,
      atoms: [...owner?.querySelectorAll('a,[data-word-picture]') ?? []].filter(node => range.intersectsNode(node)).length };
  })()`);
  const at = async expression => evaluate(`(() => {
    const node = ${expression};
    node.parentElement.scrollIntoView({ block: 'center', inline: 'nearest' });
    const rect = node.getBoundingClientRect();
    return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
  })()`);
  const triple = async point => {
    for (const clickCount of [1, 2, 3]) {
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount });
    }
    return until(async () => {
      const current = await capture();
      return current.selected.trim() && current.selected.trimEnd() === current.paragraph?.trimEnd() && current;
    }, 'a third click selects the complete source paragraph at this inline position');
  };
  await resize(1500, 930);
  await scenario(plain);
  await clickGlyph(paragraph('02'), 'Alpha bravo charlie delt'.length, [1, 2, 3]);
  const end = await capture();
  assert.equal(end.selected, 'Alpha bravo charlie delta');
  await toggleMax(false);
  await scenario(linked);
  const linkedBytes = readFileSync(join(project, linked));
  const link = 'a[data-word-direct-link="#CalibrationProcedure"]';
  const inside = await triple(await at(`document.querySelector(${JSON.stringify(link)})`));
  assert.ok(inside.atoms >= 1);
  assert.deepEqual(readFileSync(join(project, linked)), linkedBytes);
  await shot('docx-triple-click-through-hyperlink');
  await toggleMax(false);
  await scenario(pictureFile);
  const before = await status();
  const pictureBytes = readFileSync(join(project, pictureFile));
  const adjacent = await triple(await at(`[...document.querySelector('.document-body p [data-word-picture]').closest('p')
    .querySelectorAll('.word-run')].find(span => span.textContent.trim())`));
  assert.ok(adjacent.atoms >= 1);
  assert.equal((await status()).cursor, before.cursor);
  assert.deepEqual(readFileSync(join(project, pictureFile)), pictureBytes);
  await shot('docx-triple-click-next-to-inline-picture');
  record('paper-triple-bounds', undefined, { end, inside, adjacent, fixtures: paperTripleFixtures });
  passed('DOCX-021-paragraph-end-link-and-inline-object-click-counts');
}

export async function checkDocxPaperSelection(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, cursor, status, record } = driver(context);
  const line = paragraph('02');
  const selection = () => evaluate(`(() => {
    const s = getSelection();
    return { text: s.toString(), direction: s.direction, anchor: s.anchorOffset, focus: s.focusOffset };
  })()`);
  const format = '.word-selection-toolbar';
  const bold = format + ' button[aria-label="加粗"]';
  await resize(1520, 960);
  await scenario(source);
  await clickGlyph(line, 12);
  const fixed = await cursor();
  assert.equal(fixed.offset, 12);
  await press('ArrowLeft', 'ArrowLeft', 37, 8);
  await press('ArrowLeft', 'ArrowLeft', 37, 8);
  assert.deepEqual(await selection(), { text: 'o ', direction: 'backward', anchor: 12, focus: 10 });
  await press('ArrowRight', 'ArrowRight', 39, 8);
  await press('ArrowRight', 'ArrowRight', 39, 8);
  assert.equal((await cursor()).offset, fixed.offset);
  const landmark = await clickGlyph(line, 8, [1, 2]);
  const word = await until(async () => {
    const active = await selection();
    return active.text === 'bravo' && active;
  }, 'double-click selects one word on the paper');
  await observe(bold);
  const contextClick = async point => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'right', buttons: 2, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'right', clickCount: 1 });
  };
  await contextClick(landmark);
  const copy = '[role=menuitem][aria-label="复制"]';
  await observe(copy);
  assert.equal((await selection()).text, word.text);
  const menu = await evaluate(`(() => {
    const b = document.querySelector(${JSON.stringify(copy)}).closest('[role=menu]').getBoundingClientRect();
    return { left: b.left, top: b.top };
  })()`);
  assert.ok(Math.abs(menu.left - landmark.x) < 15 && Math.abs(menu.top - landmark.y) < 20);
  await press('Escape', 'Escape', 27);
  assert.equal((await selection()).text, word.text);
  await resize(1520, 720);
  const nearBottom = await evaluate(`[...document.querySelectorAll('.office-page[data-document-page="2"] p[data-word-paper-text]')]
    .find(p => p.textContent.length > 22 && !p.closest('.word-page-story'))?.dataset.paragraph`);
  assert.ok(nearBottom);
  await clickGlyph(paper + '[data-document-page="2"] p[data-paragraph=' + JSON.stringify(nearBottom) + ']', 10, [1, 2]);
  const edgeSelection = (await selection()).text;
  assert.ok(edgeSelection);
  await evaluate(`(() => {
    const root = document.querySelector('.document-body[data-word-paper-editor]');
    const range = getSelection().getRangeAt(0).getBoundingClientRect();
    root.scrollTop += range.bottom - (root.getBoundingClientRect().bottom - 12);
  })()`);
  const edge = await evaluate(`(() => {
    const rect = getSelection().getRangeAt(0).getBoundingClientRect();
    return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
  })()`);
  await contextClick(edge);
  await observe(copy);
  await evaluate(`Promise.allSettled(document.querySelector(${JSON.stringify(copy)}).closest('[role=menu]').getAnimations().map(animation => animation.finished))`);
  const flipped = await evaluate(`(() => {
    const bounds = document.querySelector(${JSON.stringify(copy)}).closest('[role=menu]').getBoundingClientRect();
    return { top: bounds.top, bottom: bounds.bottom, left: bounds.left, right: bounds.right, height: innerHeight };
  })()`);
  await shot('docx-context-menu-at-lower-edge');
  assert.ok(flipped.top < edge.y && flipped.bottom <= flipped.height - 5, JSON.stringify({ edge, flipped }));
  assert.equal((await selection()).text, edgeSelection);
  await press('Escape', 'Escape', 27);
  await resize(1520, 960);
  await evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
  await evaluate(`(() => {
    window.paperClickTrace?.abort();
    const trace = window.paperClickTrace = new AbortController();
    window.paperClickCounts = [];
    for (const type of ['pointerdown', 'mousedown', 'pointerup', 'click']) document.addEventListener(type, event => {
      window.paperClickCounts.push([type, event.detail, event.target.closest('[data-paragraph]')?.dataset.paragraph,
        getSelection().toString().slice(0, 60)]);
    }, { signal: trace.signal, capture: true });
  })()`);
  await clickGlyph(line, 8, [1, 2, 3]);
  const triple = await until(async () => {
    const active = await selection();
    return active.text.trimEnd() === 'Alpha bravo charlie delta' && active;
  }, 'the physical third click selects the entire original paragraph').catch(async error => {
    console.error(await evaluate('window.paperClickCounts'));
    throw error;
  });
  const multiline = paragraph('12');
  const allLines = await evaluate(`document.querySelector(${JSON.stringify(multiline)}).textContent`);
  await clickGlyph(multiline, 23, [1, 2, 3]);
  await until(async () => (await selection()).text === allLines, 'three clicks include the complete multiline paragraph');
  const counts = await evaluate('window.paperClickTrace.abort(); window.paperClickCounts');
  assert.equal(triple.text.trimEnd(), 'Alpha bravo charlie delta');
  const origin = await clickGlyph(line, 8);
  const dragTarget = await evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(paragraph('03'))}).querySelector('.word-run');
    const p = node.getBoundingClientRect();
    return { x: p.left + 18, y: p.top + p.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...origin, button: 'left', buttons: 1, clickCount: 2 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...origin, button: 'left', clickCount: 2 });
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...origin, button: 'left', buttons: 1, clickCount: 3 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...dragTarget, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...dragTarget, button: 'left', clickCount: 3 });
  const dragged = await until(async () => {
    const value = await selection();
    return /^Alpha bravo charlie delta\s+Break here: keep the bold witness$/u.test(value.text.trimEnd()) && value;
  }, 'the third click and drag extends to the whole next paragraph');
  await shot('docx-third-click-drag-paragraph');
  await clickGlyph(line, 8, [1, 2]);
  await observe(bold);
  await evaluate(`Promise.allSettled(document.querySelector(${JSON.stringify(format)}).getAnimations().map(animation => animation.finished))`);
  const mini = await until(() => mousePoint(bold).catch(() => undefined), 'the floating toolbar is within the desktop viewport');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...mini });
  assert.equal((await selection()).text, word.text);
  const far = await evaluate(`(() => {
    const root = document.querySelector('.document-body[data-word-paper-editor]').getBoundingClientRect();
    return { x: root.left + 12, y: root.bottom - 20 };
  })()`);
  await evaluate(`(() => {
    window.miniMoveTrace?.abort();
    const trace = window.miniMoveTrace = new AbortController();
    window.miniMoves = [];
    window.addEventListener('pointermove', event => window.miniMoves.push({
      at: event.timeStamp, x: event.clientX, y: event.clientY, pointer: event.pointerType,
      box: document.querySelector('.word-selection-toolbar')?.getBoundingClientRect().toJSON(),
      target: event.target instanceof Element ? event.target.outerHTML.slice(0, 170) : '',
    }), { capture: true, signal: trace.signal });
  })()`);
  const returnToToolbar = await mousePoint(bold);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...far });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...returnToToolbar });
  const hoveredMini = await until(() => evaluate('document.querySelector(".word-selection-toolbar")?.matches(":hover")'),
    'the return pointer is received by the floating toolbar').catch(async error => {
    console.error('Mini toolbar pointer trace', far, returnToToolbar, await evaluate('window.miniMoves'));
    throw error;
  });
  await evaluate('new Promise(resolve => setTimeout(resolve, 800))');
  await observe(bold).catch(async error => {
    console.error('Mini toolbar closed during hover', hoveredMini, await evaluate('window.miniMoves'));
    throw error;
  });
  await evaluate('window.miniMoveTrace.abort()');
  const departure = await evaluate('performance.now()');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...far });
  await until(() => evaluate('!document.querySelector(".word-selection-toolbar")'), 'the floating toolbar closes shortly after the pointer stays away');
  const delay = await evaluate('performance.now()') - departure;
  assert.ok(delay >= 675);
  await shot('docx-mini-toolbar-fade-finished');
  assert.equal((await selection()).text, word.text);
  const zoom = '.word-zoom-controls input[data-zoom]';
  await mouseClick(zoom);
  const modifiers = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
    modifiers, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
  await call('Input.insertText', { text: '150' });
  await press('Enter', 'Enter', 13);
  await until(() => evaluate(`document.querySelector(${JSON.stringify(zoom)}).value === '150%'`),
    'the authored short pages are tall enough to scroll the selected word completely out of view');
  await clickGlyph(line, 8, [1, 2]);
  await observe(bold);
  const scrollPoint = await evaluate(`(() => {
    const box = document.querySelector('.document-body[data-word-paper-editor]').getBoundingClientRect();
    return { x: ${landmark.x}, y: box.bottom - 30 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...scrollPoint, deltaX: 0, deltaY: 1550 });
  await until(() => evaluate(`(() => {
    const bounds = document.querySelector('.document-body[data-word-paper-editor]').getBoundingClientRect();
    const selection = getSelection();
    return selection?.rangeCount && selection.getRangeAt(0).getBoundingClientRect().bottom < bounds.top;
  })()`), 'a real wheel gesture scrolls the selected glyphs above the paper viewport').catch(async error => {
    console.error(await evaluate(`(() => {
      const root = document.querySelector('.document-body[data-word-paper-editor]');
      const selection = getSelection();
      return { scroll: root.scrollTop, height: root.clientHeight, full: root.scrollHeight, viewport: root.getBoundingClientRect().toJSON(),
        box: selection?.rangeCount && selection.getRangeAt(0).getBoundingClientRect().toJSON(), selected: selection?.toString() };
    })()`));
    throw error;
  });
  await until(() => evaluate('!document.querySelector(".word-selection-toolbar")'), 'moving the selection outside the paper viewport removes its toolbar');
  assert.equal((await selection()).text, word.text);
  await clickGlyph(line, 8, [1, 2]);
  await observe(bold);
  await shot('docx-text-selection-toolbar');
  const initial = (await status()).cursor;
  await mouseClick(bold);
  const renderedBold = () => evaluate(`Array.from(document.querySelector(${JSON.stringify(line)}).querySelectorAll('.word-run'))
    .some(run => run.textContent === 'bravo' && getComputedStyle(run).fontWeight === '700')`);
  await until(renderedBold, 'applying formatting from the floating toolbar updates the selected range');
  assert.equal((await selection()).text, word.text);
  assert.equal((await status()).cursor, initial + 1);
  await mouseClick(action('撤销'));
  await until(async () => !(await renderedBold()), 'undo restores the initial format');
  await mouseClick(action('重做'));
  await until(renderedBold, 'redo restores the newly applied word format');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  const native = xml.match(/<w:p\b[^>]*w14:paraId="00004602"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
  assert.match(native, /<w:rPr><w:b\/><w:bCs\/><\/w:rPr><w:t>bravo<\/w:t>/u);
  await reopenSavedOffice(source, line);
  assert.ok(await renderedBold());
  await shot('docx-text-selection-reopened');
  record('paper-selection', source, { fixture: source, fixed, landmark, word, menu, edge, flipped, triple, allLines, counts,
    origin, dragTarget, dragged, mini, delay, scrollPoint });
  passed('DOCX-UI-006-mouse-and-click-count', 'DOCX-UI-021-context-selection', 'DOCX-UI-022-mini-toolbar',
    'DOCX-019-shift-key-direction', 'DOCX-020-native-double-click-word', 'DOCX-021-native-triple-click-paragraph');
}

export async function checkDocxPaperList(context) {
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, until, passed } = context;
  const { scenario, clickGlyph, press, typing, cursor, status, history, record } = driver(context);
  const [fixture] = paperListFixtures;
  const xml = () => unzipSync(readFileSync(join(project, fixture)));
  const find = prefix => evaluate(`[...document.querySelectorAll(${JSON.stringify(paper + ' p[data-paragraph]')})]
    .find(node => node.textContent.startsWith(${JSON.stringify(prefix)})).dataset.paragraph`);
  const select = id => paper + ' [data-paragraph=' + JSON.stringify(id) + ']';
  const label = id => select(id) + ' .word-list-marker';
  const ruler = '.word-ruler-x:not([hidden]) [data-word-indent="left"]:not([hidden])';
  const style = id => evaluate(`(() => {
    const paragraph = document.querySelector(${JSON.stringify(select(id))});
    const mark = paragraph.querySelector('.word-list-marker');
    return { label: mark.dataset.listMarker, left: paragraph.style.marginLeft,
      content: paragraph.textContent, mark: mark.getBoundingClientRect().left };
  })()`);
  const point = selector => evaluate(`(() => {
    const element = document.querySelector(${JSON.stringify(selector)});
    const bounds = element.getBoundingClientRect();
    return { x: bounds.left + bounds.width / 2, y: bounds.top + bounds.height / 2 };
  })()`);
  const mouse = (type, point, buttons, modifiers = 0) => call('Input.dispatchMouseEvent', { type, ...point, button: 'left', buttons,
    modifiers, ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const exact = (id, level) => until(async () => (await style(id)).left === level, `the list item ${id} is at ${level}`);
  const activate = async id => {
    await evaluate(`document.querySelector(${JSON.stringify(select(id))}).scrollIntoView({ block: 'center', inline: 'nearest' })`);
    await mouseClick(label(id));
    await until(async () => (await cursor())?.id === id, 'clicking the actual marker places the caret at its list item');
    assert.equal((await cursor()).offset, 0);
  };
  await resize(1536, 940);
  await scenario(fixture);
  const archive = xml();
  const verify = await find('Verify the isolation');
  const first = await find('First inspection'), second = await find('Second inspection');
  const initial = (await status()).cursor;
  const geometry = await Promise.all([verify, first, second].map(style));
  assert.deepEqual(geometry.map(row => row.left), ['24pt', '72pt', '72pt']);
  await activate(verify);
  await press('Tab', 'Tab', 9);
  await exact(verify, '48pt');
  assert.equal((await cursor()).offset, 0);
  await press('Tab', 'Tab', 9, 8);
  await exact(verify, '24pt');
  assert.equal((await status()).cursor, initial + 2);
  await mouseClick(action('撤销'));
  await exact(verify, '48pt');
  await mouseClick(action('重做'));
  await exact(verify, '24pt');
  const from = await clickGlyph(select(first), 4);
  const to = await point(select(second) + ' .word-run');
  await mouse('mousePressed', from, 1);
  await mouse('mouseMoved', to, 1);
  await mouse('mouseReleased', to, 0);
  assert.match(await evaluate('getSelection().toString()'), /inspection[\s\S]*Second inspection/u);
  await mouseClick(action('提升列表级别'));
  await exact(first, '48pt');
  await exact(second, '48pt');
  await shot('docx-list-selected-levels');
  await mouseClick(action('撤销'));
  await exact(first, '72pt');
  await exact(second, '72pt');
  await mouseClick(action('重做'));
  await exact(first, '48pt');
  await exact(second, '48pt');
  await activate(verify);
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(ruler)}))`), 'the selected list paragraph has its own ruler indent');
  const origin = await point(ruler), target = { ...origin, x: origin.x + 16 };
  const originalMark = (await style(verify)).mark;
  await mouse('mousePressed', origin, 1);
  await mouse('mouseMoved', target, 1);
  await until(() => evaluate('Boolean(document.querySelector(".word-ruler-guide"))'), 'dragging the ruler displays its formatted distance');
  await shot('docx-list-indent-preview');
  await mouse('mouseReleased', target, 0);
  await exact(verify, '36pt');
  assert.equal(Math.round((await style(verify)).mark - originalMark), 16);
  await mouseClick(action('撤销'));
  await exact(verify, '24pt');
  await mouseClick(action('重做'));
  await exact(verify, '36pt');
  const beforeTyping = await style(verify);
  const offset = 'Verify the isolation'.length;
  await clickGlyph(select(verify), offset);
  assert.equal((await cursor()).offset, offset);
  const added = ' status';
  const amended = beforeTyping.content.slice(0, offset) + added + beforeTyping.content.slice(offset);
  const verifyTyping = async () => {
    const state = await until(async () => {
      const current = await style(verify);
      return current.content === amended && current;
    }, 'typing inside a numbered paragraph leaves the original marker and indent');
    assert.deepEqual({ ...state, content: beforeTyping.content }, beforeTyping);
  };
  await typing(added);
  await verifyTyping();
  await shot('docx-typed-numbered-paragraph');
  await history('撤销');
  await until(async () => (await style(verify)).content === beforeTyping.content, 'undo removes only the new characters');
  await history('重做');
  await verifyTyping();
  const bulletId = await find('The overnight access tag');
  const bullet = label(bulletId) + ' img';
  const originalBullet = (await style(bulletId)).content;
  const bulletGeometry = () => evaluate(`(() => {
    const image = document.querySelector(${JSON.stringify(bullet)});
    if (!image?.naturalWidth) return;
    const box = image.getBoundingClientRect();
    return { width: box.width, height: box.height, intrinsic: [image.naturalWidth, image.naturalHeight] };
  })()`);
  await evaluate(`document.querySelector(${JSON.stringify(bullet)}).scrollIntoView({ block: 'center' })`);
  const image = await until(bulletGeometry, 'the original Native Word picture bullet is visible');
  await mouseClick(bullet);
  assert.deepEqual({ id: (await cursor()).id, offset: (await cursor()).offset }, { id: bulletId, offset: 0 });
  await shot('docx-picture-list-marker-direct-hit');
  await typing('Checked ');
  const bulletText = 'Checked ' + originalBullet;
  await until(async () => (await style(bulletId)).content === bulletText, 'typing begins at the picture-list paragraph start');
  assert.deepEqual(await bulletGeometry(), image);
  await history('撤销');
  await until(async () => (await style(bulletId)).content === originalBullet, 'undo returns the original picture list text');
  await history('重做');
  await until(async () => (await style(bulletId)).content === bulletText, 'redo applies the same picture list text');
  await saveDocument();
  const saved = xml();
  assert.deepEqual(saved['word/numbering.xml'], archive['word/numbering.xml']);
  assert.deepEqual(saved['word/styles.xml'], archive['word/styles.xml']);
  assert.deepEqual(saved['word/_rels/numbering.xml.rels'], archive['word/_rels/numbering.xml.rels']);
  const content = strFromU8(saved['word/document.xml']);
  const native = prefix => (content.match(/<w:p[ >][\s\S]*?<\/w:p>/gu) ?? []).find(block => block.includes(prefix));
  assert.match(native('Verify the isolation'), /<w:ind[^>]*w:(?:left|start)="720"/u);
  assert.match(native('Verify the isolation'), /<w:numPr[ >][\s\S]*?<\/w:numPr>[\s\S]*? status/u);
  assert.match(native('First inspection'), /<w:ilvl w:val="1"/u);
  assert.match(native('Second inspection'), /<w:ilvl w:val="1"/u);
  await reopenSavedOffice(fixture, label(verify));
  await exact(verify, '36pt');
  await exact(first, '48pt');
  await exact(second, '48pt');
  const reopened = await style(verify);
  assert.equal(reopened.content, amended);
  assert.equal(reopened.label, beforeTyping.label);
  assert.equal((await style(bulletId)).content, bulletText);
  const reopenedBullet = await until(bulletGeometry, 'the saved list still displays the original picture bullet');
  assert.deepEqual(reopenedBullet.intrinsic, image.intrinsic);
  assert.ok(Math.abs(reopenedBullet.width - image.width) < 1);
  await shot('docx-list-levels-and-indent-reopened');
  record('paper-list', fixture, { fixture, geometry, beforeTyping, reopened, bullet: { id: bulletId, text: bulletText, image, reopenedBullet },
    changed: await Promise.all([verify, first, second].map(style)) });
  passed('DOCX-036-list-marker-level-and-ruler-roundtrip', 'DOCX-095-typing-keeps-the-native-list-marker');
}

export async function checkDocxPaperParagraphSurface(context) {
  const [fixture] = paperParagraphSurfaceFixtures;
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, until, passed, valueOf } = context;
  const { scenario, observe, clickGlyph, typing, press, cursor, status, record } = driver(context);
  const native = () => unzipSync(readFileSync(join(project, fixture)));
  const preview = '.word-paragraph-surface-preview';
  const form = '.form-popover form';
  const field = label => form + ' [aria-label=' + JSON.stringify(label) + ']';
  const choice = position => form + ' [data-word-preview-border=' + JSON.stringify(position) + ']';
  const selectAll = async selector => {
    await mouseClick(selector);
    const modifiers = process.platform === 'darwin' ? 4 : 2;
    await call('Input.dispatchKeyEvent', { type:'keyDown', key:'a', code:'KeyA', windowsVirtualKeyCode:65, modifiers, commands:['selectAll'] });
    await call('Input.dispatchKeyEvent', { type:'keyUp', key:'a', code:'KeyA', windowsVirtualKeyCode:65, modifiers });
  };
  await resize(1536, 960);
  await scenario(fixture);
  const original = native();
  const paragraphId = await evaluate(`[...document.querySelectorAll('.office-page p[data-paragraph]')]
    .find(node => node.textContent.startsWith('Observed pressure')).dataset.paragraph`);
  const line = paper + ' p[data-paragraph=' + JSON.stringify(paragraphId) + ']';
  const surface = () => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(line)});
    const bounds = node.getBoundingClientRect();
    return { height: bounds.height, padding: node.style.paddingTop, shade: node.style.backgroundColor,
      pattern: node.style.backgroundImage, edge: node.querySelector('[data-word-border-edge="top"]')?.style.borderTop };
  })()`);
  const exact = (predicate, description) => until(async () => {
    const result = await surface();
    return predicate(result) && result;
  }, description);
  await clickGlyph(line, 7);
  const position = await cursor();
  const before = await surface();
  const initial = (await status()).cursor;
  await mouseClick(action('段落边框'));
  await observe(choice('bottom'));
  const at = await mousePoint(choice('bottom'));
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...at });
  await observe(preview + ' [data-word-border-edge="bottom"]');
  assert.deepEqual(await surface(), before);
  assert.equal((await status()).cursor, initial);
  await shot('docx-paragraph-border-hover-diagram');
  await press('Escape','Escape',27);
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(preview)})`), 'cancel clears the preview from the paper');
  assert.deepEqual(await surface(), before);
  assert.equal((await cursor()).id, position.id);
  await mouseClick(action('段落边框'));
  await mouseClick(choice('top'));
  await valueOf(field('边框样式'), 'double');
  await selectAll(field('边框宽度（pt）'));
  await typing('2.75');
  await mouseClick(form + ' button[type=submit]');
  const edged = await exact(result => /double/u.test(result.edge) && result.padding !== before.padding, 'applying the authored border updates the actual paragraph boundary');
  await mouseClick(action('撤销'));
  await exact(result => result.edge === before.edge, 'undo restores the initial paragraph border');
  await mouseClick(action('重做'));
  await exact(result => result.edge === edged.edge, 'redo restores the committed border');
  const border = await evaluate(`(() => {
    const rect = document.querySelector(${JSON.stringify(line)}).getBoundingClientRect();
    return { x: rect.left + 50, y: rect.top + 1 };
  })()`);
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...border });
  assert.equal(await evaluate('document.querySelector(".document-body").dataset.wordTableEdge'), undefined);
  await mouseClick(action('段落底纹'));
  await valueOf(field('底纹图案'), 'pct25');
  await valueOf(field('底纹背景色'), '#fcf2d5');
  await valueOf(field('底纹图案色'), '#226e5e');
  await observe(preview + '[data-word-shade-preview]');
  assert.equal((await surface()).shade, edged.shade);
  await shot('docx-paragraph-shading-preview');
  await mouseClick(form + ' button[type=submit]');
  const shaded = await exact(result => result.shade === 'rgb(252, 242, 213)' && result.pattern.startsWith('radial-gradient'), 'committing shading preserves both native colors and displays its pattern');
  assert.equal((await status()).cursor, initial + 2);
  await mouseClick(action('撤销'));
  await exact(result => result.shade === edged.shade, 'undo restores the old shading');
  await mouseClick(action('重做'));
  await exact(result => result.shade === shaded.shade, 'redo restores the new shading');
  await saveDocument();
  const committed = native();
  assert.deepEqual(committed['word/styles.xml'], original['word/styles.xml']);
  const body = strFromU8(committed['word/document.xml']);
  assert.match(body, /<w:top[^>]*w:val="double"[^>]*w:sz="22"/u);
  assert.match(body, /<w:shd[^>]*w:val="pct25"[^>]*w:fill="FCF2D5"/iu);
  await reopenSavedOffice(fixture, line);
  assert.deepEqual(await surface(), shaded);
  await shot('docx-paragraph-border-and-shading-reopened');
  record('paper-paragraph-surface', fixture, { fixture, position, before, edged, shaded, at });
  passed('DOCX-038-paragraph-border-diagrams-hover-and-native-surface-roundtrip');
}

export async function checkDocxPaperSectionColumns(context) {
  const { evaluate, call, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until, host, activeDocument } = context;
  const { scenario, clickGlyph, press, cursor, status, record } = driver(context);
  const [fixture] = paperSectionColumnFixtures;
  const band = paper + ' .word-section-flow[data-columns="2"]';
  const marker = band + ' .word-section-column-divider';
  const ruler = '.word-ruler-x:not([hidden]) .word-section-ruler-divider';
  const guide = '.word-section-column-guide';
  const location = column => band + ' > .word-column:nth-of-type(' + column + ') p[data-paragraph]';
  const widths = () => evaluate(`[...document.querySelectorAll(${JSON.stringify(band + ' > .word-column')})]
    .slice(0,2).map(node => Number.parseFloat(node.style.inlineSize) * .75)`);
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.sections
    .map(section => ({ id: section.id, columns: section.pageLayout.columns }));
  const near = async expected => until(async () => {
    const current = await widths();
    return current.every((value, index) => Math.abs(value - expected[index]) < .1) && current;
  }, 'the current section paper projects the expected two widths');
  const pointer = (type, point, buttons) => call('Input.dispatchMouseEvent', { type, ...point, button:'left', buttons,
    ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const planned = async (selector, delta, cancel) => {
    const from = await mousePoint(selector);
    const to = { x: from.x + delta, y: from.y };
    await pointer('mousePressed', from, 1);
    await pointer('mouseMoved', to, 1);
    const preview = await until(() => evaluate(`document.querySelector(${JSON.stringify(guide)})?.textContent`), 'both column widths are shown at the separator');
    assert.match(preview, /pt \/ .*pt/u);
    if (cancel) await press('Escape', 'Escape', 27);
    else await shot('docx-section-column-separator-preview');
    await pointer('mouseReleased', to, 0);
    return { from, to, preview };
  };
  await resize(1536, 960);
  await scenario(fixture);
  const source = await model();
  const initial = (await status()).cursor;
  const before = await widths();
  assert.deepEqual(before.map(Math.round), [190,260]);
  const start = await clickGlyph(location(1), 3);
  const second = await evaluate(`(() => {
    const para = document.querySelector(${JSON.stringify(location(2))});
    const rect = para.getBoundingClientRect();
    return { x: rect.left + 85, y: rect.top + Math.min(8, rect.height / 2) };
  })()`);
  await pointer('mousePressed', start, 1);
  await pointer('mouseMoved', second, 1);
  await pointer('mouseReleased', second, 0);
  const selected = await evaluate('getSelection().toString()');
  assert.match(selected, /umn A[\s\S]*Column B/u);
  const blank = await evaluate(`(() => {
    const column = document.querySelector(${JSON.stringify(band + ' > .word-column:nth-of-type(2)')});
    const last = [...column.querySelectorAll('p[data-paragraph]')].find(p => p.textContent.startsWith('Keep the annotated'));
    const bounds = column.getBoundingClientRect(), line = last.getBoundingClientRect();
    return { x: bounds.right - 4, y: line.top + 4, expected: last.dataset.paragraph };
  })()`);
  await pointer('mousePressed', { x: blank.x, y: blank.y }, 1);
  await pointer('mouseReleased', { x: blank.x, y: blank.y }, 0);
  const caret = await cursor();
  assert.equal(caret.id, blank.expected);
  const cancelled = await planned(marker, 24, true);
  await near(before);
  assert.equal((await status()).cursor, initial);
  const moved = await planned(marker, 24, false);
  const newWidths = await near([208,242]);
  assert.equal((await status()).cursor, initial + 1);
  await mouseClick(action('撤销'));
  await near(before);
  await mouseClick(action('重做'));
  await near(newWidths);
  await mouseClick('[role=tab][aria-label="视图"]');
  await mouseClick(action('标尺'));
  await until(() => evaluate(`Boolean(document.querySelector(${JSON.stringify(ruler)}))`), 'the active multi-column section adds a distinct horizontal ruler marker');
  await evaluate(`document.querySelector(${JSON.stringify(ruler)}).focus({ preventScroll: true })`);
  await press('ArrowRight','ArrowRight',39);
  const nudged = await near([209,241]);
  await mouseClick(action('撤销'));
  await near(newWidths);
  await mouseClick(action('重做'));
  await near(nudged);
  const result = await model();
  for (const [index, section] of source.entries()) {
    if (section.columns.count !== 2) assert.deepEqual(result[index], section);
  }
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(xml, /<w:col w:w="4180" w:space="680"\s*\/>\s*<w:col w:w="4820"\s*\/>/u);
  await reopenSavedOffice(fixture, band);
  await near(nudged);
  assert.deepEqual(await model(), result);
  await shot('docx-section-columns-reopened');
  record('paper-section-columns', fixture, { fixture, before, newWidths, nudged, selected, blank, caret, cancelled, moved });
  passed('DOCX-039-two-column-separator-ruler-native-roundtrip');
}

export async function checkDocxPaperFormattingMarks(context) {
  const { evaluate, call, mouseClick, resize, toggleMax, shot, project, until, passed } = context;
  const { scenario, observe, status, cursor, record } = driver(context);
  const [fixture, sections] = paperFormattingMarkFixtures;
  const setting = action('显示格式标记');
  const layer = '.word-format-marks';
  const mark = kind => layer + ' [data-word-format-mark=' + JSON.stringify(kind) + ']';
  const activate = async () => {
    await mouseClick('[role=tab][aria-label="视图"]');
    await mouseClick(setting);
    await observe(layer);
  };
  const scroll = selector => evaluate(`document.querySelector(${JSON.stringify(selector)}).scrollIntoView({ block: 'center', inline: 'nearest' })`);
  await resize(1540, 950);
  await scenario(fixture);
  const baseline = await status();
  const before = readFileSync(join(project, fixture));
  const paragraph = await evaluate(`[...document.querySelectorAll('.office-page p[data-paragraph]')]
    .find(node => node.textContent.includes('Reading accepted.')).dataset.paragraph`);
  const line = paper + ' p[data-paragraph=' + JSON.stringify(paragraph) + ']';
  await scroll(line);
  const measures = () => evaluate(`(() => {
    const shape = document.querySelector(${JSON.stringify(line)});
    const box = shape.getBoundingClientRect();
    const paper = shape.closest('.office-page');
    return { width: box.width, height: box.height, documentHeight: document.querySelector('.document-body').scrollHeight,
      content: shape.textContent, paper: paper.dataset.documentPage };
  })()`);
  const geometry = await measures();
  await activate();
  for (const kind of ['space', 'tab', 'soft', 'paragraph']) await observe(mark(kind));
  assert.deepEqual(await measures(), geometry);
  const positions = await evaluate(`(() => {
    const owner = document.querySelector(${JSON.stringify(line)});
    const tab = owner.querySelector('[data-word-tab]');
    const soft = owner.querySelector('[data-word-soft-break]');
    const prefix = new Range();
    prefix.selectNodeContents(owner);
    const before = node => {
      prefix.setEndBefore(node);
      return prefix.toString().length;
    };
    const walker = document.createTreeWalker(owner, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const index = node.data.indexOf(' ');
      if (index < 0) continue;
      const spaceOffset = before(node) + index;
      const space = new Range();
      space.setStart(node, index); space.setEnd(node, index + 1);
      const end = owner.lastChild;
      return {
        space: { rect: space.getBoundingClientRect().toJSON(), offset: spaceOffset },
        tab: { rect: tab.getBoundingClientRect().toJSON(), offset: before(tab) },
        soft: { rect: soft.getBoundingClientRect().toJSON(), offset: before(soft) },
        paragraph: { rect: end.parentElement.lastElementChild.getBoundingClientRect().toJSON(), offset: owner.textContent.length, last: true },
      };
    }
  })()`);
  const clicks = [];
  for (const [kind, expected] of Object.entries(positions)) {
    const at = await evaluate(`(() => {
      const source = ${JSON.stringify(expected.rect)};
      const list = [...document.querySelectorAll(${JSON.stringify(mark(kind) + '[data-word-format-target]')})];
      const distance = box => Math.hypot(box.x + box.width / 2 - (source.x + (source.width * ${expected.last ? '1' : '.5'})),
        box.y + box.height / 2 - (source.y + source.height / 2));
      const closest = list.map(node => node.getBoundingClientRect()).sort((a,b) => distance(a) - distance(b))[0];
      return { x: closest.left + closest.width / 2, y: closest.top + closest.height / 2 };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1 });
    const selected = await cursor();
    assert.equal(selected.id, paragraph, kind);
    assert.equal(selected.offset, expected.offset, kind);
    clicks.push({ kind, at, selected });
  }
  await shot('docx-formatting-marks-visible');
  for (const kind of ['page', 'column']) {
    await scroll('[data-word-hard-break-before=' + JSON.stringify(kind) + ']');
    await observe(mark(kind));
    await shot('docx-authored-' + kind + '-break-mark');
  }
  assert.equal((await status()).cursor, baseline.cursor);
  assert.deepEqual(readFileSync(join(project, fixture)), before);
  await mouseClick(setting);
  await until(() => evaluate('!document.querySelector(".word-format-marks")'), 'hiding the marks clears the projected overlays');
  await toggleMax(false);
  await scenario(sections);
  const sectionNative = readFileSync(join(project, sections));
  const sectionStatus = await status();
  await activate();
  await scroll('[data-word-section-break-before]');
  await observe(mark('section'));
  await shot('docx-section-break-mark');
  assert.equal((await status()).cursor, sectionStatus.cursor);
  await mouseClick('button.document-mode[aria-label="只读"]');
  await until(() => evaluate('!document.querySelector(".word-format-marks")'), 'read mode cleans up the non-printing marks');
  await mouseClick('.document-reading-controls button[aria-label="打印预览"]');
  await observe('.word-print-preview[open] .word-print-paper');
  assert.equal(await evaluate('Boolean(document.querySelector(".word-print-preview [data-word-format-mark]"))'), false);
  assert.deepEqual(readFileSync(join(project, sections)), sectionNative);
  record('paper-formatting-marks', undefined, { fixtures: paperFormattingMarkFixtures, paragraph, clicks, geometry });
  passed('DOCX-034-native-formatting-marks-and-layout', 'DOCX-040-original-break-visual-layer');
}

export async function checkDocxPaperBreakControls(context) {
  const [fixture, sections] = paperFormattingMarkFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, saveDocument, reopenSavedOffice, shot, project, toggleMax, until, passed } = context;
  const { scenario, observe, press, status, history, record } = driver(context);
  const xml = name => strFromU8(unzipSync(readFileSync(join(project, name)))['word/document.xml']);
  const hardCount = (part, kind) => [...part.matchAll(new RegExp('<w:br\\b[^>]*w:type="' + kind + '"', 'gu'))].length;
  const sectionCount = part => [...part.matchAll(/<w:sectPr\b/gu)].length;
  const setMarks = async () => {
    await mouseClick('[role=tab][aria-label="视图"]');
    const control = action('显示格式标记');
    if (await evaluate(`document.querySelector(${JSON.stringify(control)}).getAttribute('aria-pressed') !== 'true'`)) {
      await mouseClick(control);
    }
    await observe('.word-format-marks');
  };
  const marker = kind => 'button[data-word-format-mark=' + JSON.stringify(kind) + '][data-word-format-break]';
  const breakOnPaper = (kind, suffix = '') => '[data-word-hard-break-before=' + JSON.stringify(kind) + ']' + suffix;
  const land = selector => evaluate(`document.querySelector(${JSON.stringify(selector)}).scrollIntoView({block:'center',inline:'nearest'})`);
  const absent = selector => until(() => evaluate(`!document.querySelector(${JSON.stringify(selector)})`), 'the deleted break is absent from the paper');
  await resize(1530, 965);
  await scenario(fixture);
  const original = xml(fixture);
  const baseline = (await status()).cursor;
  await setMarks();
  const work = [];
  for (const kind of ['column', 'page']) {
    const inline = breakOnPaper(kind, '[data-word-hard-break-ordinal]');
    const id = await evaluate(`document.querySelector(${JSON.stringify(inline)}).dataset.wordHardBreakParagraph`);
    const target = marker(kind) + '[data-word-format-break=' + JSON.stringify(id + ':0') + ']';
    await land(inline);
    await observe(target);
    const at = await mousePoint(target);
    await call('Input.dispatchMouseEvent', {type:'mousePressed', ...at, button:'left', buttons:1, clickCount:1});
    await call('Input.dispatchMouseEvent', {type:'mouseMoved', x:at.x+26, y:at.y+10, button:'left', buttons:1});
    await call('Input.dispatchMouseEvent', {type:'mouseReleased', x:at.x+26, y:at.y+10, button:'left', clickCount:1});
    assert.equal((await status()).cursor, baseline + work.length);
    await mouseClick(target);
    await observe(target + '[aria-pressed="true"]');
    const style = await evaluate(`(() => {
      const node = document.querySelector(${JSON.stringify(target)});
      const s = getComputedStyle(node);
      return {dashed:s.borderTopStyle, outline:s.outlineStyle};
    })()`);
    assert.deepEqual(style, { dashed: 'dashed', outline: 'solid' });
    await shot('docx-selected-native-' + kind + '-break');
    await press('Backspace', 'Backspace', 8);
    await absent(inline);
    await history('撤销');
    await observe(inline);
    await history('重做');
    await absent(inline);
    work.push({ kind, id, at, style });
  }
  await saveDocument();
  const after = xml(fixture);
  for (const { kind } of work) assert.equal(hardCount(after, kind), hardCount(original, kind) - 1);
  assert.match(after, /<w:pageBreakBefore\s*\//u);
  assert.match(after, /Close of log\.[\s\S]*?Intake 04/u);
  await reopenSavedOffice(fixture, breakOnPaper('page'));
  await absent('[data-word-hard-break-ordinal]');
  record('paper-native-break-controls', fixture, { fixture, work });

  await toggleMax(false);
  await scenario(sections);
  const nativeSections = xml(sections);
  const sectionStart = '[data-word-section-break-before="word:section:0"]';
  const sectionMark = marker('section') + '[data-word-format-break="word:section:0"]';
  await setMarks();
  await land(sectionStart);
  await observe(sectionMark);
  await mouseClick(sectionMark);
  const before = (await status()).cursor;
  await press('Delete', 'Delete', 46);
  const confirm = 'dialog.word-break-confirmation[open]';
  await observe(confirm);
  const wording = await evaluate(`document.querySelector(${JSON.stringify(confirm)}).textContent`);
  assert.match(wording, /后节的页面设置.*×.*栏/u);
  await shot('docx-section-break-merge-confirmation');
  await press('Escape', 'Escape', 27);
  await absent(confirm);
  assert.equal((await status()).cursor, before);
  await mouseClick(sectionMark);
  await press('Delete', 'Delete', 46);
  await mouseClick(confirm + ' button[aria-label="合并并保留后节版式"]');
  await until(async () => (await status()).cursor === before + 1, 'confirmation commits one section merge');
  await history('撤销');
  await until(async () => (await status()).cursor === before, 'undo reinstates the separate preceding section');
  await history('重做');
  await until(async () => (await status()).cursor === before + 1, 'redo restores the merge');
  await saveDocument();
  const merged = xml(sections);
  assert.equal(sectionCount(merged), sectionCount(nativeSections) - 1);
  assert.equal(/orient="landscape"/u.test(merged), true);
  await reopenSavedOffice(sections, '.office-page');
  await shot('docx-section-break-merged-native-reopened');
  record('paper-section-break-controls', sections, { sections, wording, oldCount: sectionCount(nativeSections), count: sectionCount(merged) });
  passed('DOCX-040-paper-break-selection-and-native-removal-with-scope-confirmation');
}

export async function checkDocxPaperCommentCards(context) {
  const [fixture] = paperCommentCardFixtures;
  const { evaluate, call, mouseClick, mousePoint, shot, saveDocument, reopenSavedOffice, project, passed, until,
    resize, host, activeDocument } = context;
  const { scenario, observe, clickGlyph, cursor, press, typing, status, history: visit, record } = driver(context);
  const card = '.word-comment-card[data-word-comment-thread="90"]';
  const body = card + ' > .word-comment-text';
  const focus = card + '[data-word-comment-active="true"]';
  const link = '[data-word-comment-leader="90"]';
  const marker = '[data-word-comment-marker="90"]';
  const options = card + ' .word-comment-actions';
  const content = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
  await resize(1540, 930);
  await scenario(fixture);
  const original = (await content()).comments.find(comment => comment.id === '90');
  const para = '.document-body p[data-paragraph=' + JSON.stringify(original.startParagraphId) + ']';
  const locate = id => '[data-word-comment-locate=' + JSON.stringify(id) + ']';
  const focusCard = async id => {
    const target = locate(id);
    await observe(target);
    await evaluate(`document.querySelector(${JSON.stringify(target)}).scrollIntoView({block:'nearest', inline:'nearest'})`);
    await until(() => mousePoint(target).catch(() => undefined), 'the comment card location control is reachable');
    await mouseClick(target);
  };
  await mouseClick(ribbon + ' [role=tab][aria-label="审阅"]');
  await mouseClick(action('批注窗格'));
  await observe(locate('42'));
  await focusCard('42');
  await clickGlyph(para, original.startOffset + 2);
  await observe(focus);
  const paperCaret = await cursor();
  assert.equal(paperCaret.id, original.startParagraphId);
  assert.equal(paperCaret.offset, original.startOffset + 2);
  await observe(marker + '[aria-pressed="true"]');
  await observe(link);
  const hidden = await evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(options)})).opacity`);
  assert.equal(hidden, '0');
  assert.ok(await evaluate(`document.querySelector(${JSON.stringify(card + ' .word-comment-avatar')}).textContent`));
  const date = await evaluate(`document.querySelector(${JSON.stringify(card + ' time')})?.dateTime`);
  assert.equal(date, original.date);
  const hover = await mousePoint(card + ' .word-comment-card-heading');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...hover });
  await until(() => evaluate(`getComputedStyle(document.querySelector(${JSON.stringify(options)})).opacity === '1'`),
    'the real pointer reveals secondary comment actions');
  await mouseClick(card + ' button[aria-label="更多批注操作"]');
  await mouseClick('[role=menuitem][aria-label="编辑批注"]');
  const editor = '.form-popover textarea[aria-label="编辑批注"]';
  await observe(editor);
  await mouseClick(editor);
  const modifiers = process.platform === 'darwin' ? 4 : 2;
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
    modifiers, commands: ['selectAll'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
  const longText = Array.from({ length: 14 }, (_, index) => 'Verification ' + (index + 1) + ' follows the reference in the signed relay record.').join('\n');
  await typing(longText);
  await mouseClick('.form-popover button[type=submit]');
  await until(async () => (await content()).comments.find(comment => comment.id === '90').text === longText,
    'the editable card writes the selected native comment only');
  const scroll = () => evaluate(`(() => {
    const text = document.querySelector(${JSON.stringify(body)});
    return { viewport: document.querySelector('.document-body').scrollTop, comment: text.scrollTop, limit: text.scrollHeight - text.clientHeight };
  })()`);
  const initialScroll = await until(async () => {
    const current = await scroll();
    return current.limit > 10 && current;
  }, 'the saved long comment mounts with a bounded scrolling area');
  const point = await until(() => mousePoint(body).catch(() => undefined), 'the long card exposes its own visible scrolling region');
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...point, deltaX: 0, deltaY: 420 });
  const scrolled = await until(async () => (await scroll()).comment > 20 && scroll(), 'the real wheel moves the long card content');
  assert.equal(scrolled.viewport, initialScroll.viewport);
  await shot('docx-comment-card-independent-scroll');
  const modelText = async () => (await content()).comments.find(comment => comment.id === '90').text;
  await visit('撤销');
  await until(async () => await modelText() === original.text, 'undo restores the previous native comment');
  await visit('重做');
  await until(async () => await modelText() === longText, 'redo restores the written card content');

  await focusCard('90');
  await observe(link);
  const connector = () => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(para)});
    const link = document.querySelector(${JSON.stringify(link + ' > span')});
    const bounds = node?.getBoundingClientRect();
    const sheet = node?.closest('.office-page')?.getBoundingClientRect();
    const layout = link?.getBoundingClientRect();
    return sheet && layout && { y: bounds.top - sheet.top, leader: layout.top - sheet.top, x: layout.left - bounds.right };
  })()`);
  const before = await connector();
  await clickGlyph(para, original.startOffset + 2);
  await mouseClick(ribbon + ' [role=tab][aria-label="开始"]');
  await mouseClick(action('缩进与段距'));
  const spacing = '.form-popover input[aria-label="段前（pt）"]';
  await observe(spacing);
  const value = await evaluate(`document.querySelector(${JSON.stringify(spacing)}).valueAsNumber`);
  await mouseClick(spacing);
  await press('a', 'KeyA', 65, modifiers);
  await typing(String(value + 18));
  const beforeReflow = (await status()).cursor;
  await mouseClick('.form-popover button[type=submit]');
  await until(async () => (await status()).cursor === beforeReflow + 1, 'the paragraph spacing edit produces one native transaction').catch(async error => {
    console.error({ caret: await cursor(), beforeReflow, after: (await status()).cursor, notice: await evaluate('document.querySelector("#notice")?.innerText') });
    throw error;
  });
  await until(() => evaluate(`document.querySelector(${JSON.stringify(para)})?.getBoundingClientRect().height > 0`),
    'the native comment paragraph mounts after the preceding edit');
  await focusCard('90');
  const moved = await until(async () => {
    const current = await connector();
    return current?.y > before.y + 4 && current.leader > before.leader + 4 && current;
  }, 'a preceding paper edit reflows the comment anchor and its projected leader together').catch(async error => {
    console.error({ before, current: await connector(), value, caret: await cursor() });
    throw error;
  });
  assert.ok(moved.x >= -1);
  assert.equal((await status()).cursor, beforeReflow + 1);
  await visit('撤销');
  await until(async () => (await connector())?.y === before.y, 'undo restores the anchor to its earlier paper line');
  await visit('重做');
  await until(async () => (await connector())?.y === moved.y, 'redo restores the new paper line and connected comment');
  await shot('docx-comment-leader-reflow');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  assert.match(strFromU8(archive['word/comments.xml']), /Verification 14 follows the reference/u);
  const xml = strFromU8(archive['word/document.xml']);
  assert.match(xml, /<w:commentRangeStart w:id="90"\/>[\s\S]*?<w:commentRangeEnd w:id="90"\/>/u);
  await reopenSavedOffice(fixture, para);
  await mouseClick('.document-reading-controls button[aria-label="批注窗格"]');
  await focusCard('90');
  await observe(link);
  assert.equal(await modelText(), longText);
  await shot('docx-comment-card-and-leader-reopened');
  record('paper-comment-cards', fixture, { fixture, paperCaret, date, initialScroll, scrolled, before, moved });
  passed('DOCX-089-paper-comment-leader-follows-native-reflow', 'DOCX-090-comment-card-hover-editor-and-scroll');
}

export async function checkDocxPaperBookmarks(context) {
  const [native, missing] = paperBookmarkFixtures;
  const { evaluate, call, mouseClick, mousePoint, shot, saveDocument, reopenSavedOffice, project, passed, until, resize, toggleMax } = context;
  const { scenario, observe, clickGlyph, typing, status, record, history: visit } = driver(context);
  const warning = '[data-word-format-mark="missing-reference"]';
  const marks = action('显示格式标记');
  const view = () => mouseClick(ribbon + ' [role=tab][aria-label="视图"]');
  const print = '.word-print-preview[open]';
  const printCheck = async () => {
    const button = '.document-reading-controls:not([hidden]) button[aria-label="打印预览"]';
    await observe(button);
    await mouseClick(button);
    await observe(print + ' .word-print-paper');
    assert.equal(await evaluate('Boolean(document.querySelector(".word-print-preview [data-word-format-mark]"))'), false);
    const close = print + ' button[aria-label="关闭"]';
    await observe(close);
    await mouseClick(close);
  };
  await resize(1500, 945);
  await scenario(missing);
  const untouched = readFileSync(join(project, missing));
  const warningNode = await until(() => evaluate(`(() => {
    const icon = document.querySelector(${JSON.stringify(warning)});
    return icon && { label: icon.title, role: icon.getAttribute('role'), field: icon.dataset.wordReferenceField };
  })()`), 'the native unresolved REF shows a projected warning');
  assert.match(warningNode.label, /MissingCalibration/u);
  assert.equal(warningNode.role, 'img');
  const nearWarning = await mousePoint(warning);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...nearWarning });
  await until(() => evaluate('document.querySelector("[role=tooltip]")?.textContent.includes("MissingCalibration")'),
    'the physical hover reveals the unresolved bookmark target');
  await shot('docx-missing-native-reference-warning');
  await mouseClick('button.document-mode[aria-label="只读"]');
  await observe(warning);
  await printCheck();
  assert.deepEqual(readFileSync(join(project, missing)), untouched);
  await toggleMax(false);

  await scenario(native);
  const original = '校准趋势图', edited = '校准复核趋势图';
  const id = await evaluate(`[...document.querySelectorAll('.document-body p[data-paragraph]')]
    .find(node => node.textContent === ${JSON.stringify(original)}).dataset.paragraph`);
  const line = paper + ' p[data-paragraph=' + JSON.stringify(id) + ']';
  const locator = '[data-word-bookmark-mark="QAChart"]';
  const activate = async () => {
    await view();
    if (!await evaluate(`Boolean(document.querySelector(${JSON.stringify(locator)}))`)) await mouseClick(marks);
    await observe(locator);
  };
  await clickGlyph(line, 2);
  await activate();
  const positions = () => evaluate(`(() => {
    const node = document.querySelector(${JSON.stringify(line)});
    return [...document.querySelectorAll(${JSON.stringify(locator)})].map(mark => ({
      kind: mark.dataset.wordFormatMark, relative: mark.getBoundingClientRect().x - node.getBoundingClientRect().x,
    }));
  })()`);
  const before = await positions();
  assert.deepEqual(before.map(marker => marker.kind), ['bookmark-start', 'bookmark-end']);
  assert.equal(await evaluate('Boolean(document.querySelector("[data-word-format-mark=missing-reference]"))'), false);
  const start = (await status()).cursor;
  await clickGlyph(line, 2);
  await typing('复核');
  await until(() => evaluate(`document.querySelector(${JSON.stringify(line)})?.textContent === ${JSON.stringify(edited)}`),
    'editing inside the bookmark preserves the original named range');
  const moved = await until(async () => {
    const points = await positions();
    return points.length === 2 && points[1].relative > before[1].relative + 4 && points;
  }, 'the end bracket follows updated glyph positions');
  assert.equal(moved[0].relative, before[0].relative);
  assert.equal((await status()).cursor, start + 1);
  await visit('撤销');
  await until(async () => JSON.stringify(await positions()) === JSON.stringify(before), 'undo restores both named bookmark edges');
  await visit('重做');
  await until(async () => JSON.stringify(await positions()) === JSON.stringify(moved), 'redo restores both bookmark edges');
  await shot('docx-native-bookmark-mark-anchored');
  await mouseClick(marks);
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(locator)})`), 'the marks toggle clears the bookmark brackets');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, native)))['word/document.xml']);
  const scope = /<w:bookmarkStart\b[^>]*w:name="QAChart"\s*\/>[\s\S]*?<w:bookmarkEnd w:id="3"\s*\/>/u.exec(xml)?.[0];
  assert.ok(scope && scope.replace(/<[^>]*>/gu, '').includes(edited));
  assert.match(xml, /w:instr=" REF QAChart "/u);
  await reopenSavedOffice(native, line);
  await mouseClick('.document-reading-controls button[aria-label="文档导航"]');
  await mouseClick('.office-nav [data-word-bookmark="QAChart"]');
  await until(() => evaluate('getSelection().toString() === ' + JSON.stringify(edited)), 'bookmark navigation selects the rewritten native range');
  await printCheck();
  record('paper-bookmark-marks', native, { native, missing, warningNode, nearWarning, before, moved });
  passed('DOCX-047-bookmark-projection-missing-reference-and-native-roundtrip');
}

export async function checkDocxPaperTextDrag(context) {
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, clickGlyph, press, status, record } = driver(context);
  const start = paragraph('03'), finish = paragraph('13'), copyTarget = paragraph('04');
  const textAt = selector => evaluate(`document.querySelector(${JSON.stringify(selector)}).textContent`);
  const point = (selector, index) => evaluate(`(() => {
    const paragraph = document.querySelector(${JSON.stringify(selector)});
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    let node, offset = ${index};
    while ((node = walker.nextNode()) && node.length < offset) offset -= node.length;
    const range = new Range();
    range.setStart(node, offset); range.collapse(true);
    const rect = range.getBoundingClientRect();
    return { x: rect.left + .1, y: rect.top + rect.height / 2 };
  })()`);
  const mouse = (type, at, buttons, clickCount, modifiers = 0) => call('Input.dispatchMouseEvent', { type, ...at, button: 'left', buttons, modifiers,
    ...(clickCount ? { clickCount } : {}) });
  const drag = async (from, to, effect, modifiers = 0) => {
    await mouse('mouseMoved', from, 0);
    await mouse('mousePressed', from, 1, 1, modifiers);
    await mouse('mouseMoved', { x: from.x, y: from.y + 10 }, 1, undefined, modifiers);
    await mouse('mouseMoved', to, 1, undefined, modifiers);
    await until(() => evaluate(`document.querySelector('.document-body').dataset.wordTextDragging === ${JSON.stringify(effect ?? 'invalid')}`),
      effect ? 'the native drag displays its ' + effect + ' insertion line' : 'the original selection has no permitted drop');
    if (effect) await shot('docx-paper-text-drag-' + effect);
    await mouse('mouseReleased', to, 0, 1, modifiers);
    await until(() => evaluate('!document.querySelector(".word-text-drop-caret")'), 'mouse release removes the provisional insertion point');
  };
  const choose = async () => {
    const from = await clickGlyph(start, 12);
    const to = await point(start, 17);
    await mouse('mousePressed', from, 1, 1);
    await mouse('mouseMoved', to, 1);
    await mouse('mouseReleased', to, 0, 1);
    assert.equal(await evaluate('getSelection().toString()'), 'keep ');
    return point(start, 14);
  };
  await resize(1536, 960);
  await scenario(source);
  const before = { start: await textAt(start), finish: await textAt(finish), copy: await textAt(copyTarget) };
  const baseline = (await status()).cursor;
  const edgeStart = await choose();
  const scroll = () => evaluate('document.querySelector(".document-body").scrollTop');
  const prior = await scroll();
  const edge = await evaluate(`(() => {
    const rect = document.querySelector('.document-body').getBoundingClientRect();
    return { x: ${edgeStart.x}, y: rect.bottom - 3 };
  })()`);
  await mouse('mousePressed', edgeStart, 1, 1);
  await mouse('mouseMoved', edge, 1);
  const scrolled = await until(async () => {
    const offset = await scroll();
    return offset > prior + 60 && offset;
  }, 'selected text dragging keeps scrolling when the pointer stays at the paper edge');
  await press('Escape','Escape',27);
  await mouse('mouseReleased', edge, 0, 1);
  const stopped = await scroll();
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  assert.equal(await scroll(), stopped);
  assert.equal((await status()).cursor, baseline);
  const same = await choose();
  await drag(same, await point(start, 15), undefined);
  assert.equal((await status()).cursor, baseline);
  const from = await choose(), to = await point(finish, 0);
  await drag(from, to, 'move');
  const movedStart = before.start.replace('keep ', ''), movedFinish = 'keep ' + before.finish;
  const changed = (selector, value) => until(async () => await textAt(selector) === value, 'the paper text is ' + value);
  await changed(start, movedStart);
  await changed(finish, movedFinish);
  const font = await evaluate(`(() => {
    const part = [...document.querySelectorAll(${JSON.stringify(finish + ' span')})].find(span => span.textContent === 'keep ');
    const style = getComputedStyle(part);
    return { weight: style.fontWeight, color: style.color };
  })()`);
  assert.equal(font.color, 'rgb(150, 53, 81)');
  assert.ok(Number(font.weight) >= 600);
  await mouseClick(action('撤销'));
  await changed(start, before.start);
  await changed(finish, before.finish);
  await mouseClick(action('重做'));
  await changed(start, movedStart);
  await changed(finish, movedFinish);
  const copyModifier = await evaluate('navigator.platform.startsWith("Mac")') ? 1 : 2;
  await drag(await point(finish, 2), await point(copyTarget, 0), 'copy', copyModifier);
  await changed(copyTarget, 'keep ' + before.copy);
  await changed(finish, movedFinish);
  await mouseClick(action('撤销'));
  await changed(copyTarget, before.copy);
  await mouseClick(action('重做'));
  await changed(copyTarget, 'keep ' + before.copy);
  await saveDocument();
  const archive = strFromU8(unzipSync(readFileSync(join(project, source)))['word/document.xml']);
  assert.match(archive, /963551[^<]*<\/w:rPr><w:t[^>]*>keep <\/w:t>/u);
  await reopenSavedOffice(source, finish);
  await changed(start, movedStart);
  await changed(finish, movedFinish);
  await changed(copyTarget, 'keep ' + before.copy);
  await shot('docx-paper-text-drag-reopened');
  record('paper-text-drag', source, { fixture: source, before, from, to, movedStart, movedFinish, font, scrolling: { prior, scrolled, stopped } });
  passed('DOCX-029-native-cross-page-text-drop-roundtrip');
}

export async function checkDocxPaperWordSelection(context) {
  const { evaluate, call, resize, toggleMax, shot, passed, until, project } = context;
  const { scenario, status, record } = driver(context);
  const selected = () => evaluate('getSelection().toString()');
  const point = (selector, character) => evaluate(`(() => {
    const paragraph = document.querySelector(${JSON.stringify(selector)});
    paragraph.scrollIntoView({ block: 'center', inline: 'nearest' });
    const iterator = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    let offset = ${character}, node;
    while ((node = iterator.nextNode())) {
      if (offset < node.length) break;
      offset -= node.length;
    }
    const range = new Range();
    range.setStart(node, offset); range.setEnd(node, offset + 1);
    const rect = range.getBoundingClientRect();
    return { x: rect.left + rect.width * .35, y: rect.top + rect.height / 2 };
  })()`);
  const mouse = (type, at, clickCount, buttons) => call('Input.dispatchMouseEvent', {
    type, ...at, button: 'left', ...(clickCount ? { clickCount } : {}), buttons,
  });
  const down = (at, count) => mouse('mousePressed', at, count, 1);
  const up = (at, count) => mouse('mouseReleased', at, count, 0);
  const click = async at => { await down(at, 1); await up(at, 1) };
  const double = async at => { await click(at); await down(at, 2); await up(at, 2) };
  await resize(1540, 960);
  await scenario(source);
  const latin = paragraph('02');
  const latinStatus = (await status()).cursor;
  const sourceStart = await point(latin, 7), sourceEnd = await point(latin, 15);
  await click(sourceStart);
  await down(sourceStart, 2);
  await mouse('mouseMoved', sourceEnd, undefined, 1);
  await up(sourceEnd, 2);
  assert.equal(await selected(), 'bravo charlie');
  assert.equal((await status()).cursor, latinStatus);
  await shot('docx-double-click-drag-word-range');
  await toggleMax(false);

  const multilingual = paperWordSelectionFixtures[1];
  await scenario(multilingual);
  const before = readFileSync(join(project, multilingual));
  const baseline = (await status()).cursor;
  const query = async prefix => {
    const id = await until(() => evaluate(`[...document.querySelectorAll('.document-body p[data-word-paper-text]')]
      .find(line => line.textContent.startsWith(${JSON.stringify(prefix)}))?.dataset.paragraph`), 'find the actual line ' + prefix);
    return paper + ' p[data-paragraph=' + JSON.stringify(id) + ']';
  };
  const chinese = await query('中文 中文标点');
  await double(await point(chinese, 6));
  const word = await selected();
  assert.equal(word, '标点');
  await shot('docx-zh-double-click-word');
  await double(await point(chinese, 7));
  const punctuation = await selected();
  assert.match(punctuation, /^，$/u);
  await double(await point(chinese, 2));
  const space = await selected();
  assert.match(space, /^\s$/u);
  const rtl = await query('مختبر');
  const start = await evaluate(`document.querySelector(${JSON.stringify(rtl)}).textContent.indexOf('123')`);
  await double(await point(rtl, start + 1));
  const digits = await selected();
  assert.equal(digits, '123');
  assert.equal((await status()).cursor, baseline);
  assert.deepEqual(readFileSync(join(project, multilingual)), before);
  await toggleMax(false);

  const linked = paperWordSelectionFixtures[2];
  await scenario(linked);
  const link = 'a[data-word-direct-link="#CalibrationProcedure"]';
  await double(await point(link, 3));
  const namedLink = await selected();
  assert.equal(namedLink, 'gauge');
  assert.equal(await evaluate(`getSelection().anchorNode.parentElement.closest(${JSON.stringify(link)}) !== null`), true);
  await shot('docx-hyperlink-word-selection');
  record('paper-words', undefined, { fixtures: paperWordSelectionFixtures, word, punctuation, space, digits, namedLink, sourceStart, sourceEnd });
  passed('DOCX-020-double-click-word-and-drag-across-languages');
}

export async function checkDocxPaperSelectionBand(context) {
  const { call, evaluate, mouseClick, mousePoint, resize, shot, toggleMax, project, passed, until } = context;
  const { scenario, status, observe, clickGlyph, record } = driver(context);
  const sourceFile = join(project, source);
  const original = readFileSync(sourceFile);
  const point = selector => evaluate(`(() => {
    const p = document.querySelector(${JSON.stringify(selector)});
    const page = p.closest('.office-page');
    const b = page.getBoundingClientRect();
    const text = document.createRange();
    text.selectNodeContents(p);
    const line = text.getClientRects()[0];
    const margin = parseFloat(getComputedStyle(page).paddingLeft);
    return { x: b.left + margin * b.width / page.offsetWidth - 8, y: line.top + line.height / 2 };
  })()`);
  const click = async (from, clickCount = 1) => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...from, button: 'left', clickCount });
  };
  const selection = () => evaluate('getSelection().toString()');
  await resize(1500, 960);
  await scenario(source);
  const baseline = await status();
  const second = await point(paragraph('02'));
  const third = await point(paragraph('03'));
  const fourth = await point(paragraph('04'));
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: second.x + 28, y: second.y });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...second });
  await until(() => evaluate('document.querySelector(".document-body").hasAttribute("data-word-selection-band")'),
    'the actual pointer enters the narrow paper selection band').catch(async error => {
    console.error(await evaluate(`(() => {
      const point = ${JSON.stringify(second)};
      const hit = document.elementFromPoint(point.x, point.y);
      return { point, hit: hit?.outerHTML.slice(0, 240), view: document.querySelector('.document-body').getBoundingClientRect().toJSON(),
        active: document.activeElement?.outerHTML.slice(0, 180) };
    })()`));
    await shot('docx-paper-selection-band-hit-diagnostic');
    throw error;
  });
  await click(second);
  assert.equal((await selection()).trimEnd(), 'Alpha bravo charlie delta');
  await click(third);
  await click(third, 2);
  assert.equal((await selection()).trimEnd(), 'Break here: keep the bold witness');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...second, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...third, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...fourth, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...fourth, button: 'left', clickCount: 1 });
  const joined = await selection();
  assert.match(joined, /^Alpha bravo charlie delta\s+Break here: keep the bold witness\s+Soft break witness/u);
  assert.equal((await status()).cursor, baseline.cursor);
  assert.deepEqual(readFileSync(sourceFile), original);
  await shot('docx-paper-left-selection-band');
  record('paper-selection-band', undefined, { fixture: source, second, third, fourth, joined });
  await toggleMax(false);
  await scenario(tableIme);
  const beforeTable = readFileSync(join(project, tableIme));
  const state = (await status()).cursor;
  const sampleCell = paper + ' table[data-word-table] tr[data-word-row] td[data-word-cell] p[data-paragraph]';
  const inside = await clickGlyph(sampleCell, 3);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...inside });
  const row = '.word-table-handles:not([hidden]) .word-table-row-band:not([hidden])';
  const move = '.word-table-handles:not([hidden]) [data-word-table-handle="move"]:not([hidden])';
  await observe(row);
  await observe(move);
  const edge = await mousePoint(row);
  const handle = await mousePoint(move);
  assert.ok(Math.hypot(edge.x - handle.x, edge.y - handle.y) > 4);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...edge });
  assert.equal(await evaluate('document.querySelector(".document-body").hasAttribute("data-word-selection-band")'), false);
  await click(edge);
  await observe('table [data-word-cell-selected]');
  const rowCells = await evaluate('document.querySelectorAll("table [data-word-cell-selected]").length');
  await mouseClick(move);
  const whole = await until(() => evaluate(`document.querySelectorAll('table [data-word-cell-selected]').length > ${rowCells}
    && document.querySelectorAll('table [data-word-cell-selected]').length`), 'the nearby grip selects more than the hovered table row');
  assert.equal(await selection(), '');
  assert.equal((await status()).cursor, state);
  assert.deepEqual(readFileSync(join(project, tableIme)), beforeTable);
  await shot('docx-paper-body-band-and-table-grip-routing');
  record('paper-selection-table-band', undefined, { fixture: tableIme, inside, edge, handle, rowCells, whole });
  passed('DOCX-022-line-paragraph-and-drag-band');
}

export async function checkDocxPaperEquationSlots(context) {
  const [fixture] = paperEquationSlotFixtures;
  const { call, evaluate, mouseClick, mousePoint, resize, shot, saveDocument, reopenSavedOffice, project, passed, until } = context;
  const { scenario, observe, press, typing, cursor, status, history: visit, record } = driver(context);
  const para = row => paper + ' p[data-paragraph="word:para:3300000' + row + '"]';
  const frame = '[data-word-equation-ordinal="0"]';
  const field = '.form-popover input[aria-label="公式项内容"]';
  const slot = path => ' [data-word-math-slot=' + JSON.stringify(path) + ']';
  const numerator = '0.0.0.2.0.0', denominator = '0.1.0.0';
  const native = para(1) + ' ' + frame;
  const clicked = [];
  const focus = async path => {
    const result = await until(() => evaluate(`document.activeElement?.getAttribute('data-word-math-slot') === ${JSON.stringify(path)}`),
      'the paper keyboard focuses formula slot ' + path).catch(async error => {
      console.error(await evaluate(`({
        active: document.activeElement?.outerHTML.slice(0, 350),
        slots: [...document.querySelectorAll(${JSON.stringify(native + ' [data-word-math-slot]')})]
          .map(node => [node.getAttribute('data-word-math-slot'), node.textContent, node.getAttribute('tabindex')]),
      })`));
      throw error;
    });
    clicked.push(path);
    return result;
  };
  const double = async selector => {
    const point = await mousePoint(selector);
    for (const clickCount of [1, 2]) {
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount });
    }
  };
  const read = selector => evaluate(`document.querySelector(${JSON.stringify(selector)})?.textContent`);
  const fillField = async value => {
    await observe(field);
    await mouseClick(field);
    const modifiers = process.platform === 'darwin' ? 4 : 2;
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65,
      modifiers, commands: ['selectAll'] });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'a', code: 'KeyA', windowsVirtualKeyCode: 65, modifiers });
    await typing(value);
    assert.equal(await evaluate(`document.querySelector(${JSON.stringify(field)}).value`), value);
    await mouseClick('.form-popover button[type=submit]');
    await until(() => evaluate('!document.querySelector(".form-popover")'), 'the term editor commits the chosen native slot');
  };
  await resize(1550, 950);
  await scenario(fixture);
  await evaluate(`document.querySelector(${JSON.stringify(native)}).scrollIntoView({ block: 'center', inline: 'nearest' })`);
  await mouseClick(native + ' math');
  const before = await status();
  await press('Tab', 'Tab', 9);
  await focus(numerator);
  await press('ArrowDown', 'ArrowDown', 40);
  await focus(denominator);
  await press('ArrowUp', 'ArrowUp', 38);
  await focus(numerator);
  await press('Tab', 'Tab', 9);
  await focus(denominator);
  await press('Tab', 'Tab', 9, 8);
  await focus(numerator);
  await shot('docx-formula-structured-numerator-focus');
  await press('Escape', 'Escape', 27);
  assert.equal((await cursor()).id, 'word:para:33000001');
  assert.equal((await status()).cursor, before.cursor);
  const originalNumerator = await read(native + slot(numerator));
  const originalDenominator = await read(native + slot(denominator));
  const changed = 'coefficient+8';
  await double(native + slot(denominator));
  await fillField(changed);
  await until(async () => await read(native + slot(denominator)) === changed, 'only the clicked denominator changes');
  assert.equal(await read(native + slot(numerator)), originalNumerator);
  await visit('撤销');
  await until(async () => await read(native + slot(denominator)) === originalDenominator, 'undo restores the denominator');
  await visit('重做');
  await until(async () => await read(native + slot(denominator)) === changed, 'redo restores the edited denominator');
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(xml, /<m:den>[\s\S]*?coefficient\+8[\s\S]*?<\/m:den>/u);
  await reopenSavedOffice(fixture, para(1) + ' math');
  assert.equal(await read(para(1) + ' mfrac > :nth-child(2)'), changed);
  await shot('docx-formula-structured-edit-reopened');
  record('paper-equation-slots', fixture, { fixture, clicked, originalNumerator, originalDenominator, changed });
  passed('DOCX-048-native-formula-keyboard-slots-and-roundtrip');
}

export async function checkDocxPaperInlineEquation(context) {
  const [fixture, protectedFixture] = paperInlineEquationFixtures;
  const { evaluate, mouseClick, resize, shot, until, saveDocument, reopenSavedOffice, toggleMax, project, passed, ui } = context;
  const { scenario, observe, press, typing, text, expect, cursor, status, history, record } = driver(context);
  await resize(1520, 940);
  await scenario(fixture);
  const first = paper + ' p[data-paragraph="word:para:33000001"]';
  const second = paper + ' p[data-paragraph="word:para:33000002"]';
  const equation = first + ' [data-word-equation-ordinal="0"]';
  const adjacent = second + ' math';
  const structure = () => evaluate(`${ui(first + ' math')}?.outerHTML`);
  const other = () => evaluate(`${ui(adjacent)}?.innerHTML`);
  const baseline = await status();
  const original = await text(first);
  const originalMath = await structure();
  const untouched = await other();
  const semantic = () => evaluate(`${ui(first + ' math')}?.textContent`);
  const nativeText = await semantic();
  const localMath = first + ' math';
  const noLocalEdit = async (formula, expected, title) => {
    await observe(formula);
    await evaluate(`${ui(formula)}.scrollIntoView({ block: 'center' })`);
    await mouseClick(formula);
    await press('Delete', 'Delete', 46);
    await press('Enter', 'Enter', 13);
    assert.equal(await evaluate(`${ui(formula)}?.textContent`), expected);
    assert.equal(await evaluate(`Boolean(${ui(formula)}?.closest('[data-word-equation-ordinal]') ||
      ${ui(formula)}?.querySelector('[data-word-math-slot]'))`), false);
    await shot(title);
  };
  await mouseClick('button.document-mode[aria-label="只读"]');
  await observe('button.document-mode[aria-label="编辑"]');
  await noLocalEdit(localMath, nativeText, 'docx-inline-equation-read-only');
  assert.equal((await status()).cursor, baseline.cursor);
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(equation);
  const prefix = await evaluate(`(() => {
    const range = new Range();
    range.selectNodeContents(${ui(first)});
    range.setEndBefore(${ui(equation)});
    return range.toString();
  })()`);
  const select = async () => {
    await evaluate(`${ui(equation)}.scrollIntoView({ block: 'center' })`);
    await mouseClick(equation + ' math');
    await observe(equation + '[data-selected]');
    assert.equal(await evaluate(`document.activeElement === ${ui(equation)}`), true);
    assert.equal(await evaluate(`getComputedStyle(${ui(equation)}).outlineStyle`), 'solid');
  };
  await select();
  await shot('docx-inline-equation-selected');
  const canvas = await evaluate(`(() => {
    const page = ${ui(first)}.closest('.office-page').getBoundingClientRect();
    const viewport = ${ui('.document-body')}.getBoundingClientRect();
    const x = (viewport.left + page.left) / 2;
    const y = Math.max(viewport.top + 14, page.top + 20);
    const hit = document.elementFromPoint(x, y);
    return hit?.closest('.document-body') && !hit.closest('.office-page') && { x, y };
  })()`);
  assert.ok(canvas);
  const { call } = context;
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...canvas, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...canvas, button: 'left', clickCount: 1 });
  await until(() => evaluate(`!${ui(equation)}.hasAttribute('data-selected')`), 'canvas click removes the formula object frame');
  await select();
  await press('ArrowLeft', 'ArrowLeft', 37);
  const left = await cursor();
  assert.equal(left.id, 'word:para:33000001');
  assert.equal(left.offset, prefix.length);
  assert.equal(await evaluate(`!${ui(equation)}.hasAttribute('data-selected')`), true);
  await typing('a');
  const intermediate = original.slice(0, left.offset) + 'a' + original.slice(left.offset);
  await expect(first, intermediate);
  await press('Backspace', 'Backspace', 8);
  await expect(first, original);
  assert.equal(await structure(), originalMath);
  await select();
  await press('ArrowRight', 'ArrowRight', 39);
  const right = await cursor();
  assert.equal(right.id, left.id);
  assert.ok(right.offset > left.offset);
  assert.equal(await evaluate(`!${ui(equation)}.hasAttribute('data-selected')`), true);
  assert.equal(await structure(), originalMath);
  assert.equal((await status()).cursor, baseline.cursor + 2);
  await history('撤销');
  await expect(first, intermediate);
  await history('撤销');
  await expect(first, original);
  await history('重做');
  await expect(first, intermediate);
  await history('重做');
  await expect(first, original);

  await select();
  await press('Delete', 'Delete', 46);
  const removed = () => until(async () => !await structure(), 'explicit keyboard deletion removes only the selected equation');
  await removed();
  const remaining = await text(first);
  assert.equal(remaining, prefix);
  assert.equal(await other(), untouched);
  await history('撤销');
  await expect(first, original);
  assert.equal(await structure(), originalMath);
  await history('重做');
  await removed();
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  const xml = strFromU8(archive['word/document.xml']);
  const native = id => xml.match(new RegExp('<w:p\\b[^>]*w14:paraId="' + id + '"[^>]*>[\\s\\S]*?<\\/w:p>', 'u'))?.[0];
  assert.doesNotMatch(native('33000001'), /<m:oMath\b/u);
  assert.match(native('33000002'), /<m:oMath\b/u);
  await reopenSavedOffice(fixture, adjacent);
  await removed();
  await expect(first, remaining);
  assert.equal(await evaluate(`Boolean(${ui(second + ' math mfrac')})`), true);
  assert.equal(await evaluate(`Boolean(${ui(second + ' [data-word-equation-ordinal]')})`), false);
  await shot('docx-inline-equation-deletion-reopened');
  await toggleMax(false);
  await scenario(protectedFixture);
  const protectedFile = join(project, protectedFixture);
  const protectedBytes = readFileSync(protectedFile);
  const protectedStatus = await status();
  await noLocalEdit(paper + ' math', 'xy', 'docx-inline-equation-protected');
  assert.equal((await status()).revision, protectedStatus.revision);
  assert.deepEqual(readFileSync(protectedFile), protectedBytes);
  record('paper-inline-equation', fixture, { left, right, original, remaining, canvas, nativeText, readOnly: true,
    protectedFixture, protectedRevision: protectedStatus.revision });
  passed('DOCX-074-equation-object-and-neighbor-caret-deletion-roundtrip');
}

export async function checkDocxPaperInlineObjects(context) {
  const [pictures, fields] = paperInlineObjectFixtures;
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, toggleMax, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, cursor, typing, status, text, expect, record } = driver(context);
  const picture = paper + ' [data-word-picture="1"]';
  const parts = () => evaluate(`(() => {
    const picture = document.querySelector(${JSON.stringify(picture)});
    const p = picture.closest('p[data-paragraph]');
    const before = new Range();
    before.selectNodeContents(p);
    before.setEndBefore(picture);
    const after = new Range();
    after.selectNodeContents(p);
    after.setStartAfter(picture);
    return { id: p.dataset.paragraph, before: before.toString(), after: after.toString() };
  })()`);
  const selectPicture = async () => {
    await evaluate(`document.querySelector(${JSON.stringify(picture)}).scrollIntoView({ block: 'center' })`);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    await mouseClick(picture);
    await observe(picture + '[data-selected]');
  };
  const pictureFile = join(project, pictures);
  const pictureSource = unzipSync(readFileSync(pictureFile));
  await resize(1520, 960);
  await scenario(pictures);
  await observe(picture + ' img');
  const original = await parts();
  await selectPicture();
  await press('ArrowLeft', 'ArrowLeft', 37);
  assert.equal((await cursor()).id, original.id);
  await evaluate(`(() => {
    window.inlineTrace = [];
    const root = document.querySelector('.document-body');
    root.addEventListener('beforeinput', event => inlineTrace.push({ data: event.data, type: event.inputType, target: event.target.outerHTML.slice(0, 170) }), true);
    const notice = document.querySelector('#notice');
    new MutationObserver(() => { if (notice.textContent) inlineTrace.push({ error: notice.textContent }); }).observe(notice, { childList: true, subtree: true });
  })()`);
  const leftCaret = await evaluate(`(() => {
    const s = getSelection();
    return { focused: document.activeElement?.outerHTML.slice(0, 300),
      node: s.focusNode?.nodeName, selectionOffset: s.focusOffset, before: s.focusNode?.childNodes[s.focusOffset - 1]?.outerHTML?.slice(0, 190),
      after: s.focusNode?.childNodes[s.focusOffset]?.outerHTML?.slice(0, 190) };
  })()`);
  await typing('左');
  const left = await until(async () => {
    const current = await parts();
    return current.before === original.before + '左' && current;
  }, 'typing from the left edge inserts before the original inline drawing').catch(async error => {
    console.error({ original, leftCaret, current: await parts(), status: (await status()).cursor,
      trace: await evaluate('window.inlineTrace') });
    await shot('docx-inline-picture-affinity-diagnostic');
    throw error;
  });
  assert.equal(left.after, original.after);
  await press('Backspace', 'Backspace', 8);
  await until(async () => (await parts())?.before === original.before, 'backspace next to the image only removes text');
  await mouseClick(action('撤销'));
  await until(async () => (await parts())?.before === left.before, 'undo restores the adjacent text without changing the image');
  await mouseClick(action('重做'));
  await until(async () => (await parts())?.before === original.before, 'redo merely removes the adjacent text');
  await mouseClick(action('撤销'));
  await until(async () => (await parts())?.before === left.before, 'restore the left edit for the roundtrip');
  await selectPicture();
  await press('ArrowRight', 'ArrowRight', 39);
  assert.equal((await cursor()).id, original.id);
  await typing('右');
  const final = await until(async () => {
    const current = await parts();
    return current.after === '右' + original.after && current;
  }, 'typing from the right edge inserts after the same drawing');
  assert.equal(final.before, left.before);
  await selectPicture();
  await press('Delete', 'Delete', 46);
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(picture)})`), 'Delete explicitly selected picture');
  await mouseClick(action('撤销'));
  await observe(picture);
  assert.deepEqual(await parts(), final);
  await mouseClick(action('重做'));
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(picture)})`), 'redo removes the explicitly selected picture only');
  await mouseClick(action('撤销'));
  await observe(picture);
  await saveDocument();
  const savedPictures = unzipSync(readFileSync(pictureFile));
  const xml = strFromU8(savedPictures['word/document.xml']);
  assert.match(xml, /左<\/w:t>[\s\S]*?<wp:inline\b[\s\S]*?<wp:docPr id="1"[\s\S]*?<\/wp:inline>[\s\S]*?<w:t[^>]*>右/u);
  assert.deepEqual(savedPictures['word/_rels/document.xml.rels'], pictureSource['word/_rels/document.xml.rels']);
  await reopenSavedOffice(pictures, picture);
  assert.deepEqual(await parts(), final);
  await shot('docx-inline-picture-neighboring-edit-reopened');
  record('paper-inline-picture', pictures, { fixture: pictures, original, left, final });
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await selectPicture();
  await press('Delete', 'Delete', 46);
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(picture)})`), 'remove the selected image from the reopened native document');
  await saveDocument();
  const withoutPicture = unzipSync(readFileSync(pictureFile));
  assert.doesNotMatch(strFromU8(withoutPicture['word/document.xml']), /<wp:docPr id="1"/u);
  assert.match(strFromU8(withoutPicture['word/document.xml']), /<wp:docPr id="2"/u);
  const owner = paper + ' p[data-paragraph=' + JSON.stringify(original.id) + ']';
  await reopenSavedOffice(pictures, owner);
  await expect(owner, final.before + final.after);
  assert.ok(await evaluate(`!document.querySelector(${JSON.stringify(picture)})`));
  await shot('docx-inline-picture-deletion-reopened');
  if (context.savedChecklistSamples) copyFileSync(pictureFile, join(context.savedChecklistSamples, 'docx-native-inline-deletion-reopened.docx'));
  await toggleMax(false);

  await scenario(fields);
  const findParagraph = content => evaluate(`[...document.querySelectorAll('.office-page p[data-paragraph]')]
    .find(p => p.textContent.includes(${JSON.stringify(content)}))?.dataset.paragraph`);
  const fieldId = await until(() => findParagraph('交叉引用'), 'locate the authored cross-reference on paper');
  const noteId = await until(() => findParagraph('平均值用于汇总'), 'locate the paragraph with a footnote citation');
  const selector = id => paper + ' p[data-paragraph=' + JSON.stringify(id) + ']';
  const data = [];
  const initial = (await status()).cursor;
  for (const id of [fieldId, noteId]) {
    const p = selector(id);
    const originalText = await text(p);
    await clickGlyph(p, 2);
    const at = await cursor();
    assert.equal(at.id, id);
    await typing('校验');
    const altered = originalText.slice(0, at.offset) + '校验' + originalText.slice(at.offset);
    await expect(p, altered);
    await mouseClick(action('撤销'));
    await expect(p, originalText);
    await mouseClick(action('重做'));
    await expect(p, altered);
    data.push({ id, altered, originalText, at });
  }
  assert.equal((await status()).cursor, initial + 2);
  const fieldsFile = join(project, fields);
  const before = unzipSync(readFileSync(fieldsFile));
  await saveDocument();
  const saved = unzipSync(readFileSync(fieldsFile));
  const authored = strFromU8(saved['word/document.xml']);
  assert.match(authored, /<w:fldSimple\b[^>]*\bREF\b/u);
  assert.match(authored, /<w:footnoteReference\b[^>]*w:id=/u);
  for (const name of ['word/footnotes.xml', 'word/_rels/document.xml.rels']) assert.deepEqual(saved[name], before[name]);
  await reopenSavedOffice(fields, selector(fieldId));
  for (const item of data) await expect(selector(item.id), item.altered);
  await shot('docx-field-and-footnote-neighboring-edit-reopened');
  record('paper-inline-fields-and-notes', fields, { fixture: fields, results: data });
  passed('DOCX-074-picture-to-adjacent-caret-and-explicit-delete', 'DOCX-097-edit-around-pictures-fields-and-footnotes');
}

export async function checkDocxPaperInlineRanges(context) {
  const [pictures, fields, comments] = paperInlineRangeFixtures;
  const { call, evaluate, project, reopenSavedOffice, resize, saveDocument, shot, toggleMax, until, ui, passed } = context;
  const { scenario, clickGlyph, expect, press, typing, text, status, history, record } = driver(context);
  const pointer = (type, at, buttons) => call('Input.dispatchMouseEvent', { type, ...at, buttons,
    button: type === 'mouseMoved' && !buttons ? 'none' : 'left', ...(type === 'mouseMoved' ? {} : { clickCount: 1 }) });
  const actualText = () => evaluate('getSelection().toString()');
  const objectRange = async selector => {
    const at = await evaluate(`(() => {
      const object = ${ui(selector)};
      object.scrollIntoView({ block: 'center' });
      const paragraph = object.closest('p[data-paragraph]');
      const before = new Range();
      before.selectNodeContents(paragraph);
      before.setEndBefore(object);
      const after = new Range();
      after.selectNodeContents(paragraph);
      after.setStartAfter(object);
      const from = before.toString().length - 3;
      const to = before.toString().length + object.textContent.length + 3;
      return from >= 0 && after.toString().length >= 3 ? { id: paragraph.dataset.paragraph, from, to } : undefined;
    })()`);
    assert.ok(at);
    const paragraph = paper + ' p[data-paragraph=' + JSON.stringify(at.id) + ']';
    const from = await clickGlyph(paragraph, at.from);
    const to = await clickGlyph(paragraph, at.to);
    await pointer('mousePressed', from, 1);
    await pointer('mouseMoved', to, 1);
    await pointer('mouseReleased', to, 0);
    const state = await evaluate(`(() => {
      const selection = getSelection();
      return { text: selection.toString(), crosses: selection.getRangeAt(0).intersectsNode(${ui(selector)}),
        start: selection.anchorOffset, end: selection.focusOffset };
    })()`);
    assert.equal(state.crosses, true, JSON.stringify({ from, to, state }));
    return { ...at, selection: await actualText() };
  };
  await resize(1500, 950);
  await scenario(pictures);
  const picture = paper + ' [data-word-picture="1"]';
  const untouched = readFileSync(join(project, pictures));
  const start = await status();
  const imageRange = await objectRange(picture);
  await press('Delete', 'Delete', 46);
  const deniedImage = await until(() => evaluate(`${ui('#notice')}?.textContent`), 'deleting through the picture is rejected as a text edit');
  assert.match(deniedImage, /select the text beside|object|对象/iu);
  assert.equal((await status()).cursor, start.cursor);
  assert.equal(await actualText(), imageRange.selection);
  assert.deepEqual(readFileSync(join(project, pictures)), untouched);

  await toggleMax(false);
  await scenario(fields);
  const field = await evaluate(`[...document.querySelectorAll('.office-page [data-word-field-id]')].find(node => {
    const p = node.closest('p[data-word-paragraph], p[data-paragraph]');
    if (!p || !node.textContent.trim() || p.closest('.word-page-story')) return false;
    const before = new Range(), after = new Range();
    before.selectNodeContents(p); before.setEndBefore(node);
    after.selectNodeContents(p); after.setStartAfter(node);
    return before.toString().length >= 3 && after.toString().length >= 3;
  })?.dataset.wordFieldId`);
  assert.ok(field);
  const fieldNode = paper + ' [data-word-field-id=' + JSON.stringify(field) + ']';
  const protectedFieldText = await text(fieldNode);
  const fieldRange = await objectRange(fieldNode);
  const fieldStatus = await status();
  await evaluate(`(() => {
    window.fieldRangeNotices = [];
    const notice = ${ui('#notice')};
    new MutationObserver(() => { if (notice.textContent) window.fieldRangeNotices.push(notice.textContent) })
      .observe(notice, { childList: true, subtree: true, characterData: true });
  })()`);
  await typing('更换');
  const deniedField = await until(() => evaluate('window.fieldRangeNotices.at(-1)'), 'editing through the native field is refused by its text route');
  assert.match(deniedField, /select the text beside|object|对象/iu);
  assert.equal((await status()).cursor, fieldStatus.cursor);
  assert.equal(await actualText(), fieldRange.selection);
  assert.equal(await text(fieldNode), protectedFieldText);

  await toggleMax(false);
  await scenario(comments);
  const line = paper + ' p[data-paragraph="word:para:2700010B"]';
  const original = await text(line);
  const bytes = () => unzipSync(readFileSync(join(project, comments)));
  const before = bytes();
  const begin = original.indexOf('e the');
  assert.ok(begin >= 0);
  const cut = 'e the';
  const replacement = 'e this';
  const from = await clickGlyph(line, begin);
  const to = await clickGlyph(line, begin + cut.length);
  await pointer('mousePressed', from, 1);
  await pointer('mouseMoved', to, 1);
  await pointer('mouseReleased', to, 0);
  assert.equal(await actualText(), cut);
  await typing(replacement);
  const updated = original.slice(0, begin) + replacement + original.slice(begin + cut.length);
  await expect(line, updated).catch(async error => {
    console.error({ content: await text(line), expected: updated,
      notice: await evaluate(`${ui('#notice')}?.textContent`), selection: await actualText() });
    throw error;
  });
  await history('撤销');
  await expect(line, original);
  await history('重做');
  await expect(line, updated);
  await saveDocument();
  const after = bytes();
  const anchors = archive => {
    const xml = strFromU8(archive['word/document.xml']);
    const p = xml.match(/<w:p\b[^>]*w14:paraId="2700010B"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
    return p?.match(/<w:(?:commentRangeStart|commentRangeEnd|commentReference)\b[^>]*>/gu);
  };
  assert.equal(anchors(before)?.length, 3);
  assert.deepEqual(anchors(after), anchors(before));
  for (const part of Object.keys(before).filter(name => name.startsWith('word/comment'))) assert.deepEqual(after[part], before[part]);
  await reopenSavedOffice(comments, line);
  await expect(line, updated);
  await shot('docx-comment-range-replacement-reopened');
  record('paper-inline-region-boundaries', comments, { imageRange, deniedImage, fieldRange, deniedField, updated, anchors: anchors(after) });
  passed('DOCX-097-protected-atoms-and-editable-comment-anchors');
}

export async function checkDocxPaperContentWidgets(context) {
  const [fixture, dropdown] = paperContentWidgetFixtures;
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, toggleMax, project, passed, until } = context;
  const { scenario, observe, clickGlyph, press, typing, cursor, status, expect, text, record } = driver(context);
  const field = name => paper + ' [data-word-fill-control][aria-label=' + JSON.stringify(name) + ']';
  const controlSelector = async selector => {
    await observe(selector);
    const id = await evaluate(`document.querySelector(${JSON.stringify(selector)}).dataset.wordControlId`);
    return paper + ' [data-word-control-id=' + JSON.stringify(id) + ']';
  };
  const permit = field('Permit number');
  const rich = field('Operator instructions');
  const combo = field('Release decision');
  const date = field('Reviewed date');
  const check = field('Isolation gate');
  const dateInput = '.word-date-picker input[type=date]';
  const item = caption => '[role=menuitemradio][aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
  const shown = async selector => {
    await evaluate(`document.querySelector(${JSON.stringify(selector)}).scrollIntoView({ block: 'center' })`);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  await resize(1520, 1000);
  await scenario(fixture);
  const controls = await Promise.all([permit, rich, combo, date, check].map(controlSelector));
  const start = (await status()).cursor;
  const plainText = await text(permit);
  const richText = await text(rich);
  const oldDate = await text(date);
  const oldChoice = await text(combo);
  const oldCheck = await text(check);
  await clickGlyph(permit, 3);
  const permitCaret = await cursor();
  const permitId = await evaluate(`document.querySelector(${JSON.stringify(permit)}).dataset.paragraph`);
  assert.equal(permitCaret.id, permitId);
  const split = plainText.slice(0, permitCaret.offset);
  const tail = plainText.slice(permitCaret.offset);
  const multiline = split + 'Second line' + tail;
  const plainControl = await evaluate(`document.querySelector(${JSON.stringify(permit)}).outerHTML.slice(0, 600)`);
  await evaluate(`(() => {
    window.controlTrace = [];
    for (const name of ['keydown', 'beforeinput']) {
      document.querySelector('.document-body').addEventListener(name, event => controlTrace.push([name, event.key, event.inputType,
        event.target.nodeName, event.target.getAttribute('aria-label')]), true);
    }
    const notice = document.querySelector('#notice');
    new MutationObserver(() => { if (notice.textContent) controlTrace.push(notice.textContent); }).observe(notice, { childList: true });
  })()`);
  await press('Enter', 'Enter', 13);
  await until(async () => (await status()).cursor === start + 1, 'Enter records a line break inside the multiline plain-text control')
    .catch(async error => {
      console.error({ plainControl, caret: permitCaret, trace: await evaluate('window.controlTrace') });
      throw error;
    });
  const hasBreak = selector => evaluate(`Boolean(document.querySelector(${JSON.stringify(selector)}).querySelector('[data-word-soft-break],br'))`);
  try { await until(() => hasBreak(permit), 'the multiline control paints the new line break') }
  catch (error) {
    console.error(await evaluate(`document.querySelector(${JSON.stringify(permit)}).outerHTML`));
    throw error;
  }
  await typing('Second line');
  await until(async () => (await text(permit)).replaceAll('\n', '') === multiline, 'the inserted text stays within the multiline control');
  assert.ok(await hasBreak(permit));
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(permit)}).getAttribute('aria-multiline')`), 'true');
  await mouseClick(action('撤销'));
  await until(async () => (await text(permit)).replaceAll('\n', '') === plainText, 'undo changes the control text only');
  await mouseClick(action('撤销'));
  await until(async () => !(await hasBreak(permit)), 'undo removes the soft line break within the plain-text control');
  await mouseClick(action('重做'));
  await until(() => hasBreak(permit), 'redo restores the authorized multiline state');
  await mouseClick(action('重做'));
  await until(async () => (await text(permit)).replaceAll('\n', '') === multiline, 'redo restores the input on the continuation line');

  await clickGlyph(rich, 5);
  const at = await cursor();
  await typing('富文本');
  const formatted = richText.slice(0, at.offset) + '富文本' + richText.slice(at.offset);
  await expect(rich, formatted);
  const richItalic = selector => evaluate(`[...document.querySelector(${JSON.stringify(selector)}).querySelectorAll('span')]
    .some(run => run.textContent === '富文本' && getComputedStyle(run).fontStyle === 'italic' && getComputedStyle(run).fontWeight === '700')`);
  for (let index = 0; index < 3; index++) await press('ArrowLeft', 'ArrowLeft', 37, 8);
  assert.equal(await evaluate('getSelection().toString()'), '富文本');
  await press('i', 'KeyI', 73, process.platform === 'darwin' ? 4 : 2);
  await until(() => richItalic(rich), 'rich text keeps its original bold formatting and applies italic to the new selection');
  await mouseClick(action('撤销'));
  await until(async () => !(await richItalic(rich)), 'undo restores the rich control selection format');
  await mouseClick(action('撤销'));
  await expect(rich, richText);
  await mouseClick(action('重做'));
  await expect(rich, formatted);
  await mouseClick(action('重做'));
  await until(() => richItalic(rich), 'redo restores the rich control formatting');

  await shown(combo);
  await mouseClick(combo);
  await observe(item('Hold'));
  await press('Escape', 'Escape', 27);
  await expect(combo, oldChoice);
  await mouseClick(combo);
  await mouseClick(item('Hold'));
  await expect(combo, 'Hold');
  await shown(date);
  await mouseClick(date);
  await observe(dateInput);
  const oldDateValue = await evaluate(`document.querySelector(${JSON.stringify(dateInput)}).value`);
  const segment = await evaluate(`(() => {
    const rect = document.querySelector(${JSON.stringify(dateInput)}).getBoundingClientRect();
    return { x: rect.left + 14, y: rect.top + rect.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...segment, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...segment, button: 'left', clickCount: 1 });
  await press('ArrowUp', 'ArrowUp', 38);
  const changedDate = await until(async () => {
    const shownDate = await text(date);
    return shownDate !== oldDate && shownDate;
  }, 'the actual date input changes the rendered date in the control');
  assert.match(changedDate, /^\d{2} [A-Za-z]{3} \d{4}$/u);
  await shown(check);
  await mouseClick(check);
  const checked = await until(async () => {
    const marker = await text(check);
    return marker !== oldCheck && marker;
  }, 'click toggles the authored checkbox glyph');
  for (const [selector, prior] of [[check, oldCheck], [date, oldDate], [combo, oldChoice]]) {
    await mouseClick(action('撤销'));
    await expect(selector, prior);
  }
  for (const [selector, value] of [[combo, 'Hold'], [date, changedDate], [check, checked]]) {
    await mouseClick(action('重做'));
    await expect(selector, value);
  }
  assert.equal((await status()).cursor, start + 7);
  assert.ok(await evaluate(`[...document.querySelectorAll('.word-paper-control')]
    .some(node => node.textContent === 'M. Adebayo' && !node.hasAttribute('data-word-fill-control') && !node.isContentEditable)`));
  await saveDocument();
  const native = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(native, /<w:id w:val="3902"\/>[\s\S]*?<w:br\/>[\s\S]*?Second line/u);
  assert.match(native, /<w:id w:val="3904"\/><w:comboBox w:lastValue="hold"/u);
  assert.match(native, /<w:id w:val="3906"\/>[\s\S]*?<w:b\/>[\s\S]*?<w:i\/>[\s\S]*?富文本/u);
  assert.doesNotMatch(native, new RegExp('w:fullDate="' + oldDateValue, 'u'));
  assert.match(native, /<w:date w:fullDate="\d{4}-\d\d-\d\dT09:30:00Z"><w:dateFormat w:val="dd MMM yyyy"/u);
  await reopenSavedOffice(fixture, controls[0]);
  assert.equal((await text(controls[0])).replaceAll('\n', ''), multiline);
  assert.ok(await hasBreak(controls[0]));
  for (const [selector, wanted] of controls.slice(1).map((selector, i) => [selector, [formatted, 'Hold', changedDate, checked][i]])) {
    await expect(selector, wanted);
  }
  assert.ok(await richItalic(controls[1]));
  await shot('docx-paper-content-control-widgets-reopened');
  record('paper-content-widgets', fixture, { fixture, plainText, formatted, oldChoice, oldDate, changedDate, checked, controls });
  await toggleMax(false);

  await scenario(dropdown);
  const outcome = field('Inspection outcome');
  const result = await controlSelector(outcome);
  const previous = await text(outcome);
  await shown(outcome);
  await mouseClick(outcome);
  const alternate = await evaluate(`document.querySelector('[role=menu] [role=menuitemradio][aria-checked=false]')?.getAttribute('aria-label')`);
  assert.ok(alternate && alternate !== previous);
  await mouseClick(item(alternate));
  await expect(outcome, alternate);
  await mouseClick(action('撤销'));
  await expect(outcome, previous);
  await mouseClick(action('重做'));
  await expect(outcome, alternate);
  await saveDocument();
  const dropdownXml = strFromU8(unzipSync(readFileSync(join(project, dropdown)))['word/document.xml']);
  assert.match(dropdownXml, /<w:dropDownList\b[^>]*w:lastValue="(?!continue")[^"]+"/u);
  await reopenSavedOffice(dropdown, result);
  await expect(result, alternate);
  await shot('docx-paper-native-dropdown-reopened');
  record('paper-dropdown', dropdown, { fixture: dropdown, previous, alternate });
  passed('DOCX-046-date-dropdown-and-checkbox-roundtrip', 'DOCX-098-rich-and-multiline-controls-roundtrip');
}

export async function checkDocxPaperPlaceholder(context) {
  const [fixture] = paperPlaceholderFixtures;
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed } = context;
  const { scenario, observe, clickGlyph, press, typing, cursor, status, expect, record } = driver(context);
  const control = paper + ' [data-word-fill-control][aria-label="Required entry"]';
  const placeholder = 'Type a location here';
  const entered = 'West intake';
  await resize(1300, 850);
  await scenario(fixture);
  await observe(control);
  assert.equal(await evaluate(`document.querySelector(${JSON.stringify(control)}).getAttribute('aria-multiline')`), 'false');
  await clickGlyph(control, 7);
  const before = (await status()).cursor;
  const position = await cursor();
  await press('Enter', 'Enter', 13);
  await expect(control, placeholder);
  assert.equal((await status()).cursor, before);
  await typing(entered);
  await expect(control, entered);
  await mouseClick(action('撤销'));
  await expect(control, placeholder);
  await mouseClick(action('重做'));
  await expect(control, entered);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(join(project, fixture)))['word/document.xml']);
  assert.match(xml, /<w:id w:val="901211"\/><w:text\/>[\s\S]*?West intake/u);
  assert.doesNotMatch(xml, /showingPlcHdr|Type a location here/u);
  await reopenSavedOffice(fixture, '.word-paper-control');
  await expect(paper + ' .word-paper-control', entered);
  await shot('docx-paper-placeholder-based-value-reopened');
  record('paper-placeholder', fixture, { fixture, position, before, placeholder, entered });
  passed('DOCX-098-placeholder-and-single-line-rule-roundtrip');
}

export async function checkDocxPaperPermissions(context) {
  const [fixture] = paperPermissionFixtures;
  const { call, evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until, activeDocument, host } = context;
  const { scenario, status, expect, typing, record } = driver(context);
  await resize(1500, 940);
  await scenario(fixture);
  const line = await evaluate(`(() => {
    const p = [...document.querySelectorAll('.office-page [data-paragraph]')].find(p => p.textContent.startsWith('Protected text.'));
    return { id: p.dataset.paragraph, text: p.textContent };
  })()`);
  const selector = paper + ' p[data-paragraph=' + JSON.stringify(line.id) + ']';
  const from = line.text.indexOf('Flow');
  const to = line.text.indexOf('. Locked tail.');
  const select = async (start, end) => {
    const points = await evaluate(`(() => {
      const p = document.querySelector(${JSON.stringify(selector)});
      p.scrollIntoView({block:'center'});
      function point(offset) {
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          if (offset > walker.currentNode.length) { offset -= walker.currentNode.length; continue }
          const r = new Range();
          r.setStart(walker.currentNode, offset);
          r.collapse(true);
          const b = r.getBoundingClientRect();
          return { x: b.left + .1, y: b.top + b.height / 2 };
        }
      }
      return [point(${start}), point(${end})];
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...points[0], button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...points[1], button: 'left', buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...points[1], button: 'left', clickCount: 1 });
    assert.equal(await evaluate('getSelection().toString()'), line.text.slice(start, end));
  };
  await select(from, to);
  await mouseClick(ribbon + ' [role=tab][aria-label="审阅"]');
  await mouseClick(action('允许编辑选区'));
  const snapshot = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
  const originalRange = await until(async () => (await snapshot()).editableRanges[0], 'the selected paper range becomes editable');
  assert.deepEqual([originalRange.start.offset, originalRange.end.offset], [from, to]);
  await until(() => evaluate('Boolean(document.querySelector(".tab[data-active=true] .tab-dirty:not([hidden])"))'),
    'the workbench displays the permission range edit');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  await mouseClick(action('设置保护'));
  const form = '.form-popover';
  await until(() => evaluate(`document.querySelector(${JSON.stringify(form + ' select')})?.value === 'readOnly'`),
    'the protection form shows the read-only option');
  await evaluate(`(() => {
    window.permissionTrace = [];
    document.querySelector('.form-popover form').addEventListener('submit', () => permissionTrace.push('submit'), true);
    const notice = document.querySelector('#notice');
    new MutationObserver(() => { if (notice.textContent) permissionTrace.push(notice.textContent); }).observe(notice, { childList: true });
    return Promise.allSettled(document.querySelector('.form-popover').getAnimations().map(animation => animation.finished));
  })()`);
  await mouseClick(form + ' button[type=submit]');
  await until(async () => (await snapshot()).settings.documentProtection?.enforcement, 'the native document records protection')
    .catch(async error => {
      console.error({ native: (await snapshot()).settings.documentProtection,
        form: await evaluate('document.querySelector(".form-popover")?.outerHTML.slice(0, 700)'),
        trace: await evaluate('window.permissionTrace') });
      throw error;
    });
  const before = await status();
  await select(from - 2, to);
  const rejected = await evaluate('getSelection().toString()');
  await typing('越过许可');
  await until(() => evaluate('document.querySelector("#notice")?.textContent.includes("超出了允许编辑的区间")'),
    'the editor reports the rejected cross-boundary input');
  assert.equal(await evaluate('getSelection().toString()'), rejected);
  await expect(selector, line.text);
  assert.equal((await status()).cursor, before.cursor);
  const returnPoint = await evaluate(`(() => {
    const paragraph = document.querySelector(${JSON.stringify(selector)});
    const rect = paragraph.getBoundingClientRect();
    return { x: rect.left + 3, y: rect.top + rect.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...returnPoint, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...returnPoint, button: 'left', clickCount: 1 });
  assert.equal(await evaluate('getSelection().isCollapsed'), true);
  await select(from, to);
  const entered = 'Visible entry';
  const expected = line.text.slice(0, from) + entered + line.text.slice(to);
  await typing(entered);
  await expect(selector, expected);
  await mouseClick(action('撤销'));
  await expect(selector, line.text);
  await mouseClick(action('重做'));
  await expect(selector, expected);
  const final = (await snapshot()).editableRanges[0];
  assert.equal(final.end.offset, from + entered.length);
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  const xml = strFromU8(archive['word/document.xml']);
  assert.match(xml, /<w:permStart\b[^>]*w:edGrp="everyone"[\s\S]*?Visible entry[\s\S]*?<w:permEnd\b/u);
  assert.match(strFromU8(archive['word/settings.xml']), /w:edit="readOnly"/u);
  await reopenSavedOffice(fixture, selector);
  await expect(selector, expected);
  assert.deepEqual((await snapshot()).editableRanges[0], final);
  await shot('docx-paper-protection-boundary-reopened');
  record('paper-permission', fixture, { fixture, originalRange, rejected, expected, final });
  passed('DOCX-093-protected-range-boundary', 'DOCX-UI-029-rejected-paper-edit-rolls-back');
}

export async function checkDocxPaperTrackedEditing(context) {
  const [fixture] = paperReviewNavigationFixtures;
  const { evaluate, call, mouseClick, resize, shot, saveDocument, reopenSavedOffice, project, passed, until, host, activeDocument } = context;
  const { scenario, clickGlyph, press, typing, observe, history, status, record } = driver(context);
  const view = '.document-body';
  const current = () => (async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word)();
  const lineWith = async prefix => {
    const id = await evaluate(`Array.from(document.querySelectorAll('.document-body p[data-word-paper-text]'))
      .find(node => node.textContent.startsWith(${JSON.stringify(prefix)}))?.dataset.paragraph`);
    assert.ok(id, prefix);
    return view + ' [data-paragraph=' + JSON.stringify(id) + ']';
  };
  const selected = () => evaluate('getSelection().toString()');
  await resize(1510, 950);
  await scenario(fixture);
  const original = await current();
  const oldIds = new Set(original.revisions.map(item => item.id));
  const fresh = async type => (await current()).revisions.find(item => item.type === type && !oldIds.has(item.id));
  const marker = id => '[data-word-revision=' + JSON.stringify(id) + '][data-word-revision-visible="true"]';
  const review = ribbon + ' [role=tab][aria-label="审阅"]';
  await mouseClick(review);
  await mouseClick(action('修订') + '[aria-pressed="false"]');
  await until(async () => (await current()).trackChanges && await evaluate('Boolean(document.querySelector('
    + JSON.stringify(action('修订') + '[aria-pressed="true"]') + '))'), 'change tracking is active');
  const baseline = (await status()).cursor;
  const changed = [];
  const confirm = async (type, expected) => {
    const revision = await until(() => fresh(type), 'native ' + type + ' revision appears').catch(async error => {
      console.error({ type, expected, revisions: (await current()).revisions.filter(item => !oldIds.has(item.id)),
        selection: await selected(), field: await evaluate('document.activeElement?.outerHTML.slice(0, 260)'),
        notice: await evaluate('document.querySelector("#notice")?.innerText') });
      throw error;
    });
    assert.ok(revision.author);
    if (type === 'run-format') {
      const block = (await current()).blocks.find(item => item.id === revision.paragraphId);
      assert.ok(block?.runs.some(run => run.text === expected && run.italic === true));
    } else assert.equal(revision.text, expected);
    await observe(marker(revision.id));
    const shown = await evaluate(`(() => {
      const node = document.querySelector(${JSON.stringify(marker(revision.id))});
      const style = getComputedStyle(node);
      return { color: style.color, decoration: style.textDecorationLine, title: node.title };
    })()`);
    assert.ok(shown.title.includes(revision.author));
    if (type === 'insert' || type === 'delete') assert.match(shown.decoration, type === 'insert' ? /underline/u : /line-through/u);
    await history('撤销');
    await until(async () => !await fresh(type), 'undo removes the new ' + type + ' revision');
    await until(() => evaluate(`!document.querySelector(${JSON.stringify(marker(revision.id))})`), 'undo also removes the paper mark');
    await history('重做');
    await until(async () => (await fresh(type))?.id === revision.id, 'redo restores the same ' + type + ' revision');
    await observe(marker(revision.id));
    changed.push({ ...revision, shown });
  };
  const insert = await lineWith('Log each verified reading.');
  await clickGlyph(insert, 'Log each verified reading'.length);
  await typing(' daily');
  await confirm('insert', ' daily');

  const remove = await lineWith('The shift lead signs the retained');
  await clickGlyph(remove, 'The shift lead signs the re'.length, [1, 2]);
  await until(async () => await selected() === 'retained', 'double-click selects the actual word for tracked deletion');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8,
    commands: ['deleteBackward'] });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8 });
  await confirm('delete', 'retained');

  const format = await lineWith('Use the current register');
  await clickGlyph(format, 'Use the cu'.length, [1, 2]);
  await until(async () => await selected() === 'current', 'double-click selects the actual word for tracked formatting');
  await press('i', 'KeyI', 73, process.platform === 'darwin' ? 4 : 2);
  await confirm('run-format', 'current');
  assert.equal((await status()).cursor, baseline + 3);
  const refocus = await lineWith('Return the completed register');
  await clickGlyph(refocus, 'Return the co'.length, [1, 2]);
  const selection = await selected();
  assert.equal(selection, 'completed');
  const switchTo = async (label, mode) => {
    const control = await evaluate(`[...document.querySelectorAll('button[aria-label="修订显示"]')].find(button => !button.disabled && button.getClientRects().length)
      ?.closest('.document-reading-controls') ? '.document-reading-controls' : '.document-ribbon'`);
    await mouseClick(control + ' button[aria-label="修订显示"]');
    await mouseClick('[role=menuitem][aria-label=' + JSON.stringify(label) + ']');
    await observe(view + '[data-word-review-mode=' + JSON.stringify(mode) + ']');
    await until(async () => await selected() === selection, 'display ' + mode + ' preserves the same unaffected logical range');
  };
  await switchTo('最终稿', 'final');
  await switchTo('原稿', 'original');
  await switchTo('标记视图', 'markup');
  await shot('docx-tracked-native-selection-restored');
  await saveDocument();
  const archive = unzipSync(readFileSync(join(project, fixture)));
  const part = strFromU8(archive['word/document.xml']);
  for (const [type, element] of [['insert', 'ins'], ['delete', 'del'], ['run-format', 'rPrChange']]) {
    const id = changed.find(item => item.type === type).id;
    assert.match(part, new RegExp('<w:' + element + '\\b[^>]*w:id="' + id + '"', 'u'));
  }
  await reopenSavedOffice(fixture, '.office-page');
  for (const { id } of changed) await observe(marker(id));
  await shot('docx-tracked-native-operations-reopened');
  record('paper-live-revisions', fixture, { fixture, changed, selection });
  passed('DOCX-091-paper-tracked-insert-delete-format-and-view-selection');
}

export async function checkDocxPaperReviewNavigation(context) {
  const { evaluate, mouseClick, resize, shot, saveDocument, reopenSavedOffice, toggleMax, project, passed, until } = context;
  const { scenario, observe, status, record } = driver(context);
  const [revisions, comments] = paperReviewNavigationFixtures;
  const review = '[role=tab][aria-label="审阅"]';
  const located = '[data-word-revision-located]';
  const previous = action('上一条修订'), next = action('下一条修订');
  const disabled = control => evaluate(`document.querySelector(${JSON.stringify(control)})?.disabled`);
  const projection = () => evaluate(`(() => {
    const mark = document.querySelector(${JSON.stringify(located)});
    if (!mark) return;
    const view = document.querySelector('.document-body').getBoundingClientRect();
    const point = mark.getBoundingClientRect();
    return { id: mark.dataset.wordRevision, text: getSelection().toString(), visible: point.bottom > view.top && point.top < view.bottom,
      page: Number(mark.closest('[data-document-page]').dataset.documentPage) };
  })()`);
  const paint = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const at = async id => {
    const current = await until(async () => {
      const mark = await projection();
      return mark?.id === id && mark.visible && mark;
    }, 'review navigation locates visible native change #' + id).catch(async error => {
      console.error({ expected: id, selected: await projection(), previous: await disabled(previous), next: await disabled(next) });
      throw error;
    });
    await paint();
    return current;
  };
  const clicked = async (control, prior) => {
    await mouseClick(control);
    const result = await until(async () => {
      const current = await projection();
      return current && prior !== current.id && current;
    }, 'the next revision receives its own focus');
    await paint();
    return result;
  };
  await resize(1536, 960);
  await scenario(revisions);
  await mouseClick(review);
  const source = unzipSync(readFileSync(join(project, revisions)));
  const initial = (await status()).cursor;
  await mouseClick(next);
  const first = await at('410');
  await until(() => disabled(previous), 'previous change is disabled at the beginning');
  await mouseClick(next);
  const second = await at('411');
  assert.notEqual(first.text, second.text);
  await mouseClick(previous);
  await at(first.id);
  const order = [first];
  while (!(await disabled(next)) && order.length < 24) order.push(await clicked(next, order.at(-1).id));
  assert.ok(await disabled(next));
  assert.ok(order.length > 3);
  assert.equal((await status()).cursor, initial);
  while (!(await disabled(previous))) await clicked(previous, (await projection()).id);
  await at(first.id);
  await mouseClick(action('接受修订'));
  await observe('.form-popover form');
  await mouseClick('.form-popover button[type=submit]');
  await at(second.id);
  assert.equal((await status()).cursor, initial + 1);
  await mouseClick(action('撤销'));
  const restored = await at(first.id);
  assert.equal(restored.text, first.text);
  await mouseClick(action('重做'));
  await at(second.id);
  await shot('docx-revision-navigation-after-accept');
  await saveDocument();
  const updated = unzipSync(readFileSync(join(project, revisions)));
  assert.deepEqual(updated['word/styles.xml'], source['word/styles.xml']);
  assert.doesNotMatch(strFromU8(updated['word/document.xml']), /<w:del[^>]*w:id="410"/u);
  assert.match(strFromU8(updated['word/document.xml']), /<w:ins[^>]*w:id="411"/u);
  await reopenSavedOffice(revisions, '.office-page');
  assert.equal(await evaluate(`Boolean(document.querySelector('[data-word-revision="410"]'))`), false);
  assert.equal(await evaluate(`Boolean(document.querySelector('[data-word-revision="411"]'))`), true);
  record('paper-revision-navigation', revisions, { fixture: revisions, order, restored });
  await toggleMax(false);

  await scenario(comments);
  await mouseClick(review);
  const ribbonNext = action('下一条批注');
  const ribbonPrevious = action('上一条批注');
  const commentFocus = () => evaluate(`document.querySelector('[data-word-comment-active="true"]')?.dataset.wordCommentThread`);
  await mouseClick(ribbonNext);
  const firstComment = await until(commentFocus, 'the first paper comment opens its card');
  await mouseClick(ribbonPrevious);
  const lastComment = await until(async () => {
    const selected = await commentFocus();
    return selected !== firstComment && selected;
  }, 'the previous comment from the first reaches the last comment');
  await mouseClick(ribbonNext);
  await until(async () => await commentFocus() === firstComment, 'the last comment cycles back to the first');
  await shot('docx-comment-navigation-first-card');
  record('paper-comment-navigation', undefined, { fixture: comments, firstComment, lastComment });
  passed('DOCX-092-review-navigation-boundaries-accept-history-and-comment-cycle');
}

export async function checkDocxPaperMacIme(context) {
  const { evaluate, call, mouseClick, desktopPid, until, shot, saveDocument, reopenSavedOffice, toggleMax, passed, project } = context;
  const { scenario, observe, clickGlyph, text, expect, typing, cursor, status, record } = driver(context);
  const helper = process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  assert.equal(process.platform, 'darwin');
  assert.ok(helper, 'Compile scripts/check-pdf-ime-macos.swift for the isolated macOS keyboard test');
  const events = () => evaluate('window.docxNativeImeCoverage');
  const prime = selector => evaluate(`(() => {
    const editor = document.querySelector('.document-body[data-word-paper-editor]');
    window.docxNativeImeCoverage = [];
    window.docxImeListener?.abort();
    window.docxImeListener = new AbortController();
    for (const type of ['keydown','compositionstart','compositionupdate','compositionend','beforeinput']) {
      editor.addEventListener(type, event => docxNativeImeCoverage.push({ type, key: event.key,
        trusted: event.isTrusted, composing: Boolean(event.isComposing), data: event.data,
        page: getSelection().focusNode?.parentElement?.closest('[data-document-page]')?.dataset.documentPage
      }), { signal: docxImeListener.signal, capture: true });
    }
    return { selected: getSelection().toString(), before: [...document.querySelectorAll(${JSON.stringify(selector)})].map(node => node.textContent).join('') };
  })()`);
  async function compose({ name, selector, change, confirm = 'confirm', keys = [], markedStyle, expectedCandidate = /^中文$/u }) {
    const starting = await prime(selector);
    const before = await status();
    const actions = [];
    let committed;
    await call('Page.bringToFront');
    await useMacInput(helper, desktopPid, async send => {
      await until(() => evaluate('document.hasFocus() && document.activeElement.matches(".document-body[data-word-paper-editor]")'), 'focus the native DOCX paper');
      await send('compose');
      await until(async () => (await events()).some(event => event.type === 'compositionupdate' && event.trusted && event.data),
        'macOS Pinyin paints marked text');
      assert.equal((await status()).cursor, before.cursor);
      if (markedStyle) {
        const style = await evaluate(`(() => {
          const node = document.querySelector(${JSON.stringify(selector)});
          const texts = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
          while (texts.nextNode()) if (/zhong ?wen/u.test(texts.currentNode.data)) {
            const style = getComputedStyle(texts.currentNode.parentElement);
            return [style.color, style.fontWeight];
          }
        })()`);
        assert.deepEqual(style, markedStyle, 'marked text inherits the rich run on the actual paper');
      }
      await shot('docx-native-pinyin-' + name + '-marked');
      await send('cancel');
      await expect(selector, starting.before);
      assert.equal(await evaluate('getSelection().toString()'), starting.selected);
      assert.equal((await status()).cursor, before.cursor);
      actions.push('Escape cancels without converting the selection into edited text');
      try {
        await send('compose');
        await until(async () => (await events()).filter(event => event.type === 'compositionstart' && event.trusted).length === 2,
          'macOS restarts composition from the restored selection');
        for (const key of keys) await send(key);
        assert.equal((await status()).cursor, before.cursor, 'moving among candidates stays within composition');
        await send(confirm);
        committed = await until(async () => {
          const trace = await events();
          const key = { confirm: ' ', confirmFirst: '1', confirmReturn: 'Enter' }[confirm];
          if (!trace.some(event => event.type === 'keydown' && event.key === key && event.trusted)) return;
          return trace.findLast(event => event.type === 'compositionend' && Boolean(event.data))?.data;
        }, 'macOS commits the Pinyin candidate');
      } finally {
        const focus = await evaluate(`({ active: document.activeElement?.nodeName, paper: document.activeElement?.hasAttribute('data-word-paper-editor'),
          selection: getSelection().focusNode?.nodeName, selectionOffset: getSelection().focusOffset })`);
        record('native-ime-' + name + '-events', undefined, { starting, focus, after: await cursor(), events: await events() });
      }
    });
    assert.match(committed, expectedCandidate, 'the platform produces the expected marked text');
    const expected = change(starting.before, committed, starting.selected);
    await expect(selector, expected);
    assert.equal((await status()).cursor, before.cursor + 1);
    await mouseClick(action('撤销'));
    await expect(selector, starting.before);
    await mouseClick(action('重做'));
    await expect(selector, expected);
    await shot('docx-native-pinyin-' + name + '-confirmed');
    return { name, initial: starting, committed, confirm, keys, expected, actions, events: await events() };
  }

  await scenario(empty);
  const first = paper + ' p[data-paragraph]';
  await observe(first);
  await mouseClick(first);
  const blank = await compose({ name: 'blank', selector: first, change: (_before, value) => value });
  await saveDocument();
  await reopenSavedOffice(empty, 'p[data-paragraph]');
  await expect(first, blank.expected);
  record('native-ime-blank', empty, blank);
  await toggleMax(false);

  await scenario(tableIme);
  const id = await evaluate(`[...document.querySelectorAll('.document-body td[data-word-cell] p[data-word-paper-text]')]
    .find(node => /^[A-Za-z]{4}/u.test(node.textContent)).dataset.paragraph`);
  const cell = paper + ' td p[data-paragraph=' + JSON.stringify(id) + ']';
  await clickGlyph(cell, 2);
  const table = await compose({ name: 'cell', selector: cell, confirm: 'confirmFirst',
    change: (before, value) => before.slice(0, 2) + value + before.slice(2) });
  await saveDocument();
  await reopenSavedOffice(tableIme, 'table[data-word-table]');
  await expect(cell, table.expected);
  record('native-ime-cell', tableIme, table);
  await toggleMax(false);

  const controlFixture = paperContentWidgetFixtures[0];
  await scenario(controlFixture);
  const richControl = paper + ' [data-word-fill-control][aria-label="Operator instructions"]';
  await observe(richControl);
  const controlOwner = await evaluate(`document.querySelector(${JSON.stringify(richControl)}).dataset.wordControlId`);
  const control = paper + ' [data-word-control-id=' + JSON.stringify(controlOwner) + ']';
  const originalControl = unzipSync(readFileSync(join(project, controlFixture)));
  await clickGlyph(richControl, 5);
  const controlCaret = await cursor();
  assert.equal(controlCaret.id, 'word:control:' + controlOwner);
  assert.equal(controlCaret.offset, 5);
  const controlResult = await compose({ name: 'rich-content-control', selector: control, confirm: 'confirmFirst',
    change: (before, value) => before.slice(0, controlCaret.offset) + value + before.slice(controlCaret.offset) });
  await saveDocument();
  const changedControl = unzipSync(readFileSync(join(project, controlFixture)));
  assert.match(strFromU8(changedControl['word/document.xml']), /Operator instructions(?:(?!<\/w:sdt>)[\s\S])*?中文/u);
  for (const part of ['word/styles.xml', 'word/_rels/document.xml.rels']) assert.deepEqual(changedControl[part], originalControl[part]);
  await reopenSavedOffice(controlFixture, control);
  await expect(control, controlResult.expected);
  await shot('docx-native-pinyin-rich-control-reopened');
  record('native-ime-rich-content-control', controlFixture, { ...controlResult, controlCaret });
  await toggleMax(false);

  await scenario(linkedBoxes);
  const firstBox = paper + ' [data-text-box-story="7"][data-text-box-sequence="0"]';
  const continuedBox = paper + ' [data-text-box-story="7"][data-text-box-sequence="1"]';
  const sourceText = await text(firstBox);
  const sourceBox = unzipSync(readFileSync(join(project, linkedBoxes)));
  const continuationId = await evaluate(`[...document.querySelectorAll(${JSON.stringify(continuedBox + ' [data-paragraph]')})]
    .find(node => node.textContent.length >= 8).dataset.paragraph`);
  const inBox = continuedBox + ' [data-paragraph=' + JSON.stringify(continuationId) + ']';
  await clickGlyph(inBox, 6);
  const boxCaret = await cursor();
  assert.equal(boxCaret.id, continuationId);
  const continuedResult = await compose({ name: 'linked-text-box', selector: inBox, confirm: 'confirmFirst',
    change: (before, value) => before.slice(0, 6) + value + before.slice(6) });
  assert.equal(await text(firstBox), sourceText);
  await saveDocument();
  const changedBox = unzipSync(readFileSync(join(project, linkedBoxes)));
  const boxXml = strFromU8(changedBox['word/document.xml']);
  assert.match(boxXml, /<wps:txbx id="7">[\s\S]*?中文[\s\S]*?<\/wps:txbx>/u);
  assert.match(boxXml, /<wps:linkedTxbx id="7" seq="1"\s*\/>/u);
  for (const part of ['word/styles.xml','word/_rels/document.xml.rels']) assert.deepEqual(changedBox[part], sourceBox[part]);
  await reopenSavedOffice(linkedBoxes, continuedBox);
  assert.ok((await text(continuedBox)).includes(continuedResult.expected));
  assert.equal(await text(firstBox), sourceText);
  await shot('docx-native-pinyin-linked-text-box-reopened');
  record('native-ime-linked-text-box', linkedBoxes, { ...continuedResult, boxCaret });
  await toggleMax(false);

  await scenario(source);
  const body = paragraph('02');
  const readingMode = 'button.document-mode[aria-label="只读"]';
  const editingMode = 'button.document-mode[aria-label="编辑"]';
  await clickGlyph(body, 8);
  const beforeSwitch = { position: await cursor(), text: await text(body), state: await status() };
  await prime(body);
  await call('Page.bringToFront');
  await useMacInput(helper, desktopPid, async send => {
    await until(() => evaluate('document.hasFocus() && document.activeElement.matches(".document-body[data-word-paper-editor]")'),
      'the Pinyin composition starts at the retained paper caret');
    await send('compose');
    await until(async () => (await events()).some(event => event.type === 'compositionupdate' && event.trusted && event.data),
      'native marked text is active before the mode changes');
    await shot('docx-native-pinyin-mode-before');
    await mouseClick(readingMode);
    await observe('.document-reading-controls:not([hidden])');
    try {
      await expect(body, beforeSwitch.text);
    } catch (error) {
      record('native-ime-mode-switch-failure', undefined, { beforeSwitch, actual: await text(body),
        state: await status(), events: await events() });
      throw error;
    }
    assert.equal((await status()).cursor, beforeSwitch.state.cursor);
    assert.equal((await status()).dirty, beforeSwitch.state.dirty);
    assert.equal(await evaluate('Boolean(document.querySelector(".document-body[data-word-paper-editor]"))'), false);
    await shot('docx-native-pinyin-mode-reading');
  });
  await mouseClick(editingMode);
  await observe('.document-body[data-word-paper-editor]');
  await until(async () => (await cursor())?.id === beforeSwitch.position.id
    && (await cursor())?.offset === beforeSwitch.position.offset, 'edit mode restores the same caret after unfinished composition');
  const modeSwitch = { beforeSwitch, restored: await cursor(), events: await events() };
  record('native-ime-mode-switch', undefined, modeSwitch);
  await shot('docx-native-pinyin-mode-restored');
  const rich = paragraph('03');
  const richOffset = 'Break here: keep'.length;
  await clickGlyph(rich, richOffset);
  const formatted = await compose({ name: 'styled-run', selector: rich, markedStyle: ['rgb(150, 53, 81)', '700'],
    change: (before, value) => before.slice(0, richOffset) + value + before.slice(richOffset) });
  await clickGlyph(body, 8, [1, 2]);
  assert.equal(await evaluate('getSelection().toString()'), 'bravo');
  const replacement = await compose({ name: 'replacement', selector: body, keys: ['candidateDown', 'candidateUp'], confirm: 'confirmReturn',
    expectedCandidate: /^(?:中文|zhong ?wen)$/u, change: (before, value, selected) => before.replace(selected, value) });
  const boundary = paragraph('12');
  const original = await text(boundary);
  await clickGlyph(boundary, original.length - 1);
  const filler = 'Station inspection keeps the caret on the reflowed paper. '.repeat(33);
  await typing(filler);
  await expect(boundary, original.slice(0, -1) + filler + original.slice(-1));
  const landed = await until(async () => {
    const point = await cursor();
    return point?.page > 1 && point.id === 'word:para:00004612' && point;
  }, 'the edit caret has reflowed across the page');
  const tail = await compose({ name: 'page-tail', selector: boundary,
    change: (before, value) => before.slice(0, landed.offset) + value + before.slice(landed.offset) });
  await saveDocument();
  await reopenSavedOffice(source, body);
  await expect(rich, formatted.expected);
  await expect(body, replacement.expected);
  await expect(boundary, tail.expected);
  record('native-ime-selection-and-reflow', source, { landed, formatted, replacement, tail });
  passed('DOCX-026-macOS-Pinyin-body-cell-control-text-box-replacement-reflow', 'DOCX-UI-037-macOS-composition-mode-switch');
}
