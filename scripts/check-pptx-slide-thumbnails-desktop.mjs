import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const briefing = 'pptx-01-operations-briefing.pptx';
const organized = 'pptx-15-section-organization.pptx';
const nestedOutline = 'pptx-20261210-mokrew-native-outline-levels.pptx';
export const pptxThumbnailMoveFixtures = [briefing];
export const pptxThumbnailSectionFixtures = [organized];
export const pptxThumbnailSorterFixtures = [organized, nestedOutline];
export const pptxThumbnailMarkerFixtures = [organized, 'pptx-48-timing-contexts-and-transition-gallery.pptx', 'pptx-52-native-review-anchors.pptx'];

const pane = '.office-nav:not([hidden])';
const row = id => pane + ' button[data-slide-id=' + JSON.stringify(id) + ']';
const section = id => pane + ' button[data-slide-section=' + JSON.stringify(id) + ']';
const gap = (position, id) => pane + ' button[data-slide-insert-position=' + JSON.stringify(String(position))
  + '][data-slide-insert-section=' + JSON.stringify(id) + ']';
const ghost = '.office-slide-drag-preview';
const canvas = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const editor = '.document-pane[data-office-format="pptx"]';
const ribbon = '.document-ribbon:not([hidden])';
const picker = '.office-slide-layout-picker';
const menu = '.menu:not(.office-slide-layout-picker)';
const item = (label, scope = '') => scope + ' [role="menuitem"][aria-label=' + JSON.stringify(label) + ']';
const ids = deck => deck.slides.map(slide => slide.id);
const roster = deck => deck.sections.map(({ name, slideIds }) => [name, slideIds]);

function driver(context) {
  const { activeDocument, call, cdpEvent, evaluate, host, mousePoint, ui, until } = context;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const key = async (key, code, modifiers = 0) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', {
      type, key, code: key, windowsVirtualKeyCode: code, modifiers,
    });
  };
  const click = async (selector, { modifiers = 0, button = 'left' } = {}) => {
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), 'find ' + selector);
    await evaluate(ui(selector) + '.scrollIntoView({ block: "nearest" })');
    const at = await mousePoint(selector);
    await mouse('mousePressed', at, { button, buttons: button === 'right' ? 2 : 1, clickCount: 1, modifiers });
    await mouse('mouseReleased', at, { button, buttons: 0, clickCount: 1, modifiers });
  };
  function mouse(type, at, args = {}) {
    return call('Input.dispatchMouseEvent', { type, ...at, ...args });
  }
  const point = (selector, height = .5, width = .5) => evaluate(`(() => {
    const target = ${ui(selector)};
    const box = target.getBoundingClientRect();
    const x = box.left + box.width * ${width}, y = box.top + box.height * ${height};
    if (!target.contains(document.elementFromPoint(x, y))) throw new Error('Drag target is obscured: ' + ${JSON.stringify(selector)});
    return { x, y };
  })()`);
  function selected() {
    return evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(pane + ' [data-slide-id][aria-pressed="true"]')}),
      node => node.dataset.slideId)`);
  }
  const active = () => evaluate(ui(pane + ' [data-slide-id][aria-current="page"]') + '?.dataset.slideId');
  const focus = () => evaluate('document.activeElement?.dataset.slideId');
  const scene = () => evaluate('document.querySelector(".document-body .slide-surface[data-document-page]")?.dataset.slideId');
  async function checkSelection(expected, current, focused = current) {
    try {
      await until(async () => await active() === current && await scene() === current
        && JSON.stringify(await selected()) === JSON.stringify(expected) && (!focused || await focus() === focused),
      'show slide ' + current + ' with selected members ' + expected.join(', '));
    } catch (cause) {
      throw new Error(JSON.stringify({ current: await active(), canvas: await scene(), selected: await selected(), focused: await focus() }), { cause });
    }
  }
  async function edit() {
    if (!await evaluate('Boolean(' + ui(ribbon) + ')')) {
      await context.hit('enter the native presentation editor', '.document-mode[aria-label="编辑"]');
    }
    await until(() => evaluate('Boolean(' + ui(ribbon) + ' && ' + ui(pane + ' [data-slide-id][draggable="true"]') + ')'),
      'show the live editable thumbnail navigator');
  }
  async function drag(source, use) {
    await evaluate(ui(source) + '.scrollIntoView({ block: "nearest" })');
    const from = await mousePoint(source);
    await call('Input.setInterceptDrags', { enabled: true });
    let data, location = from, dropped = false, entered = false;
    try {
      await mouse('mouseMoved', from);
      await mouse('mousePressed', from, { button: 'left', buttons: 1, clickCount: 1 });
      const [native] = await Promise.all([
        cdpEvent('Input.dragIntercepted'),
        mouse('mouseMoved', { x: from.x + 9, y: from.y + 7 }, { button: 'left', buttons: 1 }),
      ]);
      data = native.data;
      assert.ok(data.items.some(item => item.mimeType === 'application/x-mokrew-pptx-slide' && item.data));
      await use({
        async over(at, modifiers = 0) {
          location = at;
          if (!entered) {
            entered = true;
            await call('Input.dispatchDragEvent', { type: 'dragEnter', ...location, modifiers, data });
          }
          await call('Input.dispatchDragEvent', { type: 'dragOver', ...location, modifiers, data });
        },
        async drop(modifiers = 0) {
          await call('Input.dispatchDragEvent', { type: 'dragOver', ...location, modifiers, data });
          await call('Input.dispatchDragEvent', { type: 'drop', ...location, modifiers, data });
          dropped = true;
        },
      });
    } catch (cause) {
      const preview = await evaluate(`(() => {
        const preview = ${ui(ghost)};
        const target = document.querySelector('[data-slide-drop]');
        const list = ${ui(pane)};
        return { preview: preview?.textContent, effect: preview?.dataset.slideDragEffect,
          target: target?.outerHTML.slice(0, 300), scroll: list?.scrollTop, maximum: list?.scrollHeight - list?.clientHeight,
          at: document.elementFromPoint(${location.x}, ${location.y})?.outerHTML.slice(0, 200) };
      })()`);
      throw new Error('Native drag at ' + JSON.stringify(location) + ' ' + JSON.stringify(preview), { cause });
    } finally {
      if (data && !dropped) await call('Input.dispatchDragEvent', { type: 'dragCancel', ...location, data });
      await mouse('mouseReleased', location, { button: 'left', clickCount: 1 });
      await call('Input.setInterceptDrags', { enabled: false });
    }
    await until(() => evaluate('!' + ui(ghost) + ' && !document.querySelector("[data-slide-drop]")'),
      'remove the native drag preview and drop indicator');
  }
  const expectOrder = async order => {
    try {
      await until(async () => JSON.stringify(ids(await read())) === JSON.stringify(order), 'publish the slide order ' + order.join(', '));
    } catch (cause) {
      throw new Error(JSON.stringify({ actual: ids(await read()), notice: await evaluate(ui('#notice') + '?.textContent'),
        dragEvents: await evaluate('window.pptxDragTrace') }), { cause });
    }
  };
  const command = label => context.hit(label, '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  return { status, read, key, click, point, selected, checkSelection, edit, drag, expectOrder, command };
}

export async function checkPptxThumbnailMoveDesktop(context) {
  const { evaluate, hit, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, ui, until } = context;
  const { status, read, click, point, checkSelection, edit, drag, expectOrder, command } = driver(context);
  const original = readFileSync(join(project, briefing));
  await resize(1380, 735);
  await openOffice(briefing, canvas);
  const starting = ids(await read());
  assert.ok(starting.length >= 12);
  const startingDeck = await read();
  const [first, second, third] = starting;
  const last = starting.at(-1);
  await edit();
  await click(row(first));
  await click(row(second), { modifiers: 8 });
  await checkSelection([first, second], second);
  const clean = await status();
  await drag(row(first), async gesture => {
    await gesture.over(await point(row(third), .75));
    await until(() => evaluate(ui(ghost) + '?.dataset.slideDragCount === "2"'), 'show both selected pages in the native drag preview');
    await shot('pptx-005-thumbnail-drag-cancel');
  });
  await expectOrder(starting);
  assert.equal((await status()).revision, clean.revision);
  await checkSelection([first, second], second);
  await drag(row(first), async gesture => {
    await gesture.over(await point(row(second), .75));
    await gesture.drop();
  });
  await expectOrder(starting);
  assert.equal((await status()).cursor, clean.cursor);
  assert.equal((await status()).revision, clean.revision);

  const selectModifier = await evaluate('navigator.platform.startsWith("Mac")') ? 4 : 2;
  await click(row(second), { modifiers: selectModifier });
  await click(row(third), { modifiers: selectModifier });
  await checkSelection([first, third], third);
  await evaluate(`(() => {
    window.pptxDragTrace = [];
    for (const type of ['dragenter', 'dragover', 'dragleave', 'drop', 'dragend']) {
      document.addEventListener(type, event => {
        if (window.pptxDragTrace.length === 25) window.pptxDragTrace.shift();
        window.pptxDragTrace.push({ type, x: event.clientX, y: event.clientY, effect: event.dataTransfer?.dropEffect,
          row: event.target.closest('[data-slide-id]')?.dataset.slideId,
          gap: event.target.closest('[data-slide-insert-position]')?.dataset.slideInsertPosition });
      });
    }
  })()`);
  const scrollStart = await evaluate(ui(pane) + '.scrollTop');
  let scrollEnd, scrollBack;
  const edge = top => evaluate(`(() => {
    const pane = ${ui(pane)}, bounds = pane.getBoundingClientRect();
    const title = pane.querySelector('.office-side-title').getBoundingClientRect();
    const x = bounds.left + bounds.width / 2, y = ${top ? 'Math.max(bounds.top, title.bottom) + 7' : 'bounds.bottom - 9'};
    if (!pane.contains(document.elementFromPoint(x, y))) throw new Error('The active pane does not own the edge point at ' + x + ',' + y);
    return { x, y };
  })()`);
  await drag(row(first), async gesture => {
    await gesture.over(await edge(false));
    scrollEnd = await until(async () => {
      const area = await evaluate(`(() => { const side = ${ui(pane)};
        return { scroll: side.scrollTop, maximum: side.scrollHeight - side.clientHeight }; })()`);
      return area.scroll > scrollStart + 100 && area.scroll >= area.maximum - 3 && area;
    }, 'scroll the thumbnail pane to its end with the held pointer stationary');
    assert.equal(await evaluate(ui(row(third)) + '.getAttribute("aria-current")'), 'page');
    const finalGap = gap(starting.length, '') + '[data-slide-drop="after"]';
    await until(() => evaluate('Boolean(' + ui(finalGap) + ') || ' + ui(row(last)) + '?.dataset.slideDrop === "after"'),
      'paint the insertion line after the last page beneath the held pointer');
    await shot('pptx-005-multi-page-autoscroll-drop');
    await gesture.drop();
  });
  const expected = starting.filter(id => id !== first && id !== third).concat(first, third);
  await expectOrder(expected);
  await until(() => evaluate(ui(row(first)) + '?.dataset.slideNumber === ' + JSON.stringify(String(expected.indexOf(first) + 1))),
    'replace the old thumbnail rows with the reordered editor projection');
  await checkSelection([first, third], third);
  assert.equal((await status()).cursor, clean.cursor + 1);
  const movedRevision = await status();
  await drag(row(first), async gesture => {
    await gesture.over(await edge(true));
    scrollBack = await until(async () => {
      const amount = await evaluate(ui(pane) + '.scrollTop');
      return amount < 3 && { scroll: amount };
    }, 'scroll from the end to the first thumbnails with the held pointer stationary');
  });
  assert.equal((await status()).revision, movedRevision.revision);
  await expectOrder(expected);
  await checkSelection([first, third], third);
  await command('撤销');
  await expectOrder(starting);
  await checkSelection([first, third], third);
  await command('重做');
  await expectOrder(expected);
  await checkSelection([first, third], third);

  await hit('open the live slideshow controls', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('present the last moved slide', ribbon + ' button[aria-label="从当前页放映"]');
  const stage = '.office-slideshow[open] .office-slideshow-stage';
  await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(third)), 'show the moved current page in playback');
  await shot('pptx-005-reordered-slideshow');
  await hit('leave the actual show', '.office-slideshow[open] button[aria-label="关闭"]');
  await saveDocument();
  const saved = readFileSync(join(project, briefing));
  const before = unzipSync(original), after = unzipSync(saved);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  const different = Object.keys(after).filter(part => !Buffer.from(after[part]).equals(before[part]));
  assert.deepEqual(different, ['ppt/presentation.xml']);
  await reopenSavedOffice(briefing, canvas);
  const reopened = await read();
  assert.deepEqual(ids(reopened), expected);
  for (const source of startingDeck.slides) {
    const destination = reopened.slides.find(slide => slide.id === source.id);
    assert.equal(destination.layout.partPath, source.layout.partPath);
    assert.equal(destination.master.partPath, source.master.partPath);
    assert.equal(destination.notes.text, source.notes.text);
    assert.deepEqual(destination.elements.map(item => [item.id, item.name]), source.elements.map(item => [item.id, item.name]));
  }
  if (savedChecklistSamples) {
    copyFileSync(join(project, briefing), join(savedChecklistSamples, 'pptx-thumbnail-reordered.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-thumbnail-reorder-proof.json'),
      JSON.stringify({ starting, expected, scrollStart, scrollEnd, scrollBack, changedParts: different }, null, 2) + '\n');
  }
  passed('PPTX-004', 'PPTX-005', 'PPTX-UI-011');
  await toggleMax(false);
}

export async function checkPptxThumbnailSectionsDesktop(context) {
  const { evaluate, hit, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, ui, until, valueOf, waitForForm } = context;
  const { status, read, key, click, point, checkSelection, edit, drag, expectOrder, command } = driver(context);
  await resize(1280, 900);
  await openOffice(organized, canvas);
  const starting = await read();
  const [first, second, third, fourth, fifth, sixth] = ids(starting);
  const [intake, calibration, review] = starting.sections;
  assert.deepEqual(intake.slideIds, [first, second]);
  assert.deepEqual(calibration.slideIds, [third, fourth]);
  assert.deepEqual(review.slideIds, [fifth, sixth]);
  await edit();
  await click(row(first));
  await click(row(second), { modifiers: 8 });
  await checkSelection([first, second], second);
  await click(section(review.id));
  assert.equal(await evaluate(ui(section(review.id)) + '.getAttribute("aria-expanded")'), 'false');
  const beforeMove = await status();
  await drag(row(first), async gesture => {
    await gesture.over(await point(section(review.id)));
    await until(() => evaluate(ui(ghost) + '?.textContent.includes("Review")'), 'show the name of the collapsed destination section');
    await shot('pptx-108-drop-into-collapsed-section');
    await gesture.drop();
  });
  const moved = [third, fourth, first, second, fifth, sixth];
  const movedSections = [['Intake', []], ['Calibration', [third, fourth]], ['Review', [first, second, fifth, sixth]]];
  await expectOrder(moved);
  assert.deepEqual(roster(await read()), movedSections);
  await checkSelection([first, second], second);
  assert.equal(await evaluate(ui(section(review.id)) + '.getAttribute("aria-expanded")'), 'true');
  assert.equal((await status()).cursor, beforeMove.cursor + 1);
  await command('撤销');
  await expectOrder(ids(starting));
  assert.deepEqual(roster(await read()), roster(starting));
  await checkSelection([first, second], second);
  await command('重做');
  await expectOrder(moved);
  assert.deepEqual(roster(await read()), movedSections);
  await checkSelection([first, second], second);

  await click(section(intake.id));
  const collapsedEmpty = await evaluate(ui(section(intake.id)) + '.getAttribute("aria-expanded")');
  await click(section(intake.id));
  assert.notEqual(await evaluate(ui(section(intake.id)) + '.getAttribute("aria-expanded")'), collapsedEmpty);
  await checkSelection([first, second], second, false);
  const manage = async label => {
    await hit('open the Home tab for native section operations', ribbon + ' [role=tab][aria-label="开始"]');
    await until(() => evaluate(ui(section(intake.id)) + '?.getAttribute("aria-current") === "true"'), 'select the empty section itself');
    await hit('open the selected section commands', ribbon + ' button[aria-label="管理分节"][data-slide-section-id=' + JSON.stringify(intake.id) + ']:not(:disabled)');
    await hit(label, item(label) + ':not(:disabled)');
  };
  await manage('重命名分节');
  await valueOf('.form-popover form input', 'Intake hold');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  const renamed = await until(async () => {
    const message = await evaluate(ui('#notice') + '?.textContent.trim()');
    return message ? { message } : (await read()).sections[0].name === 'Intake hold' && { renamed: true };
  }, 'rename the empty native section');
  assert.ok(renamed.renamed, renamed.message);
  await manage('分节下移');
  await until(async () => (await read()).sections[1].id === intake.id, 'move the empty section after Calibration');
  await expectOrder(moved);
  await checkSelection([first, second], second, false);
  await manage('删除空分节');
  await until(async () => !(await read()).sections.some(section => section.id === intake.id), 'delete the selected empty section');
  await expectOrder(moved);
  await command('撤销');
  await until(async () => (await read()).sections[1].id === intake.id, 'undo only the empty section deletion');
  await command('撤销');
  await until(async () => (await read()).sections[0].id === intake.id, 'undo the empty section ordering');
  await command('撤销');
  await until(async () => JSON.stringify(roster(await read())) === JSON.stringify(movedSections), 'undo the empty section rename');
  await checkSelection([first, second], second, false);
  await evaluate(ui(row(second)) + '.focus({ preventScroll: true })');

  const modifier = await evaluate('navigator.platform.startsWith("Mac")') ? 1 : 2;
  const beforeCopy = await status();
  await drag(row(first), async gesture => {
    await gesture.over(await point(section(intake.id)), modifier);
    await until(() => evaluate(ui(ghost) + '?.dataset.slideDragEffect === "copy"'), 'preview copying into the empty section before canceling');
  });
  await expectOrder(moved);
  assert.deepEqual(roster(await read()), movedSections);
  assert.equal((await status()).revision, beforeCopy.revision);
  await checkSelection([first, second], second);
  await drag(row(first), async gesture => {
    const target = await point(section(intake.id));
    await gesture.over(target);
    await until(() => evaluate(ui(ghost) + '?.dataset.slideDragEffect === "move"'), 'start as a move');
    await gesture.over(target, modifier);
    await until(() => evaluate(ui(ghost) + '?.dataset.slideDragEffect === "copy"'), 'change to a native copy with the modifier held');
    assert.match(await evaluate(ui(ghost) + '.textContent'), /复制 2 页.*Intake/u);
    await shot('pptx-006-copy-modifier-empty-section');
    await gesture.over(target);
    await until(() => evaluate(ui(ghost) + '?.dataset.slideDragEffect === "move"'), 'return to move when releasing the modifier');
    await gesture.over(target, modifier);
    await gesture.drop(modifier);
  });
  const copiedDeck = await until(async () => {
    const value = await read();
    return value.slides.length === moved.length + 2 && value;
  }, 'publish both copies with new identities in one revision');
  const copies = ids(copiedDeck).filter(id => !moved.includes(id));
  const copied = [...copies, ...moved];
  assert.deepEqual(ids(copiedDeck), copied);
  assert.equal((await status()).cursor, beforeCopy.cursor + 1);
  const copySections = [['Intake', copies], ...movedSections.slice(1)];
  assert.deepEqual(roster(copiedDeck), copySections);
  for (const [i, id] of copies.entries()) {
    const source = starting.slides[i];
    const copy = copiedDeck.slides.find(slide => slide.id === id);
    assert.deepEqual([copy.master.partPath, copy.layout.partPath, copy.notes.text],
      [source.master.partPath, source.layout.partPath, source.notes.text]);
    assert.deepEqual(copy.elements.map(shape => [shape.id, shape.text]), source.elements.map(shape => [shape.id, shape.text]));
  }
  await checkSelection(copies, copies[1]);
  await command('撤销');
  await expectOrder(moved);
  await checkSelection([first, second], second);
  assert.deepEqual(roster(await read()), movedSections);
  await command('重做');
  await expectOrder(copied);
  await checkSelection(copies, copies[1]);

  await click(row(copies[0]), { button: 'right' });
  await until(() => evaluate('Boolean(' + ui(item('复制所选幻灯片', menu)) + ' && ' + ui(item('版式', menu)) + ')'),
    'retain the multiple selection and its available context commands');
  await checkSelection(copies, copies[1], false);
  const controls = await evaluate(`Array.from(${ui(menu)}.querySelectorAll('[role=menuitem]'), action =>
    [action.getAttribute('aria-label'), !action.disabled])`);
  const menuState = new Map(controls);
  for (const caption of ['新建幻灯片', '复制所选幻灯片', '版式', '隐藏幻灯片', '删除幻灯片']) assert.equal(menuState.get(caption), true);
  assert.equal(menuState.get('取消隐藏幻灯片'), false);
  await shot('pptx-008-thumbnail-selection-menu');
  await hit('open the layout gallery from the selected thumbnail set', item('版式', menu));
  await until(() => evaluate('Boolean(' + ui(picker + ' .office-slide-layout-preview') + ')'), 'show the view-specific layout choices');
  await key('Escape', 27);
  await checkSelection(copies, copies[1], copies[0]);
  await click(row(copies[0]), { button: 'right' });
  await hit('duplicate the selected thumbnails using their context menu', item('复制所选幻灯片', menu));
  const contextCopy = await until(async () => {
    const deck = ids(await read());
    return deck.length === copied.length + 2 && deck;
  }, 'duplicate both selected slides while keeping the original selection sources');
  const addedByMenu = contextCopy.filter(id => !copied.includes(id));
  assert.deepEqual(contextCopy, [...copies, ...addedByMenu, ...moved]);
  await checkSelection(addedByMenu, addedByMenu[1]);
  await command('撤销');
  await expectOrder(copied);
  await checkSelection(copies, copies[1]);
  await command('重做');
  await expectOrder(contextCopy);
  await checkSelection(addedByMenu, addedByMenu[1]);
  await command('撤销');
  await expectOrder(copied);
  await checkSelection(copies, copies[1]);
  await click(row(third), { button: 'right' });
  await until(() => evaluate('Boolean(' + ui(item('复制幻灯片', menu)) + ' && !' + ui(item('复制所选幻灯片', menu)) + ')'),
    'switch the context commands to the one unselected right-clicked slide');
  await checkSelection([third], third, false);
  await key('Escape', 27);
  await click(row(copies[0]));
  await click(row(copies[1]), { modifiers: 8 });
  await checkSelection(copies, copies[1]);
  await key('Backspace', 8);
  await expectOrder(moved);
  await checkSelection([third], third);
  await command('撤销');
  await expectOrder(copied);
  await checkSelection(copies, copies[1]);
  await command('重做');
  await expectOrder(moved);
  await checkSelection([third], third);
  await command('撤销');
  await expectOrder(copied);
  await checkSelection(copies, copies[1]);

  await toggleMax(false);
  const narrow = await until(async () => {
    const width = await evaluate(ui(editor) + '.getBoundingClientRect().width');
    return width > 380 && width < 450 && width;
  }, 'use the actual narrow editor dock');
  const insertPosition = 4;
  const selector = gap(insertPosition, review.id);
  const beforeInsert = await status();
  await click(selector);
  await until(() => evaluate('Boolean(' + ui(picker + ' .office-slide-layout-preview [data-layout-placeholder]') + ')'),
    'display the authored layout previews beside the selected insertion point');
  await until(() => evaluate('Number(getComputedStyle(' + ui(picker) + ').opacity) >= .99'), 'finish opening the layout gallery');
  await shot('pptx-007-narrow-section-layout-picker');
  await key('Escape', 27);
  await until(() => evaluate('!' + ui(picker) + ' && document.activeElement === ' + ui(selector)),
    'cancel the layout preview and return focus to the insertion control');
  assert.equal((await status()).revision, beforeInsert.revision);
  await click(selector);
  await click(item('Section Header', picker));
  const insertedDeck = await until(async () => {
    const value = await read();
    return value.slides.length === copied.length + 1 && value;
  }, 'commit the selected native layout exactly once');
  const created = insertedDeck.slides[insertPosition];
  const final = [...copied.slice(0, insertPosition), created.id, ...copied.slice(insertPosition)];
  assert.ok(!copied.includes(created.id));
  assert.deepEqual(ids(insertedDeck), final);
  assert.equal(created.layout.partPath, starting.layouts.find(layout => layout.name === 'Section Header').partPath);
  const finalSections = [copySections[0], copySections[1], ['Review', [created.id, ...movedSections[2][1]]]];
  assert.deepEqual(roster(insertedDeck), finalSections);
  await checkSelection([created.id], created.id);
  await command('撤销');
  await expectOrder(copied);
  await checkSelection(copies, copies[1]);
  await command('重做');
  await expectOrder(final);
  await checkSelection([created.id], created.id);
  await toggleMax(true);
  await saveDocument();
  await reopenSavedOffice(organized, canvas);
  const reopened = await read();
  assert.deepEqual(ids(reopened), final);
  assert.deepEqual(roster(reopened), finalSections);
  assert.equal(reopened.slides[insertPosition].layout.partPath, created.layout.partPath);
  assert.equal(reopened.slides[insertPosition].master.partPath, created.master.partPath);

  await edit();
  await click(row(copies[1]));
  await hit('open actual presentation controls', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('play the copied slide from the editor', ribbon + ' button[aria-label="从当前页放映"]');
  await until(() => evaluate(ui('.office-slideshow-stage') + '?.dataset.slideId === ' + JSON.stringify(copies[1])),
    'show the saved copied slide on the actual stage');
  const originalText = starting.slides[1].elements.find(shape => shape.text)?.text;
  assert.ok(await evaluate(ui('.office-slideshow-stage') + '?.textContent.includes(' + JSON.stringify(originalText) + ')'));
  await shot('pptx-006-copied-layout-slideshow');
  await hit('leave the actual show', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(join(project, organized), join(savedChecklistSamples, 'pptx-thumbnail-sections-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-thumbnail-sections-proof.json'), JSON.stringify({
      initial: ids(starting), moved, copied, final, finalSections, copies, created: created.id, narrow, layout: created.layout.partPath,
    }, null, 2) + '\n');
  }
  passed('PPTX-004', 'PPTX-006', 'PPTX-007', 'PPTX-008', 'PPTX-108');
  await toggleMax(false);
}

export async function checkPptxThumbnailGridEdgeDesktop(context) {
  const { evaluate, hit, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, ui, until } = context;
  const { status, read, click, edit, drag, expectOrder, command } = driver(context);
  const sorter = '.office-slide-sorter[open]';
  const grid = sorter + ' .office-slide-sorter-grid';
  const card = id => grid + ' [data-sorter-slide=' + JSON.stringify(id) + ']';
  const close = sorter + ' button[aria-label="关闭"]';
  const path = join(project, briefing);
  const original = unzipSync(readFileSync(path));
  const openSorter = async () => {
    await hit('open the viewing ribbon', ribbon + ' [role=tab][aria-label="视图"]');
    await hit('open the scrollable sorter view', ribbon + ' button[aria-label="幻灯片浏览"]');
    return await until(() => evaluate(`Boolean(${ui(grid)})`), 'show the live cards in the sorter');
  };
  const position = () => evaluate(`(() => {
    const grid = ${ui(grid)};
    return { scroll: grid.scrollTop, maximum: grid.scrollHeight - grid.clientHeight,
      target: grid.querySelector('[data-slide-drop]')?.dataset.sorterSlide,
      side: grid.querySelector('[data-slide-drop]')?.dataset.slideDrop };
  })()`);
  const outside = () => evaluate(`[${ui(pane)}.scrollTop, ${ui('.document-body')}.scrollLeft, ${ui('.document-body')}.scrollTop]`);
  const port = last => evaluate(`(() => {
    const surface = ${ui(grid)}, rect = surface.getBoundingClientRect();
    const target = ${ui(card(last))}.getBoundingClientRect();
    return { x: target.right - 17, top: rect.top + surface.clientTop, height: surface.clientHeight };
  })()`);
  const rest = () => evaluate(`new Promise(resolve => {
    let frames = 9;
    function settle() { if (--frames) requestAnimationFrame(settle); else resolve(true) }
    requestAnimationFrame(settle);
  })`);
  await resize(1100, 448);
  await openOffice(briefing, canvas);
  await edit();
  const initial = ids(await read());
  const [first] = initial;
  const last = initial.at(-1);
  const baseline = await status();
  await openSorter();
  await click(card(first));
  const hostBefore = await outside();
  const viewport = await port(last);
  const bottom = { x: viewport.x, y: viewport.top + viewport.height - 12 };
  const center = { x: viewport.x, y: viewport.top + viewport.height / 2 };
  assert.ok((await position()).maximum >= 90);
  let held, away, ending;
  await drag(card(first), async gesture => {
    await gesture.over(bottom);
    held = await until(async () => {
      const state = await position();
      return state.scroll >= 38 && state;
    }, 'scroll only the browser grid by holding a native page drag at its lower edge');
    await gesture.over(center);
    await rest();
    away = await position();
    await rest();
    assert.equal((await position()).scroll, away.scroll);
    assert.deepEqual(await outside(), hostBefore);
    assert.equal((await status()).revision, baseline.revision);
    await gesture.over(bottom);
    ending = await until(async () => {
      const state = await position();
      return state.scroll >= state.maximum - 2 && state.target === last && state.side === 'after' && state;
    }, 'recompute the legal drop after the last card once scrolling uncovers it');
    assert.ok(ending.scroll > away.scroll);
    assert.deepEqual(await outside(), hostBefore);
    await shot('pptx-ui-011-sorter-lower-edge-drop');
    await gesture.drop();
  });
  const expected = initial.slice(1).concat(first);
  await expectOrder(expected);
  const changed = await status();
  assert.equal(changed.cursor, baseline.cursor + 1);
  await until(() => evaluate(`Boolean(${ui(card(first) + '[aria-selected="true"]')})`), 'keep the moved card selected');
  const above = await port(first);
  await drag(card(first), async gesture => {
    const before = await position();
    await gesture.over({ x: above.x, y: above.top + 12 });
    await until(async () => {
      const after = await position();
      return after.scroll < before.scroll - 25;
    }, 'scroll the sorter upward during the return gesture');
    await hit('close the sorter before the held drag is released', close);
    await until(() => evaluate(`!${ui(sorter)} && !document.querySelector('[data-slide-drop], .office-slide-drag-preview')`),
      'stop the old view and clear its native drop preview');
  });
  assert.equal((await status()).revision, changed.revision);
  await expectOrder(expected);
  await command('撤销');
  await expectOrder(initial);
  await command('重做');
  await expectOrder(expected);
  await hit('open the slideshow ribbon', ribbon + ' [data-office-tab="show"]');
  await hit('play the selected page after its edge drop', ribbon + ' button[aria-label="从当前页放映"]');
  const stage = '.office-slideshow[open] .office-slideshow-stage';
  await until(() => evaluate(`${ui(stage)}?.dataset.slideId === ${JSON.stringify(first)}`), 'present the moved original slide');
  await shot('pptx-ui-011-sorter-moved-page-in-show');
  await hit('leave playback', '.office-slideshow[open] button[aria-label="关闭"]');
  await saveDocument();
  await reopenSavedOffice(briefing, '.slide-surface[data-document-page]:not([hidden])');
  await expectOrder(expected);
  const saved = unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(original[part])), ['ppt/presentation.xml']);
  if (savedChecklistSamples) {
    copyFileSync(path, join(savedChecklistSamples, 'sorter-edge-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'sorter-edge-scroll-proof.json'), JSON.stringify({
      initial, expected, hostBefore, held, away, ending, playbackSlide: first,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-011 real sorter edge scrolling, new landing point, view close and native reordering');
}

export async function checkPptxThumbnailSorterDesktop(context) {
  const { call, evaluate, hit, openOffice, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples,
    shot, toggleMax, ui, until, valueOf } = context;
  const { status, read, key, click, point, checkSelection, edit, drag, expectOrder, command } = driver(context);
  const sorter = '.office-slide-sorter[open]';
  const grid = sorter + ' .office-slide-sorter-grid';
  const card = id => grid + ' [data-sorter-slide=' + JSON.stringify(id) + ']';
  const selected = () => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(grid + ' [aria-selected="true"][data-sorter-slide]')}),
    card => card.dataset.sorterSlide)`);
  const zoom = '.editor-toolbar .slide-status-tools input[data-zoom]';

  await resize(1560, 960);
  await openOffice(organized, canvas);
  await edit();
  const initial = await read();
  const [first, second, third, fourth, fifth, sixth] = ids(initial);
  await click(row(second));
  await valueOf(zoom, '134%');
  await until(() => evaluate(ui(zoom) + '?.value === "134%"'), 'set a manual editor zoom before entering the sorter');
  await click(pane + ' button[aria-label="大纲"]');
  const outlineText = id => pane + ' .office-slide-outline:has([data-slide-id=' + JSON.stringify(id) + ']) .office-slide-outline-text';
  const paragraph = outlineText(first) + ' [data-slide-outline-level="0"]';
  await until(() => evaluate(ui(paragraph) + '?.textContent.trim()'), 'show native outline text below its slide title');
  assert.equal(await evaluate(`getComputedStyle(${ui(outlineText(first))}).userSelect`), 'text');
  await evaluate(ui(outlineText(first)) + '.focus()');
  await key('Enter', 13);
  await checkSelection([], first, false);
  await evaluate(ui(outlineText(second)) + '.scrollIntoView({ block: "nearest" })');
  const outlineLine = await point(outlineText(second) + ' p');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...outlineLine, button: 'left', buttons: 1, clickCount: 2 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...outlineLine, button: 'left', clickCount: 2 });
  await checkSelection([], second, false);
  assert.equal(await evaluate(ui(zoom) + '.value'), '134%');
  await shot('pptx-011-native-outline-text');
  await click(pane + ' button[aria-label="缩略图"]');
  await hit('open the viewing ribbon', ribbon + ' [role=tab][aria-label="视图"]');
  await hit('open the native multicolumn slide sorter', ribbon + ' button[aria-label="幻灯片浏览"]');
  await until(() => evaluate('Boolean(' + ui(card(first) + ' .slide-surface .slide-shape') + ')'), 'paint an actual slide thumbnail in the grid');
  assert.deepEqual(await selected(), [second]);
  const bounds = await evaluate(`(() => {
    const grid = ${ui(grid)}.getBoundingClientRect();
    const first = ${ui(card(first))}.getBoundingClientRect();
    const second = ${ui(card(second))}.getBoundingClientRect();
    return { start: { x: grid.left + 3, y: first.top + 10 }, end: { x: second.right - 10, y: second.bottom - 8 },
      sameRow: Math.abs(first.top - second.top) < 1, columns: second.left > first.right };
  })()`);
  assert.ok(bounds.sameRow && bounds.columns);
  const marquee = async cancel => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...bounds.start, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...bounds.end, button: 'left', buttons: 1 });
    await until(async () => JSON.stringify(await selected()) === JSON.stringify([first, second])
      && await evaluate('Boolean(' + ui(grid + ' .office-slide-sorter-selection:not([hidden])') + ')'), 'select the two cards intersecting the grid rectangle');
    if (cancel) await key('Escape', 27);
    else await shot('pptx-011-sorter-rectangle-selection');
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...bounds.end, button: 'left', clickCount: 1 });
    await until(() => evaluate('!' + ui(grid + ' .office-slide-sorter-selection')), 'remove the selection rectangle and keep the slide sorter open');
  };
  await marquee(true);
  assert.deepEqual(await selected(), [second]);
  await marquee(false);
  assert.deepEqual(await selected(), [first, second]);

  const before = await status();
  await drag(card(first), async gesture => {
    await gesture.over(await point(card(fifth), .5, .2));
    await until(() => evaluate(ui(card(fifth)) + '?.dataset.slideDrop === "before"'), 'put the grid insertion line on the leading side of the target card');
    await gesture.over(await point(card(fifth), .5, .8));
    await until(() => evaluate(ui(card(fifth)) + '?.dataset.slideDrop === "after" && '
      + ui(sorter + ' ' + ghost) + '?.dataset.slideDragCount === "2"'), 'place the two-slide insertion after the target card and show its preview in the sorter');
    assert.equal(await evaluate(`getComputedStyle(${ui(card(fifth))}, '::after').width`), '2px');
    assert.match(await evaluate(ui(ghost) + '.textContent'), /移动 2 页.*Review/u);
    await shot('pptx-011-sorter-horizontal-card-insertion');
    await gesture.drop();
  });
  const expected = [third, fourth, fifth, first, second, sixth];
  const expectedSections = [['Intake', []], ['Calibration', [third, fourth]], ['Review', [fifth, first, second, sixth]]];
  await expectOrder(expected);
  assert.deepEqual(roster(await read()), expectedSections);
  assert.equal((await status()).cursor, before.cursor + 1);
  await until(async () => JSON.stringify(await selected()) === JSON.stringify([first, second])
    && await evaluate('document.activeElement?.dataset.sorterSlide') === first, 'retain and focus the moved grid selection');
  await click(sorter + ' button[aria-label="关闭"]');
  await checkSelection([first, second], first, false);
  assert.equal(await evaluate(ui(zoom) + '.value'), '134%');
  await command('撤销');
  await expectOrder(ids(initial));
  assert.deepEqual(roster(await read()), roster(initial));
  await checkSelection([second], second, false);
  await command('重做');
  await expectOrder(expected);
  await checkSelection([first, second], first, false);
  assert.equal(await evaluate(ui(zoom) + '.value'), '134%');
  await hit('open playback controls for the relocated grid slide', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('present the relocated current slide', ribbon + ' button[aria-label="从当前页放映"]');
  const stage = '.office-slideshow[open] .office-slideshow-stage';
  await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(first)), 'show the grid-reordered slide in real playback');
  await hit('close playback and return to the edited slide', '.office-slideshow[open] button[aria-label="关闭"]');
  await saveDocument();
  await reopenSavedOffice(organized, '.document-body .slide-surface');
  const reopened = await read();
  assert.deepEqual(ids(reopened), expected);
  assert.deepEqual(roster(reopened), expectedSections);
  for (const page of reopened.slides) {
    const source = initial.slides.find(item => item.id === page.id);
    assert.equal(page.layout.partPath, source.layout.partPath);
    assert.equal(page.master.partPath, source.master.partPath);
    assert.equal(page.notes.text, source.notes.text);
  }
  await toggleMax(false);
  await openOffice(nestedOutline, canvas);
  await edit();
  await click(pane + ' button[aria-label="大纲"]');
  const levels = await until(() => evaluate(`(() => {
    const groups = Array.from(document.querySelectorAll('.office-slide-outline .office-slide-outline-text'));
    return groups.length === 2 && groups.map(group => Array.from(group.querySelectorAll('p'), paragraph => ({
      level: Number(paragraph.dataset.slideOutlineLevel), inset: parseFloat(getComputedStyle(paragraph).paddingInlineStart),
      text: paragraph.textContent
    })));
  })()`), 'show the native authored outline hierarchy from the minimal presentation');
  assert.deepEqual(levels.map(slide => slide.map(line => line.level)), [[0, 1, 2], [0, 1]]);
  assert.ok(levels[0][0].inset < levels[0][1].inset && levels[0][1].inset < levels[0][2].inset);
  const textLine = pane + ' .office-slide-outline [data-slide-outline-level="2"]';
  const words = await evaluate(`(() => {
    const node = ${ui(textLine)}.firstChild;
    const range = document.createRange();
    range.setStart(node, 0); range.setEnd(node, 6);
    const rect = range.getBoundingClientRect();
    return { start: { x: rect.left, y: rect.top + rect.height / 2 }, end: { x: rect.right, y: rect.top + rect.height / 2 } };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...words.start, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...words.end, button: 'left', buttons: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...words.end, button: 'left', clickCount: 1 });
  const selectedText = await until(() => evaluate('window.getSelection()?.toString().trim()'), 'select outline words with the native cursor');
  assert.equal(selectedText, 'Record');
  await shot('pptx-011-nested-outline-text-selection');
  if (savedChecklistSamples) {
    copyFileSync(join(project, organized), join(savedChecklistSamples, 'pptx-sorter-reordered.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-sorter-proof.json'), JSON.stringify({
      initial: ids(initial), expected, sections: expectedSections, zoom: '134%', active: first, marquee: [first, second], levels, selectedText,
    }, null, 2) + '\n');
  }
  passed('PPTX-011', 'PPTX-108 grid');
}

export async function checkPptxThumbnailMarkersDesktop(context) {
  const { call, evaluate, openOffice, passed, resize, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const { status, read, edit, checkSelection } = driver(context);
  const columns = new Map([['hidden', '1'], ['animation', '2'], ['transition', '3'], ['comments', '4']]);
  const observed = new Set();
  const findings = [];
  await resize(1280, 900);
  for (const fixture of pptxThumbnailMarkerFixtures) {
    await openOffice(fixture, canvas);
    const editable = await evaluate('Boolean(' + ui(ribbon) + ' || ' + ui('.document-mode[aria-label="编辑"]') + ')');
    if (editable) await edit();
    else if (!await evaluate('Boolean(' + ui(pane) + ')')) {
      await context.hit('show the thumbnail pane in the read-only presentation',
        '.document-reading-controls:not([hidden]) button[aria-label="幻灯片导航"]');
    }
    const starting = await status();
    const deck = await read();
    for (const page of deck.slides) {
      const markers = [];
      if (page.hidden) markers.push('hidden');
      if (page.animations?.length) markers.push('animation');
      if (page.transition) markers.push('transition');
      if (page.comments?.length || page.modernComments?.length) markers.push('comments');
      const thumbnail = row(page.id);
      const actual = await until(() => evaluate(`(() => {
        const row = ${ui(thumbnail)};
        return row && { markers: Array.from(row.querySelectorAll('[data-slide-thumbnail-status]'), marker => ({
          kind: marker.dataset.slideThumbnailStatus, column: getComputedStyle(marker).gridColumnStart,
          events: getComputedStyle(marker).pointerEvents
        })), description: row.getAttribute('aria-description') };
      })()`), 'attach the native status slots to slide ' + page.id);
      assert.deepEqual(actual.markers, markers.map(kind => ({ kind, column: columns.get(kind), events: 'none' })));
      if (!markers.length) continue;
      assert.ok(actual.description);
      const newMarker = markers.some(kind => !observed.has(kind));
      for (const kind of markers) observed.add(kind);
      if (!newMarker) continue;
      await evaluate(ui(thumbnail) + '.scrollIntoView({ block: "center" })');
      const point = await evaluate(`(() => {
        const row = ${ui(thumbnail)};
        const badge = row.querySelector('[data-slide-thumbnail-status]');
        const bounds = badge.getBoundingClientRect();
        const x = bounds.left + bounds.width / 2, y = bounds.top + bounds.height / 2;
        if (document.elementFromPoint(x, y)?.closest('[data-slide-id]') !== row) throw new Error('A status marker intercepted the thumbnail');
        return { x, y };
      })()`);
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
      await checkSelection(editable ? [page.id] : [], page.id);
      await shot('pptx-009-' + markers.join('-'));
      findings.push({ fixture, slideId: page.id, ...actual });
    }
    assert.equal((await status()).revision, starting.revision);
    await toggleMax(false);
  }
  assert.deepEqual([...observed].sort(), [...columns.keys()].sort());
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-thumbnail-marker-proof.json'), JSON.stringify(findings, null, 2) + '\n');
  passed('PPTX-009');
}

export async function checkPptxThumbnailPaneDesktop(context) {
  const { call, evaluate, hit, openOffice, passed, reopenSavedOffice, resize, savedChecklistSamples, shot, toggleMax, ui, until,
    valueOf } = context;
  const { click, edit, key, point, read, status, checkSelection } = driver(context);
  const grip = '.office-slide-navigation-grip:not([hidden])';
  const zoom = '.editor-toolbar .slide-status-tools input[data-zoom]';
  const measure = () => evaluate(`(() => {
    const pane = ${ui(pane)}, separator = ${ui(grip)}, viewport = ${ui('.document-body')};
    const page = viewport.querySelector('.slide-surface[data-document-page]:not([hidden])');
    const frame = viewport.getBoundingClientRect(), slide = page.getBoundingClientRect();
    return { width: pane?.getBoundingClientRect().width, viewport: viewport.clientWidth, id: page.dataset.slideId,
      min: Number(separator?.getAttribute('aria-valuemin')), max: Number(separator?.getAttribute('aria-valuemax')),
      now: Number(separator?.getAttribute('aria-valuenow')), cursor: separator && getComputedStyle(separator).cursor,
      x: (frame.left + viewport.clientWidth / 2 - slide.left) / slide.width,
      y: (frame.top + viewport.clientHeight / 2 - slide.top) / slide.height };
  })()`);
  const canvasAnchor = (before, after) => assert.ok(
    Math.abs(after.x - before.x) < .004 && Math.abs(after.y - before.y) < .004,
    'keep the same slide point at the viewport center: ' + JSON.stringify({ before, after }));
  const awaitAnchor = (before, description) => until(async () => {
    const current = await measure();
    return Math.abs(current.x - before.x) < .004 && Math.abs(current.y - before.y) < .004 && current;
  }, description);

  await resize(1580, 925);
  await openOffice(briefing, canvas);
  await edit();
  const original = await status();
  const pages = ids(await read());
  const active = pages[3];
  await click(row(active));
  await checkSelection([active], active);
  await valueOf(zoom, '136%');
  await until(() => evaluate(ui(zoom) + '?.value === "136%"'), 'set a measured zoom before resizing the thumbnail pane');
  const start = await measure();
  assert.equal(start.cursor, 'col-resize');
  const place = await point(grip);
  const far = { x: place.x + 79, y: place.y };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...place, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...far, button: 'left', buttons: 1 });
  const dragged = await until(async () => {
    const geometry = await measure();
    return geometry.width > start.width + 66 && geometry.viewport < start.viewport - 66 && geometry;
  }, 'resize the rail and canvas while the button is still held');
  await awaitAnchor(start, 'keep the same slide point in view during the live resize');
  await shot('pptx-010-thumbnail-divider-live-resize');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...far, button: 'left', clickCount: 1 });
  const settled = await measure();
  assert.ok(Math.abs(settled.now - settled.width) < 1);
  canvasAnchor(start, settled);
  await key('Home', 36);
  await until(async () => {
    const value = await measure();
    return Math.abs(value.width - value.min) < 1 && value;
  }, 'hit the native minimum accessible width');
  const minimum = await awaitAnchor(start, 'keep the page center when the rail reaches its minimum width');
  await key('End', 35);
  await until(async () => {
    const value = await measure();
    return Math.abs(value.width - value.max) < 1 && value;
  }, 'hit the native maximum accessible width');
  const maximum = await awaitAnchor(start, 'keep the page center when the rail reaches its maximum width');
  assert.ok(maximum.width > minimum.width * 2);
  const atMax = await point(grip);
  const inside = { x: atMax.x - 66, y: atMax.y };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...atMax, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...inside, button: 'left', buttons: 1 });
  await until(async () => (await measure()).width <= maximum.width - 60, 'preview a different width before cancel');
  await key('Escape', 27);
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...inside, button: 'left', clickCount: 1 });
  assert.equal((await measure()).width, maximum.width);

  await click(ribbon + ' [role=tab][aria-label="视图"]');
  const restore = ribbon + ' button[aria-label="导航窗格"]';
  await hit('collapse the thumbnail pane from its heading', pane + ' .office-side-title button[aria-label="关闭窗格"]');
  await until(() => evaluate('!' + ui(pane) + ' && !' + ui(grip)), 'collapse the rail and its divider together');
  await awaitAnchor(start, 'keep the page center with the pane collapsed');
  await hit('restore the thumbnail pane from the View ribbon', restore);
  await until(() => evaluate(`(() => {
    const nav = ${ui(pane)}, active = ${ui(row(active))};
    const frame = nav?.getBoundingClientRect(), item = active?.getBoundingClientRect();
    return Boolean(frame && item && item.bottom <= frame.bottom + 1 && item.top >= nav.querySelector('.office-side-title').getBoundingClientRect().bottom - 1);
  })()`), 'reveal the active native thumbnail when the pane is reopened');
  await checkSelection([active], active, false);
  const restored = await awaitAnchor(start, 'keep the page center after revealing the thumbnail pane');
  canvasAnchor(settled, restored);
  assert.equal(restored.width, maximum.width);
  assert.equal((await status()).revision, original.revision);
  await reopenSavedOffice(briefing, '.document-body .slide-surface');
  await edit();
  assert.equal((await measure()).width, maximum.width);

  await resize(1280, 900);
  await toggleMax(false);
  const narrow = await until(async () => {
    const sheet = await measure();
    return sheet.width < maximum.width && sheet.width <= sheet.max && sheet;
  }, 'keep the separator within its smaller width limit in the narrow Dock');
  await hit('show the native View ribbon in the narrow Dock', ribbon + ' [role=tab][aria-label="视图"]');
  await hit('open the object list without covering the thumbnail pane', ribbon + ' button[aria-label="选择窗格"]');
  await until(() => evaluate(`(() => {
    const nav = ${ui(pane)}?.getBoundingClientRect(), divider = ${ui(grip)}?.getBoundingClientRect();
    const viewport = ${ui('.document-body')}?.getBoundingClientRect();
    return nav && divider && viewport && nav.right <= divider.left + 1 && divider.right <= viewport.left + 1;
  })()`), 'keep the thumbnail rail, divider and canvas in order in the narrow inspector layout');
  await shot('pptx-010-thumbnail-divider-narrow-inspector');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-thumbnail-divider-proof.json'),
    JSON.stringify({ start, dragged, settled, minimum, maximum, restored,
      narrow: { width: narrow.width, max: narrow.max, viewport: narrow.viewport },
    }, null, 2) + '\n');
  passed('PPTX-010');
}

export async function checkPptxThumbnailCurrentDesktop(context) {
  const { call, evaluate, hit, openOffice, passed, resize, savedChecklistSamples, shot, ui, until } = context;
  const { checkSelection, click, edit, key, point, read, status } = driver(context);
  const pageNumber = '.editor-toolbar .slide-status-tools input[aria-label="页码"]';
  await resize(1380, 790);
  await switchDesktopTheme(context, '深色', 'dark');
  await openOffice(briefing, canvas);
  await edit();
  const original = await status();
  const [first, second, third, fourth] = ids(await read());

  async function compareStates(theme) {
    await click(row(first));
    await click(row(second), { modifiers: 8 });
    await key('ArrowDown', 40);
    await checkSelection([first, second], second, third);
    const neutral = await evaluate(`getComputedStyle(${ui(row(fourth))}).backgroundColor`);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await point(row(fourth)) });
    await until(() => evaluate(`getComputedStyle(${ui(row(fourth))}).backgroundColor !== ${JSON.stringify(neutral)}`),
      'paint the hovered thumbnail separately from the selected and focused rows');
    const sample = await evaluate(`(() => {
      const current = ${ui(row(second))}, member = ${ui(row(first))}, focus = ${ui(row(third))}, hover = ${ui(row(fourth))};
      const active = getComputedStyle(current), selection = getComputedStyle(member), focused = getComputedStyle(focus);
      return { activeBorder: active.boxShadow, memberBorder: selection.boxShadow, focusColor: focused.outlineColor,
        focusWidth: focused.outlineWidth, focusVisible: focus.matches(':focus-visible'), hover: hover.matches(':hover'),
        hoveredBackground: getComputedStyle(hover).backgroundColor, activeLabel: current.getAttribute('aria-label'),
        label: current.querySelector('.office-nav-index').textContent, page: ${ui(pageNumber)}.value,
        artwork: getComputedStyle(current.querySelector('.slide-surface')).backgroundColor };
    })()`);
    assert.notEqual(sample.activeBorder, sample.memberBorder);
    assert.ok(sample.focusVisible && sample.hover);
    assert.equal(sample.focusWidth, '2px');
    assert.notEqual(sample.hoveredBackground, neutral);
    assert.ok(sample.activeLabel);
    assert.equal(sample.label, '2');
    assert.equal(sample.page, '2');
    await shot('pptx-003-current-selection-focus-hover-' + theme);
    return sample;
  }

  const dark = await compareStates('dark');
  await switchDesktopTheme(context, '浅色', 'light');
  await checkSelection([first, second], second, false);
  const light = await compareStates('light');
  assert.notEqual(light.activeBorder, dark.activeBorder);
  assert.notEqual(light.hoveredBackground, dark.hoveredBackground);
  assert.equal(light.artwork, dark.artwork);

  await key('Enter', 13);
  await checkSelection([third], third);
  assert.equal(await evaluate(ui(pageNumber) + '.value'), '3');
  const at = await point(row(fourth));
  await call('Input.dispatchMouseEvent', { type: 'mouseWheel', ...at, deltaY: 730, deltaX: 0 });
  const scrolled = await until(async () => {
    const offset = await evaluate(ui(pane) + '.scrollTop');
    return offset > 100 && offset;
  }, 'scroll the thumbnail pane while keeping the current slide in view');
  await checkSelection([third], third);

  await hit('show the presentation controls', ribbon + ' [role=tab][aria-label="放映"]');
  const launch = ribbon + ' button[aria-label="从当前页放映"]';
  await click(launch);
  const stage = '.office-slideshow[open] .office-slideshow-stage';
  await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(third)), 'start the presentation at the current editor slide');
  await hit('advance the real presentation while leaving the editor entry intact', '.office-slideshow[open] button[aria-label="下一页"]');
  await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(fourth)), 'show the changed slideshow page independently');
  await checkSelection([third], third, false);
  await hit('close the presentation and return to its editor launch control', '.office-slideshow[open] button[aria-label="关闭"]');
  await until(() => evaluate('document.activeElement === ' + ui(launch)), 'restore keyboard focus to the slideshow launcher');
  await checkSelection([third], third, false);
  assert.equal((await status()).revision, original.revision);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-thumbnail-current-proof.json'),
    JSON.stringify({ dark, light, scrolled, editor: third, slideshow: fourth }, null, 2) + '\n');
  passed('PPTX-003');
}
