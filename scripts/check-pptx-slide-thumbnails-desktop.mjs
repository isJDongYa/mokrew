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
import { resizeEditorDock } from './desktop-dock.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';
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
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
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

const sectionActions = ['重命名分节','删除分节','删除分节和幻灯片','删除所有分节','分节上移','分节下移','全部折叠','全部展开'];
const enabled = (i,key) => !(i === 0 && [37,40].includes(key) || i === 2 && key === 41);
const cases = [0,1,2].flatMap(i => [36,37,38,39,40,41].filter(key=>enabled(i,key))
  .map(key=>({i,key,file:'PPTX-15-R'+key+'-'+(i+1)+'.pptx'})));

export function preparePptxSectionMenuCopies(project) {
  for (const {file} of cases) copyFileSync(join(project,organized),join(project,file));
}

export async function checkPptxSectionContextDesktop(context) {
  const { evaluate,hit,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,ui,until,valueOf }=context;
  const {status,read,key:press,click,edit,command}=driver(context);
  await resize(1280,900);
  const dialog = 'dialog.office-section-dialog[open]';
  const records=[];
  for(const {i,key,file} of cases) {
    await openOffice(file,canvas);
    await edit();
    const original=await read(), initial=await status(), sections=roster(original), pages=ids(original);
    assert.deepEqual(sections.map(s=>s[0]),['Intake','Calibration','Review']);
    const target=section(original.sections[i].id);
    const extension = name => Buffer.from(unzipSync(readFileSync(join(project,name)))['ppt/presentation.xml'])
      .toString().match(/<p:ext uri="[^"]+"><qa:record [^>]+\/><\/p:ext>/u)?.[0];
    const retained = extension(file);
    assert.ok(retained?.includes('id="paper-copy"'));
    const action = code => item(sectionActions[code-36]);
    const choose=async code => {
      await click(target,{button:'right'});
      await until(()=>evaluate('Boolean('+ui(action(code))+')'),'section menu for '+file);
      for(let k=36;k<=43;k++) assert.equal(await evaluate(ui(action(k))+'?.disabled'),!enabled(i,k),'availability '+k+' at '+i);
      await hit('choose '+code,action(code));
    };
    const inspect = async (expected,order,label) => {
      await until(async()=>{
        const doc=await read();
        return JSON.stringify(roster(doc))===JSON.stringify(expected) && JSON.stringify(ids(doc))===JSON.stringify(order);
      },file+' '+label).catch(async error=>{throw new Error(JSON.stringify({expected,actual:roster(await read()),order,actualOrder:ids(await read())}),{cause:error})});
    };
    const expected=structuredClone(sections);
    let order=pages;
    if(key===36){
      const visible = '.document-body .slide-surface[data-document-page]';
      const active = pages[i * 2 + 1];
      await click(row(active));
      await until(() => evaluate(ui(visible)+'?.dataset.slideId === '+JSON.stringify(active)), 'navigate before folding');
      const expanded = yes=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(pane+' [data-slide-section]')+'),h=>[h.ariaExpanded,h.nextElementSibling.hidden,h.querySelector(".office-section-count").textContent])')
        .then(all=>assert.deepEqual(all,Array(3).fill([String(yes),!yes,'2'])));
      for(const action of [42,43]) {
        await choose(action);
        await expanded(action === 43);
        assert.equal(await evaluate(ui(visible)+'.dataset.slideId'), active);
      }
      assert.equal((await status()).revision,initial.revision);
      await choose(36);
      const name=dialog+' input', accept=dialog+' button[aria-label="确定"]';
      await until(()=>evaluate('Boolean('+ui(name)+')'),'open rename');
      assert.deepEqual(await evaluate('['+ui(name)+'.selectionStart,'+ui(name)+'.selectionEnd]'),[0,sections[i][0].length]);
      for(const invalid of ['   ',sections[(i+1)%3][0].toUpperCase()]){
        await valueOf(name,invalid);
        await evaluate(ui(name)+'.dispatchEvent(new Event("input",{bubbles:true}))');
        assert.ok(await evaluate(ui(accept)+'.disabled'));
      }
      await press('Escape',27);
      await until(()=>evaluate('document.activeElement === '+ui(target)),'restore section focus');
      assert.equal((await status()).revision,initial.revision);
      await choose(36);
      expected[i][0]='Station '+(i+1);
      await valueOf(name,expected[i][0]);
      await evaluate(ui(name)+'.dispatchEvent(new Event("input",{bubbles:true}))');
      await hit('set the new section name',accept+':not(:disabled)');
    }else if(key===37) {
      expected[i-1][1].push(...expected[i][1]);
      expected.splice(i,1);
      await choose(key);
    }else if(key===38){
      await choose(key);
      assert.ok(await evaluate(ui(dialog+' p')+'.textContent.includes("2 张")'));
      await hit('cancel deleting slides',dialog+' button[aria-label="取消"]');
      assert.equal((await status()).revision,initial.revision);
      await inspect(sections,pages,'cancel');
      await choose(key);
      await hit('confirm both slides',dialog+' button[aria-label="确认删除"]');
      expected.splice(i,1);
      order=expected.flatMap(s=>s[1]);
    }else if(key===39){
      expected.length=0;
      await choose(key);
    }else {
      const other=i+(key===40?-1:1);
      [expected[i],expected[other]]=[expected[other],expected[i]];
      order=expected.flatMap(s=>s[1]);
      await choose(key);
    }
    await inspect(expected,order,'execute');
    assert.equal((await status()).cursor,initial.cursor+1,'one native history step');
    await command('撤销');await inspect(sections,pages,'undo');
    await command('重做');await inspect(expected,order,'redo');
    await saveDocument();
    await reopenSavedOffice(file,canvas);
    await inspect(expected,order,'cold reopen');
    assert.equal(extension(file),retained);
    await edit();
    assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(pane+' [data-slide-section]')+').length'), expected.length);
    if(savedChecklistSamples) copyFileSync(join(project,file),join(savedChecklistSamples,file));
    records.push({key:'U-R'+key,section:i+1,file,expected,order});
    if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'section-menu.json'),JSON.stringify(records,null,2)+'\n');
    passed('PPTX '+file);
    await context.toggleMax(false);
  }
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
  await resizeEditorDock(context, () => 416);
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
  const titles = await evaluate('Array.from(document.querySelectorAll(".office-slide-outline [data-slide-id]"),e=>e.getAttribute("aria-label"))');
  assert.equal(titles.length,2);
  for (const [i,title] of titles.entries()) assert.ok(title && !levels[i].some(p=>title.includes(p.text)));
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
      initial: ids(initial), expected, sections: expectedSections, zoom: '134%', active: first, marquee: [first, second], titles, levels, selectedText,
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
      if (page.transition && page.transition.type !== 'none') markers.push('transition');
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
// Native thumbnail commands share selection and undo history with the ribbon.
const pictureDeck = 'pptx-56-native-background-picture-and-pattern.pptx';
export const pptxThumbnailBackgroundFixtures = [pictureDeck, organized];

async function thumbnailSession(context, file, summarize) {
  const { evaluate, hit, openOffice, project, reopenSavedOffice, saveDocument, savedChecklistSamples, ui, until } = context;
  const { status, read, key, click, checkSelection, edit, command } = driver(context);
  await openOffice(file, canvas);
  await edit();
  const records = [];
  const saved = savedChecklistSamples ?? project;
  const select = async (...members) => {
    for (const [i, id] of members.entries()) await click(row(id), { modifiers: i ? 4 : 0 });
    await checkSelection(members, members.at(-1));
  };
  const right = async (id, single = true) => {
    await click(row(id), { button: 'right' });
    await until(() => evaluate('Boolean(' + ui(item('设置背景格式', menu)) + ')'), 'thumbnail menu for ' + id);
    for (const label of ['新增节', '背景另存为图片']) {
      assert.equal(await evaluate(ui(item(label, menu)) + '.disabled'), !single, label);
    }
  };
  const choose = label => hit(label, item(label, menu) + ':not(:disabled)');
  async function change(tag, act, verify, cold = true) {
    const before = summarize(await read()), start = await status();
    await act();
    await until(async () => (await status()).cursor === start.cursor + 1, tag + ' one history entry')
      .catch(async cause => { throw new Error(tag + ' ' + JSON.stringify({ start: start.cursor, status: await status(),
        notice: await evaluate(ui('#notice') + '?.textContent'), picker: await evaluate('document.querySelector("dialog[open]")?.className') }), { cause }) });
    const result = await read();
    await verify(result);
    const changed = summarize(result);
    assert.notDeepEqual(before, changed);
    const matches = async expected => JSON.stringify(summarize(await read())) === JSON.stringify(expected);
    await command('撤销');
    await until(() => matches(before), tag + ' undo');
    await command('重做');
    await until(() => matches(changed), tag + ' redo');
    if (cold) {
      await saveDocument();
      await reopenSavedOffice(file, canvas);
      assert.deepEqual(summarize(await read()), changed, tag + ' reopened');
      if (savedChecklistSamples) copyFileSync(join(project, file), join(saved, tag + '.pptx'));
      await edit();
    } else {
      await command('撤销');
      await until(() => matches(before), tag + ' restore source');
    }
    records.push({ tag, changed, cold });
    writeFileSync(join(saved, file + '.json'), JSON.stringify(records, null, 2) + '\n');
    context.passed(tag);
  }
  return { status, read, key, click, checkSelection, select, right, choose, change, saved };
}

export async function checkPptxThumbnailBackgroundDesktop(context) {
  const { call, evaluate, hit, project, resize, toggleMax, ui, until, valueOf } = context;
  await resize(1450, 1020);
  const alternate = join(project, 'thumbnail-background.png');
  writeFileSync(alternate, unzipSync(readFileSync(join(project, pictureDeck)))['ppt/media/alternate-background.png']);
  const backgrounds = deck => deck.slides.map(slide => [slide.id, slide.backgroundOrigin, slide.background.fill.kind,
    slide.background.fill.color ?? null, slide.background.fill.mode ?? null, slide.background.fill.partPath ?? null]);
  const work = await thumbnailSession(context, pictureDeck, backgrounds);
  const source = await work.read();
  const [a, b, c, d] = ids(source);
  const initial = backgrounds(source);
  const swap = async ids => {
    await work.select(...ids);
    await work.right(ids[0], ids.length === 1);
    await work.choose('更换背景图片');
    const picker = '.path-picker[open]';
    const address = ui(picker + ' .path-picker-toolbar input');
    await until(() => evaluate('Boolean(' + address + ')'), 'open native picture picker');
    await evaluate('(() => {const field=' + address + '; field.value=' + JSON.stringify(project) + ';field.form.requestSubmit()})()');
    await hit('pick the alternate fixture', picker + ' .path-picker-list[aria-busy="false"] .path-picker-row[data-path=' + JSON.stringify(alternate) + ']');
    await hit('confirm the bitmap', picker + ' .path-picker-accept:not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), 'finish selecting alternate background');
  };
  await work.change('U-R30-single', () => swap([a]), deck => {
    const after = backgrounds(deck);
    assert.notEqual(after[0][5], initial[0][5]);
    assert.deepEqual(after.slice(1), initial.slice(1));
  });
  await work.change('U-R30-multi', () => swap([b, d]), deck => {
    const after = backgrounds(deck);
    for (const page of [1, 3]) {
      assert.equal(after[page][4], 'stretch');
      assert.notEqual(after[page][5], initial[page][5]);
    }
    assert.deepEqual(after[2], initial[2]);
  });
  for (const members of [[a], [b, d]]) {
    const tag = members.length === 1 ? 'U-R31-single' : 'U-R31-multi';
    const before = backgrounds(await work.read());
    await work.change(tag, async () => {
      await work.select(...members);
      await work.right(members[0], members.length === 1);
      await work.choose('删除背景图片');
    }, deck => {
      for (const [index, slide] of deck.slides.entries()) {
        if (!members.includes(slide.id)) assert.deepEqual(backgrounds(deck)[index], before[index]);
        else {
          assert.equal(slide.directBackground, undefined);
          assert.notEqual(slide.backgroundOrigin, 'slide');
          assert.ok(slide.background.fill.kind);
        }
      }
    });
  }
  assert.deepEqual(backgrounds(await work.read())[3], initial[3]);
  await work.select(c);
  await work.right(c);
  assert.equal(await evaluate(ui(item('删除背景图片', menu)) + '.disabled'), true);
  await work.key('Escape', 27);
  await toggleMax(false);
  await checkThumbnailBackgroundScope(context, backgrounds);
}
async function checkThumbnailBackgroundScope(context, backgrounds) {
  const { call, evaluate, hit, toggleMax, ui, until, valueOf } = context;
  const work = await thumbnailSession(context, organized, backgrounds);
  const doc = await work.read(), [first, second] = ids(doc);
  assert.ok(doc.slides[0].elements.length >= 3);
  for (const [scope, color] of [['current', '#38268B'], ['selected', '#239147'], ['all', '#ad3277']]) {
    const before = backgrounds(await work.read());
    await work.change('U-R33-' + scope, async () => {
      const selected = scope === 'current' ? [first] : [first, second];
      await work.select(...selected);
      await work.right(first, selected.length === 1);
      await work.choose('设置背景格式');
      const panel = '.office-slide-background-picker';
      const target = panel + ' input[aria-label="背景颜色"]';
      await until(() => evaluate('Boolean(' + ui(target) + ')'), 'format selected slide backgrounds');
      if (scope === 'selected') await valueOf(panel + ' select[aria-label="应用范围"]', scope);
      await valueOf(target, color);
      await evaluate(ui(target) + '.dispatchEvent(new Event("input",{bubbles:true}))');
      await hit('apply selected scope', panel + ' button[aria-label="' + (scope === 'all' ? '全部应用' : '应用背景') + '"]');
    }, deck => {
      const untilIndex = scope === 'all' ? doc.slides.length : scope === 'current' ? 1 : 2;
      for (const [i, page] of backgrounds(deck).entries()) {
        if (i < untilIndex) assert.equal(page[3].toLowerCase(), color.toLowerCase());
        else assert.deepEqual(page, before[i]);
      }
    });
  }
  await work.select(first);
  const beforeExport = await work.status();
  const output = join(work.saved, 'Slide 1-background.png');
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: work.saved });
  try {
    await work.right(first);
    await work.choose('背景另存为图片');
    await until(() => existsSync(output), 'background image download');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const image = await loadImage(readFileSync(output));
  const ctx = createCanvas(image.width, image.height).getContext('2d');
  ctx.drawImage(image, 0, 0);
  const pixels = ctx.getImageData(0, 0, image.width, image.height).data;
  assert.ok(image.width >= 720 && image.height >= 540);
  for (let i = 0; i < pixels.length; i += 4) {
    if (pixels[i] !== 173 || pixels[i+1] !== 50 || pixels[i+2] !== 119 || pixels[i+3] !== 255) {
      throw new Error('Non-background pixel at ' + i/4);
    }
  }
  assert.equal((await work.status()).revision, beforeExport.revision);
  context.passed('U-R32', image.width + 'x' + image.height, '#AD3277', 'no ordinary shapes');
  await toggleMax(false);
}
export async function checkPptxThumbnailActionsDesktop(context) {
  const { hit, evaluate, resize, ui, until, valueOf } = context;
  await resize(1450, 1020);
  const contents = slide => [slide.notes?.text, slide.elements.map(e => [e.id, e.text ?? '', e.bounds])];
  const summarize = deck => ({ sections: roster(deck), slides: deck.slides.map(slide =>
    [slide.id, slide.layout.partPath, Boolean(slide.hidden), ...contents(slide)]) });
  const work = await thumbnailSession(context, organized, summarize);
  const initial = await work.read();
  const [a, b, c, d, e, f] = ids(initial);
  const invoke = async (members, caption) => {
    await work.select(...members);
    await work.right(members.at(-1), members.length === 1);
    await work.choose(caption);
  };
  const slide = (deck, id) => deck.slides.find(item => item.id === id);
  const original = id => slide(initial, id);
  await work.change('U-R29', async () => {
    await invoke([b], '新增节');
    const dialog = 'dialog.office-section-dialog[open]';
    const name = dialog + ' input';
    await until(() => evaluate('Boolean(' + ui(name) + ')'), 'show the new section form');
    await valueOf(name, 'Dispatch');
    await evaluate(ui(name) + '.dispatchEvent(new Event("input",{bubbles:true}))');
    await hit('name new section', dialog + ' button[aria-label="确定"]:not(:disabled)');
  }, deck => {
    assert.deepEqual(ids(deck), ids(initial));
    assert.deepEqual(roster(deck), [['Intake', [a]], ['Dispatch', [b]], ...roster(initial).slice(1)]);
  });
  for (const members of [[a], [b, c]]) {
    await work.change('U-R35-' + members.length, () => invoke(members, '重设幻灯片'), deck => {
      for (const id of members) {
        const current = slide(deck, id);
        const title = current.elements[0];
        const layout = deck.layouts.find(entry => entry.partPath === current.layout.partPath);
        const target = layout.effectiveElements.find(e => e.placeholder?.type === 'title');
        assert.deepEqual(title.bounds, target.bounds);
        assert.notDeepEqual(title.bounds, original(id).elements[0].bounds);
        assert.equal(title.text, original(id).elements[0].text);
        assert.deepEqual(contents(current)[1].slice(1), contents(original(id))[1].slice(1));
      }
      assert.deepEqual(contents(slide(deck, d)), contents(original(d)));
    });
    const path = initial.layouts.find(layout => layout.type === 'obj').partPath;
    await work.change('U-R34-' + members.length, async () => {
      await invoke(members, '版式');
      await hit('apply content layout', picker + ' [data-layout-part=' + JSON.stringify(path) + ']');
    }, deck => {
      for (const id of members) {
        assert.equal(slide(deck, id).layout.partPath, path);
        const nonPlaceholders = page => page.elements.filter(e => !e.placeholder).map(e => [e.id, e.bounds, e.text]);
        assert.deepEqual(nonPlaceholders(slide(deck, id)), nonPlaceholders(original(id)));
        const added = slide(deck, id).elements.filter(e => !original(id).elements.some(o => o.id === e.id));
        assert.ok(added.every(e => e.placeholder));
      }
      assert.equal(slide(deck, d).layout.partPath, original(d).layout.partPath);
    });
  }
  for (const members of [[a], [b, c]]) {
    const before = await work.read();
    const pos = ids(before).indexOf(members.at(-1)) + 1;
    await work.change('U-R25-' + members.length, () => invoke(members, '新建幻灯片'), async deck => {
      const inserted = deck.slides[pos];
      assert.equal(deck.slides.length, before.slides.length + 1);
      assert.deepEqual(ids(deck).filter(id => id !== inserted.id), ids(before));
      assert.equal(inserted.layout.partPath, before.slides[pos - 1].layout.partPath);
      const group = deck.sections.find(section => section.slideIds.includes(members.at(-1)));
      assert.ok(group.slideIds.includes(inserted.id));
      await work.checkSelection([inserted.id], inserted.id);
    });
  }

  for (const members of [[a], [b, c]]) {
    const before = await work.read(), pos = ids(before).indexOf(members.at(-1)) + 1;
    await work.change('U-R26-' + members.length, () => invoke(members, members.length === 1 ? '复制幻灯片' : '复制所选幻灯片'),
      async deck => {
        const copies = deck.slides.slice(pos, pos + members.length);
        assert.deepEqual(ids(deck).filter(id => ids(before).includes(id)), ids(before));
        assert.equal(deck.slides.length, before.slides.length + members.length);
        assert.deepEqual(copies.map(contents), members.map(id => contents(slide(before, id))));
        await work.checkSelection(copies.map(s => s.id), copies.at(-1).id);
      });
  }
  for (const count of [1, 2]) {
    const before = await work.read(), members = ids(before).slice(1, count+1);
    await work.change('U-R28-' + count, () => invoke(members, '隐藏幻灯片'), async deck => {
      for (const id of ids(deck)) {
        assert.equal(slide(deck, id).hidden, members.includes(id) || slide(before, id).hidden);
        if (members.includes(id)) await until(() => evaluate('Boolean(' + ui(row(id) + ' [data-slide-thumbnail-status="hidden"]') + ')'),
          'show hidden status for ' + id);
      }
      const next = deck.slides.slice(1).find(page => !page.hidden);
      await invoke([a], '从此页放映');
      const stage = '.office-slideshow[open] .office-slideshow-stage';
      await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(a)), 'slide show starts on page 1');
      await hit('advance past hidden pages', '.office-slideshow[open] button[aria-label="下一页"]');
      await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(next.id)), 'skip hidden pages only');
      await hit('close slide show', '.office-slideshow[open] button[aria-label="关闭"]');
    });
  }
  for (const members of [[c], [f], [b, e]]) {
    const before = ids(await work.read()), remain = before.filter(id => !members.includes(id));
    const cursor = before.slice(0, before.indexOf(members.at(-1))).filter(id => !members.includes(id)).length;
    const active = remain[Math.min(cursor, remain.length - 1)];
    await work.change('U-R27-' + members.join('-'), () => invoke(members, '删除幻灯片'), async deck => {
      assert.deepEqual(ids(deck), remain);
      await work.checkSelection([active], active);
    });
  }
  await context.toggleMax(false);
}
export async function checkPptxThumbnailKeysDesktop(context) {
  const { call, evaluate, hit, resize, ui, until } = context;
  await resize(1320, 830);
  const summary = deck => deck.slides.map(s => [s.id, s.notes?.text, s.layout.partPath, s.elements.map(e => [e.id, e.text ?? ''])]);
  const work = await thumbnailSession(context, briefing, summary);
  const before = await work.read(), pages = ids(before), [a, b, c] = pages;
  assert.equal(pages.length, 12);
  const statusPage = '.editor-toolbar .slide-status-tools input[aria-label="页码"]';
  const checkPage = async page => {
    const id = pages[page-1];
    await work.checkSelection([id], id);
    await until(() => evaluate('(() => {const r=' + ui(row(id)) + '.getBoundingClientRect(), p=' + ui(pane) +
      '.getBoundingClientRect(), top=' + ui(pane + ' .office-side-title') +
      '.getBoundingClientRect().bottom; return Math.round(r.top) >= Math.round(top) && Math.round(r.bottom) <= Math.round(p.bottom) && ' +
      ui(statusPage) + '.value === "' + page + '"})()'),
      'slide and status agree, thumbnail visible for page ' + page).catch(async cause => {
        const info = await evaluate('[' + ui(row(id)) + '.getBoundingClientRect().toJSON(),' +
          ui(pane) + '.getBoundingClientRect().toJSON(),' + ui(statusPage) + '?.value]');
        throw new Error('page ' + page + ' ' + JSON.stringify(info), { cause });
      });
  };
  await work.select(b);
  for (const [key, code, page] of [['ArrowUp',38,1],['ArrowDown',40,2],['PageDown',34,3],['PageUp',33,2],
    ['Home',36,1],['End',35,12],['Home',36,1]]) {
    await work.key(key, code);
    await checkPage(page);
  }
  context.passed('U-R01', 'U-R02 navigation', 'U-R03 bounds');
  await work.click(row(c), { modifiers: 8 });
  await work.checkSelection([a,b,c],c);
  await work.right(b,false);
  assert.ok(await evaluate('Boolean(' + ui(item('复制所选幻灯片', menu) + ':not(:disabled)') + ')'));
  await work.key('Escape',27);
  await work.select(a,c);
  await work.click(row(c), { modifiers: 4 });
  await work.checkSelection([a],c);
  await work.click(row(a), { modifiers: 4 });
  await work.checkSelection([a],a);
  context.passed('U-R05 additive and deselection');
  const invoke = async (members, label) => {
    await work.select(...members);
    await work.right(members.at(-1), members.length === 1);
    await work.choose(label);
  };
  await work.change('U-R04', async () => {
    await work.select(a);
    await work.click(row(c), { modifiers: 8 });
    await work.right(b,false);
    await work.choose('复制所选幻灯片');
  }, deck => {
    assert.equal(deck.slides.length,15);
    assert.deepEqual(summary(deck).slice(3,6).map(p=>p.slice(1)),summary(before).slice(0,3).map(p=>p.slice(1)));
  });
  const idsFromRange = ids(await work.read()).slice(3,6);
  await work.change('restore-12', () => invoke(idsFromRange, '删除幻灯片'), deck => assert.deepEqual(summary(deck),summary(before)));
  for (const isCopy of [true,false]) {
    const tag = isCopy ? 'U-R06' : 'U-R07';
    await work.change(tag, async () => {
      await work.select(b);
      if (isCopy) await work.key('d',68,4);
      else await work.key('Enter',13);
    }, async deck => {
      assert.equal(deck.slides.length,13);
      const newId = deck.slides[2].id;
      assert.ok(!pages.includes(newId));
      assert.deepEqual(ids(deck).filter(id => id !== newId), pages);
      assert.equal(deck.slides[2].layout.partPath, before.slides[1].layout.partPath);
      if (isCopy) assert.deepEqual(summary(deck)[2].slice(1),summary(before)[1].slice(1));
      await work.checkSelection([newId],newId);
    });
    const added = (await work.read()).slides[2].id;
    await work.change('restore-' + tag, () => invoke([added], '删除幻灯片'), deck => assert.deepEqual(summary(deck),summary(before)));
  }
  await context.toggleMax(false);
}

export async function checkPptxThumbnailTextKeysDesktop(context) {
  const { evaluate, call, hit, ui, until } = context;
  await context.resize(1320, 830);
  const work = await thumbnailSession(context, briefing, deck => deck.slides.map(s =>
    [s.id, s.notes?.text, s.elements.map(e => [e.id, e.text ?? ''])]));
  const before = await work.read();
  const [a,b] = ids(before);
  const shape = '.document-body .slide-surface[data-document-page="2"] [data-slide-shape="2"]';
  const editor = shape + ' [data-slide-inline-editor]';
  const title = deck => deck.slides[1].elements.find(e => e.id === '2').text;
  const source = title(before);
  assert.equal(source,'Handoff checklist');
  await work.select(b);
  const enterTitle = async () => {
    const point = await until(() => evaluate('(() => { const root=' + ui(shape) + '; if (!root) return; ' +
      'const walker = document.createTreeWalker(root,NodeFilter.SHOW_TEXT); for(let node; node=walker.nextNode();) {' +
      'if (!node.textContent.includes("Handoff")) continue; const range=document.createRange();' +
      'range.setStart(node,1);range.setEnd(node,2);const r=range.getBoundingClientRect();' +
      'if (r.width>0) return {x:r.x+r.width/2,y:r.y+r.height/2}; } })()'), 'title has native visible text');
    for (const clickCount of [1,2]) for (const type of ['mousePressed','mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, ...point, button:'left', buttons:type === 'mousePressed' ? 1 : 0, clickCount });
    }
    await until(() => evaluate('document.activeElement === ' + ui(editor)), 'double-click entered Handoff checklist');
  };
  const rewrite = async () => {
    await enterTitle();
    await call('Input.dispatchKeyEvent', { type:'rawKeyDown', key:'a', code:'KeyA', windowsVirtualKeyCode:65, modifiers:4, commands:['selectAll'] });
    await call('Input.dispatchKeyEvent', { type:'keyUp', key:'a', code:'KeyA', windowsVirtualKeyCode:65, modifiers:4 });
    await call('Input.insertText', { text:'Mokrew PPTX 03' });
    const current = async () => evaluate(ui(editor) + '?.textContent');
    assert.equal(await current(),'Mokrew PPTX 03');
    await work.key('z',90,4);
    assert.equal(await current(),source);
    await work.key('z',90,12);
    assert.equal(await current(),'Mokrew PPTX 03');
  };
  await rewrite();
  await work.key('z',90,4);
  await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  assert.equal(await evaluate('window.getSelection().toString()'),source);
  assert.equal(await evaluate('Boolean('+ui('.office-slide-quick-tools')+')'),false,'undo should not reopen floating controls');
  await work.key('Escape',27);
  await until(() => evaluate('!' + ui(editor) + ' && ' + ui(shape) + '?.querySelectorAll(".office-slide-resize-handle").length === 8 && Boolean(' +
    ui(shape + ' .office-slide-rotate-handle') + ')'), 'return to title handles').catch(async cause => {
      const info = await evaluate(`(() => {
        const owner=${ui(shape)};
        return { active:document.activeElement?.className,text:owner?.textContent,editing:!!${ui(editor)}, shape:owner?.className,
          handles:owner?.querySelectorAll('.office-slide-resize-handle').length, rotate:!!owner?.querySelector('.office-slide-rotate-handle'),
          toolbar:[...document.querySelectorAll('.document-ribbon [role=tab]')].map(t=>t.getAttribute('aria-label')) };
      })()`);
      throw new Error('First Escape '+JSON.stringify(info),{cause});
    });
  await work.key('Escape',27);
  await until(() => evaluate('!' + ui(shape + '.office-active-object')), 'second Escape deselects title');
  await until(() => evaluate(`![...document.querySelectorAll('.document-ribbon [role=tab]')].some(t=>
    ['绘图工具','文本工具'].includes(t.getAttribute('aria-label')) && t.getClientRects().length)`),'hide shape and text context tabs');
  assert.equal(title(await work.read()), source);
  context.passed('U-R16 Escape restores handles, second Escape hides contextual tabs');
  await work.change('U-R15', async () => {
    await rewrite();
    await work.key('Enter',13,4);
  }, deck => assert.equal(title(deck),'Mokrew PPTX 03'));
  await work.change('U-R07-paragraph', async () => {
    await work.select(b);
    await hit('select title',shape);
    await evaluate(ui(shape) + '.focus()');
    await work.key('F2',113);
    await until(() => evaluate('document.activeElement === ' + ui(editor)), 'keyboard edit of title');
    await work.key('PageDown',34);
    assert.equal(await evaluate('document.activeElement === ' + ui(editor)),true);
    await work.key('Enter',13);
    assert.equal(await evaluate('document.activeElement === ' + ui(editor)),true);
    await call('Input.insertText', { text:'Paragraph 2' });
    await work.key('Enter',13,2);
  }, deck => {
    assert.equal(deck.slides.length,12);
    assert.equal(title(deck),'Mokrew PPTX 03\nParagraph 2');
  });
  const notes = '.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
  const original = before.slides[6].notes.text;
  const seventh = before.slides[6].id, last = before.slides.at(-1).id;
  await work.change('U-R21', async () => {
    await work.select(seventh);
    if (!await evaluate('Boolean(' + ui(notes) + ')')) await hit('show speaker notes','.slide-status-tools button[aria-label="显示讲者备注"]');
    await until(() => evaluate(ui(notes)+'?.value === '+JSON.stringify(original)), 'load page 7 notes');
    await evaluate('(() => { const n=' + ui(notes) + '; n.focus(); n.setSelectionRange(n.value.length,n.value.length) })()');
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,text:'\r'});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
    await call('Input.insertText',{text:'Local field note'});
    await work.select(last);
    await until(() => evaluate(ui(notes)+'?.value === '+JSON.stringify(before.slides.at(-1).notes.text)), 'show only page 12 notes');
    await work.select(seventh);
    await until(() => evaluate(ui(notes)+'?.value === '+JSON.stringify(original+'\nLocal field note')), 'page 7 note returns');
  }, deck => {
    assert.equal(deck.slides.length,12);
    assert.equal(deck.slides[6].notes.text,original+'\nLocal field note');
    assert.equal(title(deck),'Mokrew PPTX 03\nParagraph 2');
  });
  await context.toggleMax(false);
}
export async function checkPptxStatusNavigationDesktop(context) {
  const { call, evaluate, hit, mouseClick, openOffice, passed, resize, savedChecklistSamples, ui, until, valueOf } = context;
  const { status, read, key, edit, point } = driver(context);
  const bar = '.slide-status-tools:not([hidden]) ';
  const button = title => bar+'button[aria-label="'+title+'"]';
  const notes = button('显示讲者备注'), comments = button('批注窗格'), show = button('从当前页放映');
  const note = '.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
  const draft = '.form-popover textarea[aria-label="批注内容"]';
  const pageInput = bar+'input[aria-label="页码"]';
  const slider = bar+'.slide-zoom-slider', field = bar+'input[data-zoom]';
  const view = '.document-body';
  const present = '.office-slideshow[open]';
  const stage = present+' .office-slideshow-stage';
  const see = (selector,yes=true)=>until(()=>evaluate('Boolean('+ui(selector)+')==='+yes),selector+' visibility '+yes);
  const check = (selector,prop,expected) => until(()=>evaluate(ui(selector)+'?.'+prop+'==='+JSON.stringify(expected)),selector+' '+prop+' '+expected);
  const go = async page => {
    await valueOf(pageInput,String(page));
    await check(pageInput,'value',String(page));
    await see('.document-body .slide-surface[data-document-page="'+page+'"]:not([hidden])');
  };
  const evidence = {};
  await resize(1520,950);
  await openOffice(briefing,canvas);
  await edit();
  const original = await status(), deck = await read();
  await go(2);
  if (await evaluate('Boolean('+ui(note)+')')) await mouseClick(notes);
  await see(note,false);
  await mouseClick(notes);
  await check(note,'value',deck.slides[1].notes.text);
  await mouseClick(comments);
  await hit('create local draft','.office-properties:not([hidden]) button[aria-label="新建页批注"]:not(:disabled)');
  await see(draft);
  await mouseClick(draft);
  await call('Input.insertText',{text:'Local only, cancel this draft'});
  await check(draft,'value','Local only, cancel this draft');
  await key('F5',116,8);
  assert.equal(await evaluate('Boolean('+ui(present)+')'),false);
  await hit('cancel local review draft','.form-popover button[aria-label="取消"]');
  await see(draft,false);
  await mouseClick(comments);
  await check(note,'value',deck.slides[1].notes.text);
  assert.equal((await status()).revision,original.revision);
  assert.deepEqual((await read()).slides[1].comments,deck.slides[1].comments);
  assert.deepEqual((await read()).slides[1].modernComments,deck.slides[1].modernComments);
  evidence.R22={before:original.revision,after:(await status()).revision,slide:deck.slides[1].id};
  passed('U-R22 speaker notes, local draft and cancel');
  const starts = [];
  for (const mode of ['status','current','first']) {
    await go(2);
    if (mode==='status') await mouseClick(show);
    else { await mouseClick(row(deck.slides[1].id)); await key('F5',116,mode==='first'?0:8) }
    const id=deck.slides[mode==='first'?0:1].id;
    await check(stage,'dataset.slideId',id);
    starts.push([mode,id]);
    await mouseClick(present+' button[aria-label="关闭"]');
    await see(present,false);
  }
  await go(7);
  const sliderPoint = f=>point(slider,.5,f);
  const zoom = value => check(field,'value',String(value)+'%');
  const measure = () => evaluate(`(() => {
    const view=${ui(view)}, surface=view.querySelector('.slide-surface[data-document-page="7"]');
    return { percentage:${ui(field)}.value,slider:${ui(slider)}.valueAsNumber, width:surface.getBoundingClientRect().width,
      scrollWidth:view.scrollWidth,clientWidth:view.clientWidth,scrollHeight:view.scrollHeight,clientHeight:view.clientHeight,
      fit:${ui(button('适应整页'))}.ariaPressed };
  })()`);
  await valueOf(field,'80%');
  await zoom(80);
  await mouseClick(button('放大'));
  await zoom(90);
  await mouseClick(button('缩小'));
  await zoom(80);
  await valueOf(field,'1%');
  await zoom(10);
  await check(button('缩小'),'disabled',true);
  await valueOf(field,'423%');
  await zoom(400);
  await check(button('放大'),'disabled',true);
  const large = await measure();
  assert.ok(large.scrollWidth>large.clientWidth && large.scrollHeight>large.clientHeight);
  await mouseClick(button('适应整页'));
  await until(async ()=>(await measure()).fit==='true','activate automatic fit');
  const fitted = await measure();
  const move = (type,p) => call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  await move('mousePressed',await sliderPoint(.13));
  const a = await measure();
  await move('mouseMoved',await sliderPoint(.44));
  const b = await measure();
  await move('mouseMoved',await sliderPoint(.81));
  const c = await measure();
  await move('mouseReleased',await sliderPoint(.81));
  assert.ok(a.slider<b.slider && b.slider<c.slider && a.width<b.width && b.width<c.width,JSON.stringify({a,b,c}));
  for (const item of [a,b,c]) {
    assert.equal(item.fit,'false');
    assert.equal(item.percentage,item.slider+'%');
  }
  await mouseClick(button('适应整页'));
  await until(async()=> (await measure()).percentage===fitted.percentage,'restore fit');
  evidence.R24={fitted,large,drag:[a,b,c]};
  passed('U-R24 zoom step, limits, pointer drag, automatic fit');
  await resize(518,720);
  const compact = button('页面与缩放');
  await until(()=>evaluate(ui(compact)+'.getClientRects().length>0'),'overflow in small view');
  await mouseClick(compact);
  await until(()=>evaluate('!!document.querySelector(".slide-page-view input[data-zoom]")?.getClientRects().length'),'restore compact zoom controls');
  await key('Escape',27);
  await resize(1520,950);
  await check(pageInput,'value','7');
  assert.equal((await status()).revision,original.revision);
  evidence.R23={starts,number:7};
  passed('U-R23 stage, F5, Shift+F5, compact view');
  if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'status-navigation.json'),JSON.stringify(evidence,null,2)+'\n');
  await context.toggleMax(false);
}
export async function checkPptxThumbnailBoundsDesktop(context) {
  const { openOffice, evaluate, until, resize, ui, passed, reopenSavedOffice, savedChecklistSamples } = context;
  const { click,edit,key,read,drag,point,status,checkSelection }=driver(context);
  const field = '.slide-status-tools input[aria-label="页码"]';
  await resize(1480,1020);
  await openOffice(briefing,canvas);
  await edit();
  const pages = ids(await read()), [a,b,c,d] = pages;
  const results = [];
  for (const n of [12,1]) {
    const tag='U-R03 '+n, id=pages[n-1];
    await click(row(b));
    await key(n===1?'Home':'End',n===1?36:35);
    await checkSelection([id],id);
    await until(()=>evaluate(`(() => {
      const nav=${ui(pane)};
      return ${ui(field)}.value==="${n}" && ${n===1?'nav.scrollTop<=1':'nav.scrollTop>=nav.scrollHeight-nav.clientHeight-1'};
    })()`),tag+' scroll boundary');
    await reopenSavedOffice(briefing,'.document-body .slide-surface');
    await edit();
    const current=await evaluate(ui(field)+'.value');
    results.push({expected:n,current});
    assert.equal(current,String(n),tag+' after reopen');
    await until(()=>evaluate(ui(row(id))+'?.getAttribute("aria-current")==="page"'),tag+' selected after opening');
    passed(tag+' limits and current page on reopen');
  }
  if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'boundaries.json'),JSON.stringify(results,null,2)+'\n');
  await context.toggleMax(false);
  const track = await thumbnailSession(context,briefing,deck=>deck.slides.map(s=>[s.id,s.notes?.text,s.elements.map(x=>[x.id,x.text])]));
  const expected=pages.filter(id=>id!==b);
  expected.splice(3,0,b);
  await track.select(b);
  const start=await status();
  await drag(row(b),async gesture=>{
    await gesture.over(await point(row(d),.74));
    await until(()=>evaluate(ui(row(d))+'.dataset.slideDrop==="after"'),'show drop after original fourth');
    await gesture.over(await point(canvas.replace('page="1"','page="2"')));
    await until(()=>evaluate('!document.querySelector("[data-slide-drop]")'),'drag outside of page list cancels the marker');
  });
  assert.equal((await status()).revision,start.revision);
  assert.deepEqual(ids(await read()),pages);
  await track.change('U-R08',async()=>{
    await drag(row(b),async gesture=>{
      await gesture.over(await point(row(d),.74));
      await until(()=>evaluate(ui(row(d))+'.dataset.slideDrop==="after"'),'drop line after page 4');
      await gesture.drop();
    });
  },async deck=>{
    assert.deepEqual(ids(deck),expected);
    assert.ok(deck.slides[3].elements.some(item=>item.text==='Handoff checklist'));
    await until(()=>evaluate(ui(field)+'.value==="4"'),'page 4 active after reorder');
  });
  await context.toggleMax(false);
}
export async function checkPptxThumbnailInsertDesktop(context) {
  const { evaluate, hit, resize, ui, until, passed } = context;
  await resize(1560,1000);
  const track = await thumbnailSession(context,organized,deck=>({
    sections:roster(deck),slides:deck.slides.map(s=>[s.id,s.layout.partPath,s.elements.map(e=>[e.id,e.text])]),
  }));
  const { status,read,select,click,key }=track;
  const source=await read(), initial=await status();
  const pages=ids(source), active=pages[1];
  await select(active);
  const header = section(source.sections[0].id);
  const all = async (label, open) => {
    await click(header,{button:'right'});
    await hit(label,item(label,menu));
    await until(()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(pane+' [data-slide-section]')+'),h=>h.ariaExpanded==="'+open+'" && h.nextElementSibling.hidden!=='+open+').filter(Boolean).length === 3'),label);
  };
  await all('全部折叠',false);
  const sorter='.office-slide-sorter[open]';
  const titles=sorter+' [data-sorter-section] > button';
  const start=async expected=>{
    await hit('open the sorter from status bar','.slide-status-tools [aria-label="幻灯片浏览"]');
    await until(()=>evaluate('JSON.stringify(Array.from(document.querySelectorAll('+JSON.stringify(titles)+'),h=>h.ariaExpanded))===\''+JSON.stringify(expected.map(String))+'\''),'sorter agrees with thumbnail sections');
  };
  const close=async()=>{
    await hit('close sorter',sorter+' button[aria-label="关闭"]');
    await until(()=>evaluate('!'+ui(sorter)),'sorter closed');
  };
  await start([false,false,false]);
  assert.equal(await evaluate(ui(sorter+' [aria-selected=true][data-sorter-slide]')+'.dataset.sorterSlide'),active);
  assert.match(await evaluate(ui(sorter+' [role=status]')+'.textContent'),/1 页已收起/u);
  await click(titles);
  await close();
  assert.equal(await evaluate(ui(header)+'.ariaExpanded'),'true');
  assert.equal(await evaluate(ui(row(active))+'.getAttribute("aria-current")'),'page');
  await start([true,false,false]);
  await close();
  await all('全部展开',true);
  await start([true,true,true]);
  await close();
  assert.equal((await status()).revision,initial.revision);
  passed('U-R13 collapsed selection, bidirectional fold, reopen sorter, expand all');
  await click(pane+' button[aria-label="大纲"]');
  assert.equal(await evaluate(ui(row(pages[0]))+'.getAttribute("aria-label")'),'Arrival checks');
  await click(pane+' button[aria-label="缩略图"]');
  const plus = pane+' .office-slide-nav-add';
  for(const blank of [true,false]) {
    await select(active);
    const layout=source.layouts.find(l=>blank ? l.type==='blank' : l.name==='Section Header');
    assert.ok(layout);
    const option=picker+' [data-layout-part='+JSON.stringify(blank?'':layout.partPath)+']';
    const open=async()=>{
      await click(plus);
      await until(()=>evaluate('Boolean('+ui(option)+' && '+ui(item('从文稿插入幻灯片',picker))+')'),'bottom picker '+layout.name);
    };
    const start=await status();
    await open(); await key('Escape',27);
    await until(()=>evaluate('!'+ui(picker)),'cancel layout picker');
    assert.equal((await status()).revision,start.revision);
    const before=await read();
    await track.change(blank?'U-R09-blank':'U-R09-layout',async()=>{
      await open();
      await click(option);
    },async deck=>{
      const extra=deck.slides[2];
      const expected=ids(before);
      expected.splice(2,0,extra.id);
      assert.deepEqual(ids(deck),expected);
      assert.equal(extra.layout.partPath,layout.partPath);
      assert.deepEqual(deck.sections[0].slideIds,[...pages.slice(0,2),extra.id,...before.sections[0].slideIds.slice(2)]);
    });
  }
  await context.toggleMax(false);
}
const copyFixture='pptx-01-U-R18.pptx';
export function preparePptxTitleCopy(project) {
  copyFileSync(join(project,briefing),join(project,copyFixture));
}

export async function checkPptxCanvasKeysDesktop(context) {
  const {call,evaluate,resize,ui,until,savedChecklistSamples}=context;
  await resize(1540,1000);
  const content=deck=>deck.slides[1].elements.map(e=>[e.id,e.text??'',e.bounds]);
  let work=await thumbnailSession(context,briefing,content);
  const deck=await work.read(), page=deck.slides[1];
  const start=content(deck), title=page.elements.find(s=>s.text==='Handoff checklist');
  assert.equal(title.id,'2');
  const pageNode='.document-body .slide-surface[data-document-page="2"]';
  const shape=id=>pageNode+' [data-slide-shape='+JSON.stringify(id)+']';
  const active=id=>until(()=>evaluate('Boolean('+ui(shape(id)+'.office-active-object')+' && '+ui(shape(id))+'?.contains(document.activeElement))'),'focus object '+id);
  const mouse=(type,p)=>call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const pickup=async()=>{
    await work.select(page.id);
    const from=await until(()=>evaluate('(() => { const o='+ui(shape(title.id))+'; if(!o)return; '+
      'const b=o.querySelector("[data-slide-text-offset]")?.getBoundingClientRect(); if(!b?.width)return; '+
      'const x=b.left+3,y=b.top+b.height/2;if(o.contains(document.elementFromPoint(x,y)))return {x,y}})()'),'select title at first character');
    await mouse('mousePressed',from);await mouse('mouseReleased',from);
    if (await evaluate('Boolean('+ui(shape(title.id)+' [data-slide-inline-editor]')+')')) await work.key('Escape',27);
    await active(title.id);
    return until(()=>evaluate('(() => {const r='+ui(shape(title.id)+' > .office-slide-move-border rect')+'.getBoundingClientRect();'+
      'const x=r.left+r.width*.31,y=r.top+1; if(document.elementFromPoint(x,y)?.matches(".office-slide-move-border rect"))return {x,y};})()'),'hit title border, not handle');
  };
  const moved=await pickup();
  const size=await evaluate('(()=>{const b='+ui(pageNode)+'.getBoundingClientRect();return {width:b.width,height:b.height}})()');
  await work.change('U-R17',async()=>{
    await mouse('mousePressed',moved);
    for (const t of [.2,.45,.7,1]) await mouse('mouseMoved',{x:moved.x+size.width*.025*t,y:moved.y+size.height*.1*t});
    await mouse('mouseReleased',{x:moved.x+size.width*.025,y:moved.y+size.height*.1});
  },async deck=>{
    const now=deck.slides[1].elements.find(s=>s.id===title.id).bounds;
    const sub=deck.slides[1].elements.find(s=>s.id==='3').bounds;
    assert.ok(now.x>title.bounds.x && now.y>title.bounds.y);
    assert.equal(now.width,title.bounds.width);
    assert.equal(now.height,title.bounds.height);
    assert.ok(now.y<sub.y+sub.height && now.y+now.height>sub.y);
    assert.deepEqual(content(deck).filter(x=>x[0]!==title.id),start.filter(x=>x[0]!==title.id));
  });
  await context.toggleMax(false);
  work=await thumbnailSession(context,copyFixture,content);
  const modifier=process.platform==='darwin'?4:2;
  const copies=[], order=[], states=[start];
  await pickup();
  await work.key('F2',113);
  const editor=shape(title.id)+' [data-slide-inline-editor]';
  await until(()=>evaluate('document.activeElement==='+ui(editor)),'enter text editor');
  const revision=(await work.status()).revision;
  await work.key('d',68,modifier);
  assert.equal((await work.status()).revision,revision);
  assert.ok(await evaluate('document.activeElement==='+ui(editor)));
  await work.key('Escape',27);
  await active(title.id);
  const initial=await work.status();
  const {command}=driver(context);
  for (const i of [1,2]) {
    const current=await work.read(), members=content(current).map(s=>s[0]);
    await work.key('d',68,modifier);
    await until(async()=>(await work.status()).cursor===initial.cursor+i,'copy title '+i);
    const deck=await work.read();
    const shapes=deck.slides[1].elements;
    assert.deepEqual(ids(deck),ids(current));
    const added=shapes.filter(s=>!members.includes(s.id));
    assert.equal(added.length,1);
    const original=shapes.find(s=>s.id===(copies.at(-1)??title.id)),copy=added[0];
    assert.equal(copy.text,title.text);
    assert.deepEqual(copy.bounds,{...original.bounds,x:original.bounds.x+127000,y:original.bounds.y+127000});
    assert.ok(shapes.indexOf(copy)>shapes.indexOf(original));
    assert.deepEqual(content(deck).filter(s=>s[0]!==copy.id),content(current));
    await active(copy.id);
    copies.push(copy.id);
    order.push(shapes.map(s=>s.id));
    states.push(content(deck));
  }
  for (const n of [1,0,1,2]) {
    const before=(await work.status()).cursor;
    await command(initial.cursor+n<before?'撤销':'重做');
    await until(async()=>JSON.stringify(content(await work.read()))===JSON.stringify(states[n]),'restore copy history '+n);
  }
  await context.saveDocument();
  await context.reopenSavedOffice(copyFixture,canvas);
  assert.deepEqual(content(await work.read()),states[2]);
  if (savedChecklistSamples) copyFileSync(join(context.project,copyFixture),join(savedChecklistSamples,'U-R18.pptx'));
  if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'object-keys.json'),JSON.stringify({moved,size,copies,order,revision},null,2)+'\n');
  context.passed('U-R18 object layer order, two equal offsets, text editing does not duplicate');
  await context.toggleMax(false);
}
const localTemplate = 'comparison-38-identity.potx';
export const pptxHomeTemplateFixtures = [organized,localTemplate];
export const pptxHomeSectionFixtures = [briefing,organized];

export async function checkPptxHomeTemplateDesktop(context) {
  const { evaluate, hit, pickerButton, pickerRow, project, resize, ui, until, valueOf, waitForFolder }=context;
  await resize(1620,1000);
  const input=readFileSync(join(project,localTemplate));
  const work=await thumbnailSession(context,organized,deck=>deck.slides.map(s=>
    [s.id,s.master.partPath,s.layout.partPath,s.elements.map(e=>[e.id,e.type,e.text])]));
  const deck=await work.read();
  const arrow=ribbon+' button[aria-label="新建幻灯片选项"]';
  const menuItem=item('从本机模板新建',picker);
  const keyboardPicker=async()=>{
    await hit('open new slide options',arrow);
    await work.key('End',35);
    await work.key('ArrowLeft',37);
    await until(()=>evaluate('document.activeElement==='+ui(menuItem)),'focus local template entry');
  };
  const previous=await work.status();
  await keyboardPicker();
  await work.key('Escape',27);
  await until(()=>evaluate('document.activeElement==='+ui(arrow)),'restore new slide options focus');
  assert.equal((await work.status()).revision,previous.revision);
  const gallery='.office-slide-import-dialog[open]';
  await work.change('U-B13',async()=>{
    await keyboardPicker();
    for (const type of ['keyDown','keyUp']) await context.call('Input.dispatchKeyEvent',{type,key:' ',code:'Space',windowsVirtualKeyCode:32});
    await waitForFolder(project).catch(async cause=>{
      throw new Error(JSON.stringify(await evaluate('({dialog:document.querySelector("dialog[open]")?.className,focus:document.activeElement?.outerHTML.slice(0,240),notice:document.querySelector("#notice")?.innerText})')),{cause});
    });
    const file = pickerRow(join(project,localTemplate));
    await until(()=>evaluate('Boolean('+file+')'),'local POTX is available');
    await evaluate(file+'.click(); '+pickerButton('确认')+'.click()');
    const card=gallery+' [data-import-slide-number="2"]';
    await until(()=>evaluate('Boolean('+ui(card+' .slide-surface')+')'),'render real local POTX page picker');
    await valueOf(gallery+' select[aria-label="主题"]','source');
    await hit('use the second template page',card);
    await hit('insert a slide from a local template',gallery+' button[aria-label="插入"]:not(:disabled)');
  },async result=>{
    assert.equal(result.slides.length,deck.slides.length+1);
    assert.deepEqual(ids(result).filter(id=>id!==result.slides[1].id),ids(deck));
    assert.ok(result.slides[1].elements.some(e=>e.text==='Picture size and selection'));
    assert.ok(result.slides[1].elements.some(e=>e.type==='image'));
  });
  assert.ok(input.equals(readFileSync(join(project,localTemplate))));
  await context.toggleMax(false);
}
export async function checkPptxHomeSectionsDesktop(context) {
  const {evaluate,hit,resize,savedChecklistSamples,ui,until,valueOf}=context;
  await resize(1660,1000);
  const actions=['新增节','重命名分节','删除分节','删除所有分节','全部折叠','全部展开'];
  const form='.form-popover form';
  const title=form+' input';
  const manage=ribbon+' button[aria-label="管理分节"]';
  const deckState=deck=>({ids:ids(deck),sections:roster(deck),layouts:deck.slides.map(s=>s.layout.partPath)});
  const checks=[];
  for(const file of [briefing,organized]){
    const work=await thumbnailSession(context,file,deckState);
    const original=await work.read(), pages=ids(original);
    const open=async(label,expected,choice)=>{
      await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
      await hit('open Home section actions',manage);
      await until(()=>evaluate('Boolean('+ui(item(actions[0],menu))+')'),'manage sections '+label);
      const enabled=[];
      for(const name of actions)enabled.push(await evaluate('!'+ui(item(name,menu))+'.disabled'));
      assert.deepEqual(enabled,expected,label);
      checks.push({file,label,enabled,action:choice===undefined?'Escape':actions[choice]});
      if(choice===undefined)await work.key('Escape',27);
      else await hit(label,item(actions[choice],menu)+':not(:disabled)');
    };
    const submit=async name=>{
      await until(()=>evaluate('Boolean('+ui(title)+')'),'open name entry form');
      await valueOf(title,name);
      await evaluate(ui(form)+'.requestSubmit()');
    };
    const one=[true,true,false,true,true,true], full=one.map(()=>true);
    const empty=[true,false,false,false,false,false];
    if(file===briefing) {
      await work.select(pages[1]);
      assert.equal(original.sections.length,0);
      await work.change('U-B16',async()=>{
        await open('without sections',empty,0);
        await submit('Intake');
      },async deck=>{
        assert.deepEqual(roster(deck),[['Intake',pages.slice(1)]]);
        assert.deepEqual(ids(deck),pages);
      });
      await work.select(pages[1]);
      await open('only section',one);
      await context.toggleMax(false);
      continue;
    }
    const [first,second]=original.sections;
    const count=async open=>until(()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(pane+' [data-slide-section]')+'),h=>h.ariaExpanded==="'+open+'" && h.nextElementSibling.hidden!=='+open+
      ' && h.querySelector(".office-section-count").textContent==="2").filter(Boolean).length===3'),'section counts and bodies '+open);
    const originalRevision=(await work.status()).revision;
    await work.select(pages[1]);
    await open('active slide in first section',one);
    await work.select(pages[3]);
    await open('active slide in second section',full,4);
    await count(false);
    await open('collapsed',full,5);
    await count(true);
    await until(()=>evaluate(ui(row(pages[3]))+'.getAttribute("aria-current")==="page" && '+ui(row(pages[3]))+'.getBoundingClientRect().height>0'),'active slide visible');
    await work.select(pages[0]);
    await work.click(section(second.id));
    await until(()=>evaluate(ui(manage)+'.dataset.slideSectionId==='+JSON.stringify(second.id)),'selected section overrides current slide');
    await open('selected section header',full,1);
    await until(()=>evaluate(ui(title)+'?.value==="Calibration"'),'selected section name');
    await valueOf(title,'Cancelled');
    await work.key('Escape',27);
    await until(()=>evaluate('!'+ui(form)),'cancel rename without changes');
    assert.equal((await work.status()).revision,originalRevision);
    const changes=async(tag,index,expected)=>{
      await work.change(tag,async()=>{
        await open(tag,full,index);
        if(index===1)await submit('Field calibration');
      },async deck=>{
        assert.deepEqual(ids(deck),pages);
        assert.deepEqual(roster(deck),expected);
      });
    };
    const firstChange=roster(original);
    firstChange[1][0]='Field calibration';
    await changes('U-B17',1,firstChange);
    await work.select(pages[3]);
    await until(()=>evaluate(ui(manage)+'.dataset.slideSectionId==='+JSON.stringify(second.id)),'updated section menu target after reopening');
    await changes('U-B18',2,[[first.name,pages.slice(0,4)],['Review',pages.slice(4)]]);
    await work.select(pages[4]);
    await until(()=>evaluate(ui(manage)+'.dataset.slideSectionId==='+JSON.stringify(original.sections[2].id)),'last section selected');
    await changes('U-B19',3,[]);
    await open('all removed',empty);
    await context.toggleMax(false);
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'section-controls.json'),JSON.stringify({actions,checks},null,2)+'\n');
  context.passed('U-B08 U-B20 U-B21 section ribbon states, counts, current page');
}
const donor = 'pptx-16-cross-file-slide-import.pptx';
export const pptxHomePasteFixtures = [donor,organized];

export async function checkPptxHomePasteDesktop(context) {
  const {evaluate,hit,mouseClick,resize,ui,until,savedChecklistSamples,valueOf}=context;
  await resize(1690,1040);
  const tool=name=>ribbon+' button[aria-label='+JSON.stringify(name)+']';
  const state=deck=>deck.slides.map(s=>[s.id,s.name,s.theme.colors.accent1,s.master.partPath,
    s.layout.partPath,s.elements.map(e=>[e.id,e.type,e.text,e.resourceId,e.bounds])]);
  const source=await thumbnailSession(context,donor,state);
  const original=await source.read();
  await source.select(original.slides[0].id);
  await evaluate('navigator.clipboard.writeText("")');
  await mouseClick(tool('复制'));
  await until(()=>evaluate('navigator.clipboard.read().then(items=>items.some(item=>item.types.includes("web application/x-mokrew-presentation-selection")))'),'copy the first donor page');
  assert.equal((await source.status()).dirty,false);
  await context.toggleMax(false);
  const work=await thumbnailSession(context,organized,state);
  const before=await work.read(), first=ids(before)[0];
  const menuLabels=['保留源格式','使用目标主题','粘贴为图片','选择性粘贴'];
  const checks=[];
  const choose=async n=>{
    await work.select(first);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
    await mouseClick(tool('粘贴选项'));
    await until(()=>evaluate('Boolean('+ui(item(menuLabels[3],menu))+')'),'paste list');
    const available=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(menu+' [role=menuitem]')+'),item=>[item.ariaLabel,!item.disabled])');
    checks.push(available);
    assert.deepEqual(available,menuLabels.map(s=>[s,true]));
    await hit('choose '+menuLabels[n],item(menuLabels[n],menu));
  };
  const special='.form-popover select[aria-label="粘贴格式"]';
  const show=async()=>{
    await choose(3);
    await until(()=>evaluate('Boolean('+ui(special)+')'),'paste special choices');
    assert.deepEqual(await evaluate('Array.from('+ui(special)+'.options,x=>x.text)'),menuLabels.slice(0,3));
  };
  const base=await work.status();
  await show();
  await hit('cancel paste special','.form-popover button[aria-label="取消"]');
  assert.equal((await work.status()).revision,base.revision);
  for(const theme of ['source','destination']){
    const current=await work.read();
    await work.change(theme==='source'?'U-B09':'U-B10-B12',async()=>{
      if(theme==='source')await choose(0);
      else {
        await show();
        await valueOf(special,'destination');
        await hit('paste special destination theme','.form-popover button[type="submit"]');
      }
    },async deck=>{
      const page=deck.slides[1];
      assert.deepEqual(ids(deck).filter(id=>id!==page.id),ids(current));
      assert.equal(page.name,'Source control desk');
      assert.equal(page.theme.colors.accent1,theme==='source'?'#156082':'#4F81BD');
      assert.equal(page.master.partPath===before.slides[0].master.partPath,theme==='destination');
    });
  }
  const current=await work.read();
  await work.change('U-B11',()=>choose(2),async deck=>{
    assert.deepEqual(ids(deck),ids(current));
    const n=current.slides[0].elements.length;
    assert.equal(deck.slides[0].elements.length,n+1);
    const picture=deck.slides[0].elements[n];
    assert.equal(picture.type,'image');
    assert.ok(picture.resourceId && picture.naturalSize.width>picture.naturalSize.height);
    const object=canvas+' [data-slide-shape='+JSON.stringify(picture.id)+'].office-active-object img';
    await until(()=>evaluate(ui(object)+'?.naturalWidth>=640'),'render one selected image from copied slide');
  });
  await evaluate('navigator.clipboard.writeText("")');
  await work.select(first);
  await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  await mouseClick(tool('粘贴选项'));
  await until(()=>evaluate('Boolean('+ui(item('选择性粘贴',menu)+':disabled')+')'),'empty clipboard disables special paste')
    .catch(async cause=>{throw new Error(JSON.stringify(await evaluate('Array.from(document.querySelectorAll(".menu [role=menuitem]"),m=>[m.ariaLabel,m.disabled])')),{cause})});
  for(const label of menuLabels)assert.equal(await evaluate(ui(item(label,menu))+'.disabled'),true);
  await work.key('Escape',27);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'clipboard-options.json'),JSON.stringify({checks},null,2)+'\n');
  context.passed('U-B03 U-B09 U-B10 U-B11 U-B12 page clipboard, themes, picture and special paste');
  await context.toggleMax(false);
}
const brushText='pptx-13-native-text-replacement.pptx';
export const pptxBrushTextFixtures=[brushText];
export async function checkPptxBrushTextDesktop(context) {
  const {evaluate,hit,mouseClick,resize,ui,until}=context;
  await resize(1710,1020);
  const first=deck=>deck.slides[0].elements.find(e=>e.id==='2');
  const cells=deck=>deck.slides[2].elements.find(e=>e.id==='3').rows.flatMap(r=>r.cells);
  const style=e=>(e.paragraphs??e.textBody.paragraphs).flatMap(p=>p.runs).filter(r=>r.text).map(r=>[r.text,r.bold,r.italic,r.fontSize,r.fontFamily]);
  const work=await thumbnailSession(context,brushText,deck=>[first(deck),...cells(deck)].map(e=>[e.id,style(e)]));
  const pages=ids(await work.read());
  const title=canvas+' [data-slide-shape="2"]';
  const cell=(r,c)=>'.document-body .slide-surface[data-document-page="3"] [data-slide-cell="3:cell:'+r+':'+c+'"]';
  const control=name=>ribbon+' [aria-label="'+name+'"]';
  const armed='.document-body[data-slide-brush="format"]';
  const restore=async()=>{
    await work.key('Escape',27);
    await until(()=>evaluate('!'+ui(armed)),'exit painter with Escape');
  };
  const arm=async name=>{
    await hit('show Home painter',ribbon+' [role=tab][aria-label="开始"]');
    await until(()=>evaluate('Boolean('+ui(control(name)+':not(:disabled)')+')'),'painter availability '+name);
    await mouseClick(control(name));
    await until(()=>evaluate('Boolean('+ui(armed)+')'),'activate format painter');
  };
  const page=async n=>{
    await work.select(pages[n-1]);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  };
  const input=await work.read();
  await work.change('U-B01-from-table',async()=>{
    await page(3);
    await mouseClick(cell(0,0));
    await arm('格式刷');
    await page(1);
    await mouseClick(title);
  },async result=>{
    assert.equal(first(result).text,first(input).text);
    assert.notDeepEqual(style(first(result)),style(first(input)));
    assert.deepEqual(cells(result).map(style),cells(input).map(style));
    await until(()=>evaluate('!'+ui(armed)),'single brush exits');
  });
  const current=await work.read();
  await work.change('U-B01-from-title',async()=>{
    await page(1);
    await mouseClick(title);
    await arm('连续格式刷');
    await page(3);
    await mouseClick(cell(1,0));
    await until(()=>evaluate('Boolean('+ui(armed)+')'),'keep the brush after the first cell');
  },async result=>{
    assert.equal(cells(result)[2].text,cells(current)[2].text);
    assert.notDeepEqual(style(cells(result)[2]),style(cells(current)[2]));
    assert.deepEqual(style(first(result)),style(first(current)));
    assert.ok(await evaluate('Boolean('+ui(armed)+')'));
    await restore();
  });
  await context.toggleMax(false);
}
const placement = 'pptx-19-U-B06.pptx';
export const pptxHomeLayoutFixtures = [organized, 'pptx-19-object-clipboard-and-trigger.pptx'];

export function preparePptxLayoutTest(project) {
  const parts = unzipSync(readFileSync(join(project, pptxHomeLayoutFixtures[1])));
  const slide = 'ppt/slides/slide1.xml';
  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  parts[slide] = strToU8(strFromU8(parts[slide])
    .replace('<p:nvPr/></p:nvSpPr>', '<p:nvPr><p:ph type="title" idx="0"/></p:nvPr></p:nvSpPr>')
    .replace('<a:stretch>', '<a:srcRect l="9000" r="2000"/><a:stretch>'));
  parts[rels] = strToU8(strFromU8(parts[rels]).replace('slideLayout6.xml', 'slideLayout3.xml'));
  writeFileSync(join(project, placement), zipSync(parts));
}

export async function checkPptxHomeLayoutDesktop(context) {
  const { evaluate, hit, project, resize, ui, until } = context;
  await resize(1680, 1020);
  const tool = name => hit(name, ribbon + ' button[aria-label="' + name + '"]:not(:disabled)');
  const state = deck => ({ sections: roster(deck), slides: deck.slides.map(s => [s.id, s.layout.partPath]) });
  const group = await thumbnailSession(context, organized, state);
  const input = await group.read();
  const last = input.sections[0].slideIds.at(-1);
  const end = ids(input).indexOf(last);
  assert.equal(ids(input)[end + 1], input.sections[1].slideIds[0]);
  await group.select(last);
  await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  await group.change('U-B05', () => tool('新建幻灯片'), after => {
    const inserted = after.slides[end + 1];
    assert.equal(inserted.layout.partPath, input.slides[end].layout.partPath);
    assert.deepEqual(after.sections[0].slideIds, [...input.sections[0].slideIds, inserted.id]);
    assert.deepEqual(roster(after).slice(1), roster(input).slice(1));
    assert.deepEqual(ids(after).filter(id => id !== inserted.id), ids(input));
  });
  const title = slide => slide.elements.find(e => e.name === 'Transfer heading');
  const ordinary = slide => slide.elements.find(e => e.name === 'Transfer description');
  const fixed = slide => ({
    title: title(slide).text, text: ordinary(slide).text, bounds: ordinary(slide).bounds,
    crop: slide.elements.find(e => e.type === 'image').crop, objects: slide.elements.map(e => e.id),
    background: slide.background, animations: slide.animations, transition: slide.transition,
  });
  const summary = ({ slides:[s] }) => ({ ...fixed(s), heading: title(s).bounds, layout: s.layout.partPath });
  await context.toggleMax(false);
  const work = await thumbnailSession(context, placement, summary);
  const first = (await work.read()).slides[0];
  assert.equal(title(first).placeholder.type, 'title');
  assert.ok(!ordinary(first).placeholder && fixed(first).crop && first.animations.length);
  const xml = () => strFromU8(unzipSync(readFileSync(join(project, placement)))['ppt/slides/slide1.xml']);
  const font = value => value.match(/<p:txBody>[\s\S]*?<\/p:txBody>/gu);
  const before = font(xml());
  assert.ok(before.length > 1);
  const reset = deck => {
    const s = deck.slides[0];
    assert.deepEqual(fixed(s), fixed(first));
    assert.deepEqual(title(s).bounds, { x:685800, y:533400, width:10820400, height:838200 });
    assert.notDeepEqual(title(s).bounds, title(first).bounds);
  };
  await work.select(first.id);
  await work.change('U-B07-menu', async () => {
    await work.right(first.id);
    await work.choose('重设幻灯片');
  }, reset, false);
  await work.select(first.id);
  await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  await work.change('U-B07', () => tool('重置占位符位置'), reset);
  assert.deepEqual(font(xml()), before);
  const card = picker + ' [data-layout-part]';
  await work.change('U-B06', async () => {
    await tool('版式');
    await until(() => evaluate('Boolean(' + ui(card + '[aria-current=true]') + ')'), 'current layout');
    await until(() => evaluate('!' + ui(picker + ' [data-slide-style-loading]')), 'layout previews');
    const cards = await evaluate(`[...${ui(picker)}.querySelectorAll('[data-layout-part]')].map(c=>{
      const name=c.querySelector('.office-slide-layout-name');
      const box=c.getBoundingClientRect();
      return {x:box.x,y:box.y,part:c.dataset.layoutPart,selected:c.ariaCurrent==='true',
        name:name.textContent,visible:name.clientHeight>=name.scrollHeight&&name.clientWidth>=name.scrollWidth,
        placeholders:c.querySelectorAll('[data-layout-placeholder]').length};
    })`);
    assert.equal(cards.length, 6);
    assert.deepEqual(cards.map(c => c.name), ['Title Slide', 'Section Header', 'Title and Body',
      'Title and Two Column', 'Title and One Column', 'Blank']);
    assert.equal(new Set(cards.map(c => c.x)).size, 3);
    assert.equal(new Set(cards.map(c => c.y)).size, 2);
    assert.equal(cards.find(c => c.selected)?.part, first.layout.partPath);
    assert.ok(cards.every(c => c.name && c.visible), JSON.stringify(cards));
    writeFileSync(join(work.saved, 'layout-cards.json'), JSON.stringify(cards));
    for (const [i, count] of [2, 1, 2, 3, 2, 0].entries()) {
      assert.equal(cards.find(c => c.part.endsWith('slideLayout' + (i + 1) + '.xml')).placeholders, count, JSON.stringify(cards));
    }
    await hit('choose title layout', card + '[data-layout-part="ppt/slideLayouts/slideLayout1.xml"]');
  }, deck => {
    const s = deck.slides[0];
    const added = s.elements.filter(e => !fixed(first).objects.includes(e.id));
    assert.equal(added.length, 1);
    assert.equal(added[0].placeholder.type, 'subTitle');
    assert.ok(!added[0].text);
    assert.deepEqual(fixed({ ...s, elements: s.elements.filter(e => e.id !== added[0].id) }), fixed(first));
    assert.equal(s.layout.partPath, 'ppt/slideLayouts/slideLayout1.xml');
    assert.deepEqual(title(s).bounds, { x:1219200, y:2590800, width:9753600, height:990600 });
  });
  assert.deepEqual(font(xml()).slice(0, before.length), before);
}
