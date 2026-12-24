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
import { setTimeout as sleep } from 'node:timers/promises';

export async function checkWorkspaceLayout(web, navigation, rightDock, nested) {
  const { resize, until, evaluate, shot, openFileTree, dockId, call, moveWindow, rail, openLayouts,
    management, closeManagement, restoreLayout, setting } = web;
  const { fileRow, openTextEditor, openChat, centerDock, leftDock, bounds, primaryGroup, treeRow } = navigation;
  await resize(920, 820);
  await until(() => evaluate('Boolean(document.querySelector(".tabrow[data-tab-overflow] .tab-pagination[aria-label=全部打开文件]"))'
    + ' && document.querySelector(".tabrow[data-tab-overflow] .tab-pagination[aria-label=全部打开文件]").getClientRects().length > 0'),
  'the editor file list appears when the tabs overflow');
  await evaluate('document.querySelector(".tabrow[data-tab-overflow] [aria-label=全部打开文件]").click()');
  await shot('editor-file-list');
  await evaluate('document.querySelector(\'[role=menuitem][aria-label="sample1.pptx"]\').click()');
  await until(() => evaluate('Boolean(document.querySelector(".document-pane .slide-surface"))'), 'file list activates a clipped tab');
  assert.equal(await evaluate(`${fileRow('sample1.pptx')}.getAttribute('aria-current')`), 'true',
    'the file tree follows the active editor tab');
  await resize(1280, 900);
  await openFileTree();
  const code = fileRow('fixture.ts');
  await until(() => evaluate('Boolean(' + code + ')'), 'TypeScript file in the workspace');
  await evaluate(code + '.click()');
  await until(() => evaluate('Boolean(document.querySelector(".editorHost .monaco-editor"))'), 'Monaco code view');
  assert.ok(await evaluate(`(() => {
    const node = document.querySelector('.editorHost .monaco-editor');
    const editor = monaco.editor.getEditors().find(item => item.getDomNode() === node);
    const options = editor.getOption(monaco.editor.EditorOption.scrollbar);
    const thumb = node.querySelector('.monaco-scrollable-element > .scrollbar.vertical > .slider');
    return options.verticalScrollbarSize === 10 && options.horizontalScrollbarSize === 10
      && getComputedStyle(thumb).width === '10px' && getComputedStyle(thumb).backgroundClip === 'padding-box';
  })()`), 'Monaco paints the same inset thumb while preserving its drag width');
  assert.equal(await dockId('editor'), rightDock);
  await resize(880, 820);
  await until(() => evaluate(`${openTextEditor}.getLayoutInfo().width < 360`), 'narrow editor Dock');
  await evaluate(`(() => {
    const editor = ${openTextEditor};
    editor.focus();
    editor.setPosition({ lineNumber: 2, column: 9 });
    return editor.getAction('editor.action.triggerSuggest').run();
  })()`);
  await until(() => evaluate(`(() => {
    const widget = document.querySelector('.suggest-widget.visible');
    if (!widget?.querySelector('.monaco-list-row')) return false;
    const box = widget.getBoundingClientRect();
    const dock = document.querySelector('.editorHost').getBoundingClientRect();
    return box.left >= 0 && box.left + 12 < dock.left && box.right <= innerWidth && box.bottom <= innerHeight
      && widget.contains(document.elementFromPoint(box.left + 12, box.top + 12));
  })()`), 'Monaco suggestions are visible and interactive outside the narrow editor Dock');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await until(() => evaluate('!document.querySelector(".suggest-widget.visible")'), 'Escape dismisses the completion list');
  await resize(1280, 900);
  await until(() => evaluate(`${openTextEditor}.getLayoutInfo().width > 360`), 'restore the editor width');
  const dockWidths = () => evaluate('[...document.querySelectorAll(".dock")].map(dock => Math.round(dock.getBoundingClientRect().width))');
  const initialWidths = await dockWidths();
  await evaluate('document.activeElement.blur()');
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 24, y: 440 });
  assert.deepEqual(await evaluate('[...document.querySelectorAll(".dock-nav-menu")].map(menu => getComputedStyle(menu).opacity)'), ['1', '1', '1']);
  assert.equal(await evaluate('monaco.editor.getModels().some(model => model.getValue().length > 24000 && model.getValue().includes("lastLine"))'), true);
  assert.ok(await evaluate('document.querySelector(".editor-status").title.endsWith("fixture.ts")'));
  assert.ok(await evaluate(`(() => {
    const tools = document.querySelector('.editor-toolbar').getBoundingClientRect();
    return tools.height === 26 && tools.bottom === document.querySelector('.editor-pane').getBoundingClientRect().bottom;
  })()`));
  await evaluate('const model = monaco.editor.getModels()[0]; model.setValue(model.getValue() + "\\n// editor draft");');
  await until(() => evaluate('!document.querySelector("[data-view=editor] .tab[data-active=true] .tab-dirty").hidden'), 'dirty editor tab');
  const visibleCode = 'window.monaco?.editor?.getEditors().find(editor => editor.getDomNode()?.isConnected)?.getModel()';
  await openChat(nested.id);
  assert.equal(await evaluate(`document.querySelectorAll('[data-window=editor] button[aria-label="fixture.ts"]').length`), 0);
  await openFileTree();
  await until(() => evaluate('Boolean(' + code + ')'), 'the same code file is available in the child chat');
  await evaluate(code + '.click()');
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('lastLine'))`), 'child chat opens the same source file');
  assert.ok(await evaluate(`${visibleCode}.getValue().includes('// editor draft')`));
  await evaluate(`(() => { const model = ${visibleCode}; model.setValue(model.getValue() + '\\n// child draft') })()`);
  await openChat();
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('// editor draft'))`), 'shared editor draft returns after switching');
  assert.ok(await evaluate(`${visibleCode}.getValue().includes('// child draft')`));
  await openChat(nested.id);
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('// child draft'))`), 'the shared draft also returns in the child chat');
  await openChat();
  await until(() => evaluate(`Boolean(${visibleCode}?.getValue().includes('// editor draft'))`), 'parent restores the selected editor tab');
  await openFileTree();
  await evaluate(`(() => {
    const source = document.querySelector('[data-view=editor] .tab[data-active=true]');
    const target = document.querySelector('[data-window=session] .window-header');
    const dataTransfer = new DataTransfer();
    source.dispatchEvent(new DragEvent('dragstart', { bubbles: true, dataTransfer }));
    target.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer }));
  })()`);
  assert.equal(await dockId('editor'), rightDock);
  const openTabs = await evaluate('document.querySelectorAll("[data-window=editor] .tab").length');
  await moveWindow('editor', centerDock);
  assert.equal(await dockId('editor'), centerDock);
  assert.equal(await dockId('session'), undefined);
  assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] .tab").length'), openTabs);
  await rail('session');
  assert.equal(await dockId('editor'), undefined);
  await rail('editor');
  await openFileTree();
  await until(() => evaluate('Boolean(' + code + ')'), 'workspace tree after moving the editor window');
  await evaluate(code + '.click()');
  await until(() => evaluate('Boolean(document.querySelector("[data-view=editor] .monaco-editor"))'), 'reopening the moved file');
  assert.equal(await dockId('editor'), centerDock);
  assert.equal(await evaluate('document.querySelectorAll(\'.tab button[aria-label="fixture.ts"]\').length'), 1);
  assert.ok(await evaluate('monaco.editor.getModels().some(model => model.getValue().includes("// editor draft"))'));
  await call('Page.reload', {});
  await until(async () => await dockId('editor-empty') === centerDock, 'the assigned editor Dock stays visible when the app reloads on chat home');
  await openChat();
  await rail('editor');
  await until(async () => await dockId('editor') === centerDock && await evaluate(`Boolean(${visibleCode}?.getValue().includes('// editor draft'))`),
    'the assigned editor Dock restores the chat’s draft after reloading');
  await moveWindow('editor', rightDock);
  await rail('session');
  assert.deepEqual(await dockWidths(), initialWidths);
  await moveWindow('editor', centerDock);
  await openLayouts();
  await management('.management-layout button[aria-label=保存当前布局]');
  await evaluate(`(() => {
    const form = document.querySelector('.layout-name-form');
    form.querySelector('input').value = 'Editor in the center';
    form.requestSubmit();
  })()`);
  await management('.management-layout button[aria-label=恢复默认布局]');
  await closeManagement();
  assert.equal(await dockId('sessions'), leftDock);
  assert.equal(await dockId('session'), centerDock);
  assert.equal(await dockId('editor'), undefined);
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".dock"), dock => dock.getBoundingClientRect().left)'), bounds);
  await call('Page.reload', {});
  await until(async () => await dockId('sessions') === leftDock && await dockId('session') === centerDock, 'the default layout stays restored after reload');
  await openLayouts();
  await management('.management-layout button[aria-label="应用布局 Editor in the center"]');
  await closeManagement();
  assert.equal(await dockId('editor-empty'), centerDock, 'the saved custom Dock placement survives reload');
  await restoreLayout();
  await rail('editor');
  assert.equal(await dockId('editor-empty'), rightDock);
  await openChat();
  assert.equal(await dockId('editor'), rightDock);
  assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] .tab").length'), openTabs);
  await until(() => evaluate('window.monaco?.editor?.getModels().some(model => model.getValue().includes("// editor draft"))'), 'layout reset retains the open files and their drafts');
  await openFileTree();

  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=设置]');
  await setting('常规');
  await until(() => evaluate('Boolean(document.querySelector("select[aria-label=语言]"))'), 'appearance settings');
  await evaluate('const choice = document.querySelector("select[aria-label=语言]"); choice.focus(); choice.value="en-US"; choice.dispatchEvent(new Event("change"));');
  await management('.management-footer .primary-button');
  await until(() => evaluate('Boolean(document.querySelector("#activity button[aria-label=Files]"))'), 'English interface');
  assert.ok(await evaluate('document.querySelector(".settings-tabs button[aria-selected=true]").textContent === "General" && document.querySelector("select[aria-label=Language]").value === "en-US"'));
  await evaluate('document.querySelector("button[aria-label=Light]").click()');
  await management('.management-footer .primary-button');
  await until(() => evaluate('getComputedStyle(document.body).backgroundColor === "rgb(216, 220, 226)"'), 'Light theme');
  await shot('settings-light');
  await closeManagement();
  await call('Page.reload', {});
  await until(() => evaluate('document.documentElement.lang === "en-US" && document.documentElement.dataset.theme === "light" && document.querySelectorAll(".dock").length === 3'),
    'remembered theme, language and layout');
  console.log('Monaco loaded and the workbench retained its language, theme and Docks after reload');
  const divider = await evaluate(`(() => {
    const dock = document.querySelector(${JSON.stringify('.dock[data-dock="' + leftDock + '"]')});
    const box = dock.querySelector('[role=separator][aria-orientation=vertical]').getBoundingClientRect();
    return { x: box.x + box.width / 2, y: box.y + 40 };
  })()`);
  const widths = () => evaluate('Array.from(document.querySelectorAll("#docks > .dock"), item => item.getBoundingClientRect().width)');
  const beforeDrag = await widths();
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...divider, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: divider.x + 54, y: divider.y, button: 'left', buttons: 1 });
  assert.ok((await widths())[0] > beforeDrag[0], 'drag preview resizes the first column');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: divider.x + 54, y: divider.y, button: 'left' });
  assert.deepEqual(await widths(), beforeDrag, 'cancelling a drag restores the original columns');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...divider, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: 3, y: divider.y, button: 'left', buttons: 1 });
  await until(() => evaluate('Boolean(document.querySelector(".fold-preview"))'), 'divider fold preview');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: 3, y: divider.y, button: 'left' });
  await until(() => evaluate('document.querySelectorAll(".dock").length === 2'), 'divider folds a Dock');
  await openFileTree();
  await until(() => evaluate('document.querySelectorAll(".dock").length === 3'), 'restore original Dock content');
  assert.deepEqual(await widths(), beforeDrag, 'folding and reopening restores the original columns');
  console.log('Divider dragging previews and folds a Dock, and the rail restores its window');
  await resize(736, 820);
  await until(() => evaluate('document.querySelectorAll(".dock").length === 1'), 'Web focused Dock in a narrow window');
  await rail('sessions');
  assert.ok(await evaluate(`${primaryGroup}.querySelector('.tree-label').clientWidth >= 172`));
  await resize(440, 695);
  await until(() => evaluate('innerWidth === 440'), '440-pixel window');
  await shot('tree-narrow-light');
  assert.ok(await evaluate('document.querySelector(".dock").getBoundingClientRect().right === 440 && document.documentElement.scrollWidth === 440'));
  await evaluate(`${treeRow}.querySelector('.tree-more').focus(); ${treeRow}.querySelector('.tree-more').click()`);
  await sleep(170);
  assert.ok(await evaluate(`(() => {
    const menu = document.querySelector('.menu--session');
    const bounds = menu.getBoundingClientRect();
    return menu.querySelector('.menu-label').textContent === 'Fixture Session'
      && bounds.left >= 5 && bounds.right <= innerWidth - 5
      && bounds.top >= 5 && bounds.bottom <= innerHeight - 5
      && getComputedStyle(menu).animationDuration === '0.15s';
  })()`), 'the narrow session menu stays inside the viewport and animates from the trigger');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  assert.equal(await evaluate('document.activeElement.classList.contains("tree-more")'), true);
  console.log('Web renders the session tree and default two Docks and adapts to a narrow window');
}
