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
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

async function checkSheetFooter(evaluate, mode) {
  const layout = await evaluate(`(() => {
    const bar = document.querySelector('.document-toolbar');
    const actions = bar.querySelector('.editor-tools');
    const tools = bar.querySelector('.sheet-status-tools');
    const bounds = bar.getBoundingClientRect();
    const rect = actions.getBoundingClientRect();
    const blocked = [...bar.querySelectorAll('button,input')].filter(node => {
      const box = node.getBoundingClientRect();
      return box.width && !node.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2));
    });
    return { right: bounds.right - rect.right, blocked: blocked.map(node => node.ariaLabel || node.className),
      buttons: actions.querySelectorAll('button').length, overflow: tools.scrollWidth - tools.clientWidth,
      stacked: tools.getBoundingClientRect().top >= rect.bottom };
  })()`);
  assert.equal(layout.buttons, 3);
  assert.ok(Math.abs(layout.right) < 1, 'XLSX copy, download and mode controls align to the right in ' + mode);
  assert.deepEqual(layout.blocked, [], 'XLSX footer controls remain clickable in ' + mode);
  assert.ok(layout.overflow <= 1, 'XLSX status and zoom controls fit in ' + mode);
  assert.equal(layout.stacked, mode === 'narrow');
}

async function checkSheetThemes(evaluate) {
  const themes = await evaluate(`(() => {
    const root = document.documentElement;
    const previous = root.dataset.theme;
    const style = document.createElement('span').style;
    const color = value => { style.color = value; return style.color };
    const css = selector => getComputedStyle(document.querySelector(selector));
    const tab = document.querySelector('.sheet-ribbon .document-ribbon-tab[aria-selected=true]');
    try {
      return ['dark', 'light'].map(theme => {
        root.dataset.theme = theme;
        // Read the final color even when the workbench animates the theme change.
        for (const transition of tab.getAnimations()) if (transition.transitionProperty === 'color') transition.finish();
        const sheet = css('.worksheet');
        const shared = getComputedStyle(root);
        return {
          inherited: ['--accent', '--focus', '--accent-fill'].every(key =>
            sheet.getPropertyValue(key) === shared.getPropertyValue(key)),
          tab: getComputedStyle(tab).color,
          accent: color(shared.getPropertyValue('--accent')),
          zoom: css('.worksheet-zoom-slider').accentColor, focus: color(shared.getPropertyValue('--focus')),
          outline: sheet.getPropertyValue('--sheet-active-outline').trim(),
        };
      });
    } finally { root.dataset.theme = previous }
  })()`);
  for (const theme of themes) {
    assert.ok(theme.inherited);
    assert.equal(theme.tab, theme.accent);
    assert.equal(theme.zoom, theme.focus);
  }
  assert.deepEqual(themes.map(theme => theme.outline), ['#84461c', '#924711']);
}

export async function checkDocumentWorkspace(web, project, navigation, specimens, maximizeEditor) {
  const { call, evaluate, until, resize, shot, dockId, openFileTree, pathPicker, pickerAccept, pickerRow } = web;
  const { runtime, home, workspace, first, nested } = project;
  const { leftDock, centerDock, fileRow, openChat, openHome, primaryGroup } = navigation;
  let rightDock;
  for (const [name, selector, editLabel] of specimens) {
    console.log('Opening', name);
    const spreadsheet = name.endsWith('.xlsx');
    const portable = name.endsWith('.pdf');
    await openFileTree();
    assert.equal(await dockId('files'), leftDock);
    const match = fileRow(name);
    await until(() => evaluate('Boolean(' + match + ')'), 'file tree for ' + name);
    await evaluate(match + '.click()');
    await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(selector) + '))'), 'native document view ' + name);
    if (name.endsWith('.pdf')) await until(() => evaluate('Boolean(document.querySelector(".pdf-text"))'), 'PDF drawing completed');
    if (name.endsWith('.pptx')) {
      await until(() => evaluate(`(() => {
        const slide = document.querySelector('.document-pages .slide-surface[data-document-page="1"]');
        const paragraphs = [...(slide?.querySelectorAll('.slide-text-paragraph') ?? [])];
        const title = paragraphs.find(node => node.textContent.trim() === 'Example file')?.getBoundingClientRect();
        const byline = paragraphs.find(node => node.textContent.trim().startsWith('Created by:'))?.getBoundingClientRect();
        return title?.height > 0 && byline?.height > 0
          && Math.abs(slide.clientWidth / slide.clientHeight - 16 / 9) < 0.02 && byline.bottom <= title.top;
      })()`), 'PowerPoint uses the source aspect ratio and positions vertically anchored text without overlap');
    }
    assert.equal(await evaluate('document.querySelectorAll(".dock").length'), 3);
    rightDock ??= await dockId('document');
    assert.equal(await dockId('document'), rightDock);
    assert.equal(await dockId('session'), centerDock);
    await resize(1920, 1080);
    await maximizeEditor(true);
    await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(selector) + '))'), 'wide read view ' + name);
    if (name.endsWith('.pdf')) await until(() => evaluate('Boolean(document.querySelector(".pdf-text span"))'), 'PDF drawing in the wide read view');
    await shot('document-wide-read-' + name.split('.').at(-1));
    const subject = await evaluate(`(() => {
      const view = document.querySelector(".document-body");
      const node = document.createTreeWalker(view, NodeFilter.SHOW_TEXT);
      while (node.nextNode()) {
        const parent = node.currentNode.parentElement;
        if (parent.closest("button,select,[hidden]") || ${spreadsheet} && !parent.closest('td[data-cell]')) continue;
        const candidate = node.currentNode.data.trim().match(/[^\\s]{3,40}/u)?.[0];
        if (candidate) return candidate;
      }
      return "";
    })()`);
    assert.ok(subject, 'searchable text from ' + name);
    const search = 'document.querySelector(".document-reading-controls input[aria-label=搜索]")';
    await evaluate(`(() => {
      const control = ${search};
      control.value = ${JSON.stringify(subject)};
      control.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    })()`);
    try {
      await until(() => evaluate(spreadsheet
        ? `document.querySelector('.worksheet-active-cell')?.textContent.includes(${JSON.stringify(subject)})`
        : `getSelection().toString() === ${JSON.stringify(subject)}`), 'search locates a match in ' + name);
    } catch (error) {
      const state = await evaluate(`(() => {
        const pane = document.querySelector('.document-pane');
        return { selected: getSelection().toString(), page: pane.querySelector('.page-controls input[type="number"]')?.value,
          drawnPages: [...pane.querySelectorAll('.pdf-stage:has(.pdf-text)')].map(stage => stage.dataset.page) };
      })()`);
      throw new Error(error.message + ' ' + JSON.stringify({ subject, ...state }), { cause: error });
    }
    await evaluate('document.querySelector(".dock .actions button[aria-label=复制]").click()');
    await until(async () => await evaluate('navigator.clipboard.readText()') === subject, 'read-only copy from ' + name);
    const docView = (selector) => 'document.querySelector(' + JSON.stringify('.document-pane ' + selector) + ')';
    assert.ok(await evaluate(`Boolean(${docView('.document-reading-controls:not([hidden]) input[type="search"]')})
      && Boolean(${docView('.editor-toolbar .editor-status .document-format')})
      && Boolean(${docView('.editor-toolbar .editor-tools .document-mode')})
      && !${docView('.editor-toolbar')}.querySelector('input[type="search"], .document-reading-controls')
      && !${docView('.document-reading-controls')}.querySelector('.editor-status,.document-mode')`), `reading toolbar and file footer are distinct in ${name}`);
    const activeId = await evaluate('document.querySelector("[data-view=document] .tab[data-active=true]").dataset.documentId');
    const readOnly = await runtime.dispatch('document.status', { id: activeId });
    await assert.rejects(runtime.dispatch('document.command', { id: activeId, direction: 'undo', revision: readOnly.revision }), /只读模式/u);
    const paper = spreadsheet ? '.sheet-paper' : portable ? '.pdf-stage' : '[data-document-page]';
    const paintedLast = spreadsheet ? '.sheet-paper-grid' : portable ? 'canvas.pdf-page' : name.endsWith('.docx') ? 'p,table' : '.slide-shape';
    if (spreadsheet) {
      await checkSheetFooter(evaluate, 'read');
      assert.equal(await evaluate(docView('.worksheet-formula-input[aria-label="公式栏"]') + '.readOnly'), true);
      const zoom = docView('.document-reading-controls input[data-zoom]');
      assert.equal(await evaluate(zoom + '.value'), '100%');
      await evaluate(docView('.document-reading-controls button[aria-label="放大"]') + '.click()');
      assert.equal(await evaluate(zoom + '.value'), '110%');
      await evaluate(docView('.document-reading-controls button[aria-label="原始大小"]') + '.click()');
      await evaluate(`(() => {
        const address = ${docView('.worksheet-formula input[aria-label="单元格地址"]')};
        address.value = 'E1048576';
        address.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter' }));
      })()`);
      try {
        await until(() => evaluate('Boolean(' + docView('td[data-cell="E1048576"][aria-selected=true]') + ')'),
          'worksheet can reach its last address');
      } catch (error) {
        const grid = await evaluate(`(() => {
          const scroll = ${docView('.worksheet-scroll')};
          const window = scroll.querySelector('.worksheet-window');
          return { address: ${docView('.worksheet-formula input')}.value, x: scroll.scrollLeft, y: scroll.scrollTop,
            width: scroll.scrollWidth, height: scroll.scrollHeight, clientWidth: scroll.clientWidth, clientHeight: scroll.clientHeight,
            corner: window?.querySelector('td')?.title, end: [...(window?.querySelectorAll('td') ?? [])].at(-1)?.title };
        })()`);
        throw new Error(error.message + ' ' + JSON.stringify(grid), { cause: error });
      }
      await evaluate(docView('button[aria-label="打印预览"]') + '.click()');
    }
    const pageInput = docView('.page-controls input[type="number"]');
    await until(() => evaluate('Number(' + pageInput + '?.max) > 1'), 'multiple preview pages in ' + name);
    const total = await evaluate('Number(' + pageInput + '.max)');
    const pageOf = (page) => docView(portable ? `${paper}[data-page="${page}"]:not([hidden])`
      : `${paper}[data-document-page="${page}"]:not([hidden])`);
    const setPage = page => evaluate(`(() => {
      const input = ${pageInput};
      input.value = ${JSON.stringify(String(page))};
      input.dispatchEvent(new Event('change'));
    })()`);
    const within = docView(spreadsheet ? '.worksheet-print' : '.document-body');
    await evaluate(`${within}.scrollTop = ${within}.scrollHeight`);
    try {
      await until(() => evaluate(`(() => {
        const viewport = ${within};
        const lastPage = ${pageOf(total)};
        if (!lastPage?.querySelector(${JSON.stringify(paintedLast)})) return false;
        if (viewport.scrollHeight > viewport.clientHeight) return Number(${pageInput}.value) === ${total};
        return lastPage.getBoundingClientRect().bottom <= viewport.getBoundingClientRect().bottom + 1;
      })()`), 'continuous preview reaches the last page in ' + name);
    } catch (error) {
      const position = await evaluate(`(() => {
        const viewport = ${within};
        const lastPage = ${pageOf(total)};
        return { current: Number(${pageInput}.value), total: Number(${pageInput}.max), expected: ${total},
          scrollTop: viewport.scrollTop, scrollHeight: viewport.scrollHeight, clientHeight: viewport.clientHeight,
          lastPageContent: lastPage && Array.from(lastPage.children, node => node.tagName + '.' + node.className) };
      })()`);
      throw new Error(error.message + ' ' + JSON.stringify(position), { cause: error });
    }
    await setPage(total);
    await evaluate(docView('button[aria-label="单页查看"]') + '.click()');
    await until(() => evaluate(`Boolean(${pageOf(total)}) && document.querySelectorAll(${JSON.stringify('.document-pane ' + paper + ':not([hidden])')}).length === 1`),
      'single-page preview keeps the last page in ' + name);
    await evaluate(docView('button[aria-label="上一页"]') + '.click()');
    await until(() => evaluate('Boolean(' + pageOf(total - 1) + ')'), 'previous page in ' + name);
    await evaluate(docView('button[aria-label="下一页"]') + '.click()');
    await until(() => evaluate('Boolean(' + pageOf(total) + ')'), 'next page in ' + name);
    await setPage(1);
    await until(() => evaluate('Boolean(' + pageOf(1) + ')'), 'jump by page number in ' + name);
    await setPage(total);
    await until(() => evaluate('Boolean(' + pageOf(total) + ')'), 'jump directly to the last page in ' + name);
    await setPage(1);
    await evaluate(docView('button[aria-label="连续查看"]') + '.click()');
    if (spreadsheet) {
      await evaluate(docView('button[aria-label="工作表网格"]') + '.click()');
      await until(() => evaluate('Boolean(' + docView('td[data-cell="E1048576"][aria-selected=true]') + ')'),
        'worksheet restores the grid selection after returning from print preview');
      await evaluate(`(() => {
        const address = ${docView('.worksheet-formula input[aria-label="单元格地址"]')};
        address.value = 'A1';
        address.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter' }));
      })()`);
      await until(() => evaluate('Boolean(' + docView('td[data-cell="A1"][aria-selected=true]') + ')'), 'return to worksheet A1');
    }
    const mode = 'document.querySelector(".dock .actions button[aria-label=编辑]")';
    await until(() => evaluate('Boolean(' + mode + ')'), 'read-only mode ' + name);
    assert.equal(await evaluate(mode + '.getAttribute("aria-pressed")'), 'false');
    const modeBounds = await evaluate(mode + '.getBoundingClientRect().toJSON()');
    const editTool = docView('.document-ribbon:not([hidden]) button[aria-label="' + editLabel + '"]');
    const openRibbon = label => evaluate(docView('.document-ribbon button[role="tab"][aria-label="' + label + '"]') + '.click()');
    assert.equal(await evaluate('Boolean(' + editTool + ')'), false);
    await evaluate('window.modeControl = ' + mode + '; window.modeControl.click()');
    await until(() => evaluate(`Boolean(${docView('.office-ribbon-head')}) && !${docView('.document-ribbon')}.hidden && ${docView('.document-reading-controls')}.hidden`), 'editor uses its own ribbon ' + name);
    await openRibbon('开始');
    await until(() => evaluate('Boolean(document.querySelector("button.icon-button[aria-label=只读]") && ' + editTool + ')'),
      'format-specific edit controls ' + name);
    assert.equal(await evaluate('window.modeControl === document.querySelector(".document-mode")'), true);
    assert.equal(await evaluate('window.modeControl.getAttribute("aria-pressed")'), 'true');
    const editingModeBounds = await evaluate('window.modeControl.getBoundingClientRect().toJSON()');
    for (const edge of ['left', 'right', 'bottom']) {
      assert.equal(editingModeBounds[edge], modeBounds[edge], 'mode toggle stays anchored in the file footer in ' + name);
    }
    const expectedTabs = spreadsheet ? ['开始', '插入', '页面', '公式', '数据', '审阅', '视图', '工具']
      : portable ? ['开始', '编辑', '页面', '批注', '工具', '填写并签名', '保护', '转换']
        : name.endsWith('.pptx') ? ['开始', '插入', '设计', '切换', '动画', '放映', '审阅', '视图', '工具']
          : ['开始', '插入', '页面', '引用', '审阅', '视图', '工具', '设计', '开发工具'];
    assert.deepEqual(await evaluate(`Array.from(${docView('.document-ribbon-tabs')}.querySelectorAll('[role=tab]:not(.office-context-tab)'),
      tab => tab.textContent)`), expectedTabs, 'standard ribbon tab order in ' + name);
    const completeGroups = `(() => {
      const groups = ${docView('.office-ribbon-groups')};
      const slots = Array.from(groups.querySelectorAll('.office-group-slot'));
      const rail = groups.getBoundingClientRect();
      const visible = slots.filter(slot => !slot.inert);
      const extra = slots.filter(slot => slot.inert || slot.hasAttribute('data-word-condensed'))
        .map(slot => slot.querySelector('.office-group-trigger').getAttribute('aria-label'));
      return { extra, shown: visible.length, total: slots.length, compact: visible.filter(slot => slot.dataset.officeGroup === 'compact').length, fits: visible.every(slot => {
        const span = slot.getBoundingClientRect();
        return span.left >= rail.left - 1 && span.right <= rail.right + 1;
      }) };
    })()`;
    const wideControls = await evaluate(`(() => {
      const tabs = ${docView('.document-ribbon-tabs')};
      const file = ${docView('.office-file-menu')}.getBoundingClientRect();
      const quick = ${docView('.office-quick-actions')}.getBoundingClientRect();
      const rect = tabs.getBoundingClientRect();
      const regions = [file, rect, quick].sort((a,b) => a.left - b.left);
      return tabs.scrollWidth <= tabs.clientWidth + 1 && regions.every((box, i) =>
        box.width > 0 && box.height > 0 && box.left >= 0 && box.right <= innerWidth + 1 &&
        (!i || regions[i-1].right <= box.left + 1));
    })()`);
    assert.equal(wideControls, true, 'wide editor separates the file menu, all ribbon tabs and quick actions in ' + name);
    const wideGroups = await evaluate(completeGroups);
    assert.ok(wideGroups.fits && wideGroups.compact < wideGroups.shown,
      'wide Home ribbon keeps visible groups unclipped in ' + name + ' ' + JSON.stringify(wideGroups));
    if (wideGroups.extra.length) {
      const trigger = docView('.office-group-overflow:enabled:not([hidden])');
      await evaluate(`${trigger}.click()`);
      const commands = await evaluate(`[...document.querySelectorAll('.menu [role=menuitem]')].map(item =>
        item.getAttribute('aria-label'))`);
      assert.deepEqual(commands, wideGroups.extra, 'every collapsed group remains available in order in ' + name);
      await evaluate(`document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true}))`);
    }
    if (!portable) {
      assert.ok(await evaluate(`(() => {
        const family = ${docView('.office-font-family')}.getBoundingClientRect();
        const size = ${docView('.office-font-size')}.getBoundingClientRect();
        const bold = ${docView('button[aria-label="加粗"]')}.getBoundingClientRect();
        const italic = ${docView('button[aria-label="斜体"]')}.getBoundingClientRect();
        return Math.abs(family.top - size.top) < 1 && size.left - family.right <= 4
          && Math.abs(bold.left - family.left) < 2 && bold.top >= family.bottom
          && italic.left - bold.right <= 4 && Math.abs(italic.top - bold.top) < 1;
      })()`), 'font selectors share a row above adjacent glyph buttons in ' + name);
    }
    await shot('document-wide-edit-' + name.split('.').at(-1));
    if (spreadsheet) {
      await checkSheetFooter(evaluate, 'edit');
      await checkSheetThemes(evaluate);
    }
    await assert.rejects(runtime.dispatch('document.command', { id: activeId, direction: 'undo', revision: readOnly.revision }),
      /读取当前文档版本/u);
    const undo = async () => {
      const button = docView('button[aria-label="撤销"]:not(:disabled)');
      await until(() => evaluate(`Boolean(${button})`), 'undo available in ' + name);
      await evaluate(button + '.click()');
      await until(async () => !(await runtime.dispatch('document.status', { id: activeId })).dirty, 'undo returns to clean AST in ' + name);
      await until(() => evaluate(`Boolean(${docView('button[aria-label="撤销"]:disabled')})`), 'undo redraws the document controls in ' + name);
    };
    const testChange = 'Workbench native text';
    const firstCell = async id => {
      const overview = (await runtime.dispatch('document.preview', { id, view: 'workbench' })).content;
      const { rows } = (await runtime.dispatch('document.preview', {
        id, view: 'grid', sheet: overview.workbook.sheets[0].id, rowStart: 1, columnStart: 1, rowCount: 1, columnCount: 1,
      })).content;
      return rows[0]?.cells[0];
    };
    const editedProjection = async id => {
      if (spreadsheet) return (await firstCell(id))?.formulaBarValue === '=1+2';
      const { content } = await runtime.dispatch('document.preview', { id, page: 1 });
      if (portable) return content.pageSizes.length === total + 1;
      const astText = content.word ? content.word.blocks.map(block => block.text).join(' ')
        : content.presentation.slides.flatMap(slide => slide.elements.map(shape => shape.text)).join(' ');
      return astText.includes(testChange);
    };
    if (spreadsheet) {
      await evaluate(`(() => {
        const formula = ${docView('.worksheet-formula-input[aria-label="公式栏"]')};
        formula.focus(); formula.value = '=1+2';
        formula.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
      })()`);
    } else if (name.endsWith('.docx')) {
      const body = docView('.document-body[data-word-paper-editor]');
      await until(() => evaluate(`(() => {
        const editor = ${body};
        const paragraph = editor?.querySelector('[data-paragraph][data-inline-editable]');
        if (!paragraph?.isContentEditable) return false;
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        let run;
        while ((run=walker.nextNode())) {
          if (!run.data.trim()) continue;
          editor.focus();
          window.getSelection().setBaseAndExtent(run, 0, run, 0);
          return true;
        }
        return false;
      })()`), 'a live paragraph accepts the caret in ' + name);
      await call('Input.insertText', {text:testChange + ' '});
    } else if (!portable) {
      const editable = docView('[data-inline-editable]');
      await until(() => evaluate('Boolean(' + editable + ')'), 'in-place native editor in ' + name);
      await evaluate(`${editable}.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
      const inline = docView('[data-slide-inline-editor]');
      await until(() => evaluate(`Boolean(${inline}?.isContentEditable && ${inline}===document.activeElement)`),
        'enter the native slide text editor in ' + name);
      await evaluate(`(() => {
        const range=document.createRange();
        range.selectNodeContents(${inline});
        range.collapse(false);
        const selection=window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
      })()`);
      await call('Input.insertText',{text:' '+testChange});
      for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{
        type, key:'Enter', code:'Enter', windowsVirtualKeyCode:13, modifiers:2 });
    } else {
      await openRibbon('页面');
      await evaluate(docView('button[aria-label="插入空白页"]') + '.click()');
      const confirm='document.querySelector(\'.pdf-page-import-preview[open] button[aria-label="确认页面变更"]:enabled\')';
      await until(()=>evaluate('Boolean('+confirm+')'),'preview the new native PDF page');
      await evaluate(confirm+'.click()');
    }
    await until(() => editedProjection(activeId), 'editor changes the native projection in ' + name);
    const resource = await runtime.dispatch('document.download', { id: activeId });
    const exported = join(home, 'native-edit-' + name);
    writeFileSync(exported, runtime.resources.bytes(resource.id));
    const reopened = await runtime.dispatch('document.open', { path: exported, workspace: workspace.id });
    assert.equal(await editedProjection(reopened.id), true, 'native edit survives serialization and reopening in ' + name);
    if (portable) await openRibbon('开始');
    await undo();
    if (name.endsWith('.docx')) {
      await evaluate(`(() => {
        const paragraph = ${docView('[data-inline-editable]')};
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        let run = walker.nextNode();
        while (run && !run.data.trim()) run = walker.nextNode();
        paragraph.focus();
        window.getSelection().setBaseAndExtent(run, 0, run, Math.min(run.length, 5));
        paragraph.dispatchEvent(new KeyboardEvent('keyup', { key: 'ArrowRight', bubbles: true }));
      })()`);
      await until(() => evaluate(`Boolean(${docView('button[aria-label="加粗"]:not(:disabled)')})`), 'Word font group follows the selected text');
      await evaluate(docView('button[aria-label="加粗"]') + '.click()');
      await until(async () => (await runtime.dispatch('document.status', { id: activeId })).dirty, 'Word ribbon updates native run formatting');
      await undo();
      await openRibbon('页面');
      await evaluate(docView('button[aria-label="横向纸张"]') + '.click()');
      await until(async () => {
        const { content } = await runtime.dispatch('document.preview', { id: activeId });
        return content.word.sections[0].pageLayout.orientation === 'landscape';
      }, 'Word layout ribbon changes the native section');
      await openRibbon('开始');
      await undo();
    } else if (name.endsWith('.pptx')) {
      await openRibbon('插入');
      await evaluate(docView('button[aria-label="复制幻灯片"]') + '.click()');
      await until(async () => (await runtime.dispatch('document.preview', { id: activeId })).content.presentation.slides.length === total + 1,
        'the presentation ribbon duplicates the active slide');
      await openRibbon('开始');
      await undo();
      await openRibbon('设计');
      await evaluate(`(() => {
        const color = ${docView('input[aria-label="背景颜色"]')};
        color.value = '#2f7873';
        color.dispatchEvent(new Event('change', { bubbles: true }));
      })()`);
      await until(async () => (await runtime.dispatch('document.preview', { id: activeId })).content.presentation.slides[0].background.fill.color?.toLowerCase() === '#2f7873',
        'presentation ribbon changes native slide background');
      await undo();
      await openRibbon('开始');
      await openRibbon('插入');
      await evaluate(docView('button[aria-label="表格"]') + '.click()');
      const tableSize = `document.querySelector('.office-slide-table-grid [data-rows="3"][data-columns="3"]')`;
      await until(() => evaluate('Boolean(' + tableSize + ')'), 'PowerPoint offers a 3 by 3 table');
      await evaluate(tableSize + '.click()');
      const slideTable = docView('.document-pages .slide-surface:not([hidden]) .office-slide-table');
      await until(() => evaluate(slideTable + '?.rows.length === 3'), 'PowerPoint Insert creates a native table');
      await evaluate(slideTable + '.querySelector("td").click()');
      await until(() => evaluate(`Boolean(${docView('button[role=tab][aria-label="表格工具"]')})`), 'selected table opens contextual tools');
      await openRibbon('表格工具');
      await evaluate(docView('button[aria-label="向下插入行"]') + '.click()');
      await until(async () => {
        const { content } = await runtime.dispatch('document.preview', { id: activeId });
        return content.presentation.slides[0].elements.find(element => element.type === 'table')?.rows.length === 4;
      }, 'PowerPoint table ribbon writes native rows');
      await until(() => evaluate(slideTable + '?.rows.length === 4'), 'PowerPoint redraws the changed table');
      await evaluate(docView('button[aria-label="撤销"]:not(:disabled)') + '.click()');
      await until(() => evaluate(slideTable + '?.rows.length === 3'), 'the table row edit can be undone independently');
      await undo();
      const shape = docView('.document-pages .slide-surface:not([hidden]) [data-slide-shape]');
      await evaluate(shape + '.click()');
      await openRibbon('动画');
      const animate = docView('button[aria-label="添加动画"]:not(:disabled)');
      await until(() => evaluate(`Boolean(${animate})`), 'selected shape enables the animation command');
      await evaluate(animate + '.click()');
      await evaluate('document.querySelector(".form-popover form").requestSubmit()');
      let animatedShape;
      await until(async () => {
        const { content } = await runtime.dispatch('document.preview', { id: activeId });
        animatedShape = content.presentation.slides[0].animations.find(effect => effect.preset === 'appear')?.targetShapeId;
        return Boolean(animatedShape);
      }, 'PowerPoint animation ribbon saves a native entrance');
      await until(() => evaluate(`Boolean(${docView('button[aria-label="删除动画"]:not(:disabled)')})`),
        'the slide editor has loaded the new animation before starting playback');
      await openRibbon('放映');
      await evaluate(docView('button[aria-label="从当前页放映"]') + '.click()');
      const presenting = 'document.querySelector(' + JSON.stringify('.office-slideshow [data-presentation-shape="' + animatedShape + '"]') + ')';
      const opacity = `(${presenting} && getComputedStyle(${presenting}).opacity)`;
      await until(() => evaluate(opacity + ' === "0"'), 'the native entrance initially hides the animated shape');
      await evaluate('document.querySelector(".office-slideshow button[aria-label=下一页]").click()');
      await until(() => evaluate(opacity + ' === "1"'), 'the click-driven native entrance reveals the shape');
      await evaluate('document.querySelector(".office-slideshow button[aria-label=关闭]").click()');
      await openRibbon('开始');
      await undo();
    } else if (spreadsheet) {
      await until(() => evaluate('Boolean(' + docView('td[data-cell="A1"]') + ')'), 'grid redraw after formula undo');
      await evaluate(`${docView('td[data-cell="A1"]')}.click()`);
      const field = docView('.worksheet-editing .worksheet-cell-input[data-cell="A1"]');
      const input = async (value,key) => {
        await evaluate(`${docView('.worksheet-grid')}.focus()`);
        for (const type of ['keyDown','keyUp']) {
          await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
        }
        await until(() => evaluate('Boolean(' + field + ')'), 'F2 edits the active worksheet cell');
        await evaluate(`${field}.select()`);
        await call('Input.insertText',{text:value});
        const windowsVirtualKeyCode = key === 'Escape' ? 27 : 13;
        for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
        await until(() => evaluate('!' + field), 'the cell editor closes on '+key);
      };
      await input('discard','Escape');
      assert.equal((await runtime.dispatch('document.status', { id: activeId })).dirty, false);
      await input("'00123",'Enter');
      await until(async () => (await firstCell(activeId))?.value === '00123',
        'explicit worksheet text retains leading zeroes in the native AST');
      await undo();
      await until(() => evaluate(`Boolean(${docView('td[data-cell="A2"]')})`), 'sheet cells return after undo');
      await evaluate(docView('td[data-cell="A2"]') + '.click()');
      await until(() => evaluate(`Boolean(${docView('button[aria-label="加粗"]:not(:disabled)')})`), 'sheet formats active cell');
      await evaluate(docView('button[aria-label="加粗"]') + '.click()');
      await until(async () => (await runtime.dispatch('document.status', { id: activeId })).dirty, 'sheet ribbon updates the active cell format');
      await undo();
    } else if (portable) {
      const pagePreview = async () => (await runtime.dispatch('document.preview', { id: activeId, page: 1 })).content;
      const rotation = async () => (await pagePreview()).pageSizes[0].rotation ?? 0;
      const squares = async () => (await pagePreview()).pages[0].annotations.filter(item => item.subtype === 'Square').length;
      await openRibbon('编辑');
      const clearStyle = docView('button[aria-label="清除文字直接式样"]');
      await until(() => evaluate(clearStyle + '?.disabled === true'), 'PDF text formatting stays disabled without a text selection');
      const originalRotation = await rotation();
      await openRibbon('页面');
      const organize = docView('.office-nav button[aria-label="组织页面"]');
      const thumb = docView('.office-nav [data-office-pdf-page="1"]');
      await until(() => evaluate('Boolean(' + organize + ')'), 'PDF page organization');
      await evaluate(organize + '.click()');
      await evaluate(thumb + '.click()');
      await evaluate(docView('.office-nav button[aria-label="旋转选中页"]:enabled') + '.click()');
      await evaluate(`document.querySelector('[role=menuitem][aria-label="顺时针旋转 90°"]').click()`);
      await until(async () => await rotation() === (originalRotation + 90) % 360, 'PDF page group rotates the native page');
      await undo();
      await until(async () => await rotation() === originalRotation, 'undo restores PDF page rotation');
      const originalSquares = await squares();
      await openRibbon('批注');
      await evaluate(docView('button[aria-label="在页上添加批注"]') + '.click()');
      await evaluate(`document.querySelector('[role=menuitemradio][aria-label="矩形标注"]').click()`);
      const from = await evaluate(`(() => {
        const page = ${docView('.pdf-stage[data-page="1"]')};
        page.scrollIntoView({block:'center'});
        const r = page.getBoundingClientRect();
        return {x:r.x+r.width*.45, y:r.y+r.height*.45};
      })()`);
      for (const type of ['mousePressed','mouseMoved','mouseReleased']) {
        const delta = type === 'mousePressed' ? 0 : 56;
        await call('Input.dispatchMouseEvent',{type,button:'left',buttons:type==='mouseReleased'?0:1,
          x:from.x+delta,y:from.y+delta,clickCount:1});
      }
      await until(async () => await squares() === originalSquares + 1, 'PDF comment ribbon adds exactly one native annotation');
      await shot('document-pdf-rectangle');
      await undo();
      await until(async () => await squares() === originalSquares, 'undo removes the new PDF rectangle');
      await openRibbon('开始');
    }
    await maximizeEditor(false);
    await until(() => evaluate('Boolean(' + docView('.document-ribbon:not([hidden])') + ')'), 'edit view restores to the workspace ' + name);
    await shot('document-' + name.split('.').at(-1));
    await resize(920, 820);
    await until(() => evaluate('innerWidth === 920 && document.querySelectorAll(".dock").length === 3'), 'compact ribbon in ' + name);
    if (spreadsheet) await checkSheetFooter(evaluate, 'narrow');
    await openRibbon(portable ? '编辑' : '开始');
    const more = docView('.office-group-overflow:not([hidden])');
    await until(async () => {
      const groups = await evaluate(completeGroups);
      return groups.fits && (groups.compact || groups.shown < groups.total && await evaluate('Boolean(' + more + ')'));
    }, 'extra groups can be reached without clipping in ' + name);
    const moreGroup = portable ? '文档信息' : '编辑';
    const groupTrigger = docView('.office-group-slot[data-office-group="compact"] .office-group-trigger[aria-label="' + moreGroup + '"]');
    if (await evaluate('Boolean(' + groupTrigger + ')')) await evaluate(groupTrigger + '.click()');
    else {
      await evaluate(more + '.click()');
      const openGroup = 'document.querySelector(' + JSON.stringify('.menu [role=menuitem][aria-label="' + moreGroup + '"]') + ')';
      await evaluate(openGroup + '.click()');
    }
    const popup = 'document.querySelector(".office-group-popup")';
    await until(() => evaluate(popup + '?.getAttribute("aria-label") === ' + JSON.stringify(moreGroup)), 'the overflow shows the whole requested group in ' + name);
    if (name.endsWith('.docx')) {
      await shot('ribbon-narrow-group');
      await evaluate(`${popup}.querySelector(${JSON.stringify('button[aria-label="替换文字"]')}).click()`);
      const replaceDialog = docView('.word-advanced-find[open][aria-label="查找和替换"]');
      await until(() => evaluate(`Boolean(${replaceDialog}?.querySelector('button[aria-label="预览替换范围"]'))`),
        'Word overflow opens the native find-and-replace dialog');
      await evaluate(`${replaceDialog}.querySelector('button[aria-label="关闭"]').click()`);
    }
    await evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));`);
    const activeTab = docView('.document-ribbon-tab[aria-selected="true"]');
    const lastTab = await evaluate(`(() => {
      ${activeTab}.focus({preventScroll:true});
      return [...${docView('.document-ribbon-tabs')}.querySelectorAll('button[role=tab]')].at(-1)?.dataset.officeTab;
    })()`);
    assert.ok(lastTab);
    await call('Input.dispatchKeyEvent', {type:'rawKeyDown',key:'End',code:'End',windowsVirtualKeyCode:35});
    await call('Input.dispatchKeyEvent', {type:'keyUp',key:'End',code:'End',windowsVirtualKeyCode:35});
    const selectedTab = () => evaluate(`(() => {
      const tab = ${activeTab};
      const frame = ${docView('.document-ribbon-tabs')}.getBoundingClientRect();
      const bounds = tab.getBoundingClientRect();
      return { id:tab.dataset.officeTab, inert:tab.inert, focus:tab===document.activeElement,
        left:bounds.left, right:bounds.right, start:frame.left, end:frame.right };
    })()`);
    await until(async () => {
      const t = await selectedTab();
      return t.id===lastTab && !t.inert && t.focus && t.left>=t.start-1 && t.right<=t.end+1;
    }, 'keyboard navigation keeps the selected tab fully visible in ' + name).catch(async error => {
      throw new Error(JSON.stringify({lastTab,actual:await selectedTab()}), {cause:error});
    });
    await shot('document-keyboard-' + name.split('.').at(-1));
    const collapse = docView('button[aria-label="折叠功能区"]');
    await evaluate(collapse + '.click()');
    assert.equal(await evaluate(docView('.office-ribbon-body') + '.hidden'), true);
    await evaluate(`${activeTab}.focus(); ${activeTab}.dispatchEvent(new KeyboardEvent('keydown', { key: 'Home', bubbles: true }));`);
    assert.equal(await evaluate(docView('.office-ribbon-body') + '.hidden'), false);
    if (name.endsWith('.docx') || name.endsWith('.pdf')) {
      const tabVisibility = `(() => {
        const strip = document.querySelector('.document-pane').closest('.dock').querySelector('.tabs');
        const visible = strip.getBoundingClientRect();
        const active = strip.querySelector('.tab[data-active=true]').getBoundingClientRect();
        return { active: [active.left, active.right], strip: [visible.left, visible.right], scroll: strip.scrollLeft,
          overflow: strip.parentElement.hasAttribute('data-tab-overflow') };
      })()`;
      try {
        await until(async () => {
          const { active, strip } = await evaluate(tabVisibility);
          return active[0] >= strip[0] - 1 && active[1] <= strip[1] + 1;
        }, 'active document tab remains visible after resizing in ' + name);
      } catch (error) {
        throw new Error(error.message + ' ' + JSON.stringify(await evaluate(tabVisibility)), { cause: error });
      }
      if (name.endsWith('.docx')) {
        assert.ok(await evaluate(`(() => {
          const page = document.querySelector('.office-page');
          const { paddingLeft, paddingRight } = getComputedStyle(page);
          const toolbar = document.querySelector('.office-ribbon-groups');
          return page.clientWidth - parseFloat(paddingLeft) - parseFloat(paddingRight) >= 160 && toolbar.clientWidth <= page.closest('.document-pane').clientWidth;
        })()`), 'Word text retains readable width and a stable edit toolbar');
        await shot('document-narrow');
      } else {
        assert.ok(await evaluate(`(() => {
          const page = document.querySelector('.pdf-stage');
          return page.getBoundingClientRect().right <= page.closest('.document-body').getBoundingClientRect().right
            && document.querySelector('.pdf-text span')?.getBoundingClientRect().width > 0;
        })()`), 'PDF preview and text layer fit the document Dock');
      }
    }
    await resize(1280, 900);
    if (name.endsWith('.xlsx')) {
      await openFileTree();
      const copy = 'sample1-watched-copy.xlsx';
      await evaluate(`${docView('.office-file-menu[aria-label=文件]')}.click()`);
      await evaluate('Array.from(document.querySelectorAll(".menu button")).find(item => item.textContent.trim() === "另存为").click()');
      await until(() => evaluate(`Boolean(${pathPicker})`), 'Excel opens the shared Save As picker');
      await evaluate(`(() => {
        const filename = ${pathPicker}.querySelector('[aria-label="文件名"]');
        filename.value = ${JSON.stringify(copy)};
        filename.dispatchEvent(new Event('input'));
      })()`);
      await evaluate(`${pickerAccept}.click()`);
      await until(async () => existsSync(join(home, copy)) && await evaluate(`Boolean(${fileRow(copy)})`),
        'Excel Save As appears in the open tree without switching workspace');
    }
    if (name.endsWith('.docx')) {
      await until(() => evaluate('innerWidth === 1280 && Boolean(document.querySelector(".office-page"))'), 'Word returned to full width');
      await openRibbon('插入');
      await evaluate(docView('button[aria-label="插入段落"]') + '.click()');
      await until(() => evaluate('Boolean(document.querySelector(".form-popover textarea"))'), 'insert paragraph entry');
      await evaluate(`(() => {
        const text = document.querySelector('.form-popover textarea');
        text.focus();
        text.value = 'WorkBench document change';
        text.dispatchEvent(new InputEvent('input',{bubbles:true}));
        text.closest('form').querySelector('button[type=submit]').click();
      })()`);
      const dirty = 'document.querySelector("[data-view=document] .tab[data-active=true] .tab-dirty")';
      await until(() => evaluate('!' + dirty + '.hidden && !document.querySelector(".form-popover")'), 'dirty document tab');
      await evaluate('document.querySelector(".document-mode").click()');
      await until(() => evaluate('document.querySelector(".document-ribbon").hidden'), 'Word switched back to read-only');
      assert.equal(await evaluate(dirty + '.hidden'), false);
      assert.ok(await evaluate('document.querySelector(".document-body").textContent.includes("WorkBench document change")'));

      await openChat(nested.id);
      assert.equal(await evaluate('document.querySelectorAll("[data-window=editor] [data-file-tab]").length'), 0);
      await openFileTree();
      await until(() => evaluate('Boolean(' + match + ')'), 'the same document is available in the child chat');
      await evaluate(match + '.click()');
      await until(() => evaluate('Boolean(document.querySelector(".office-page"))'), 'child chat document loaded');
      assert.equal(await evaluate('document.querySelector("[data-view=document] .tab[data-active=true]").dataset.documentId'), activeId);
      assert.ok(await evaluate('document.querySelector(".document-body").textContent.includes("WorkBench document change")'));
      await openChat();
      await until(() => evaluate('document.querySelector(".document-body")?.textContent.includes("WorkBench document change")'),
        'the parent document draft returns when switching back');
      await openHome(primaryGroup);
      await openFileTree();
      await until(() => evaluate('Boolean(' + match + ')'), 'document is available from the workspace home');
      await evaluate(match + '.click()');
      await until(() => evaluate('Boolean(document.querySelector(".office-page"))'), 'home document loaded');
      assert.ok(await evaluate('document.querySelector(".document-body").textContent.includes("WorkBench document change")'));
      const homeDocument = await evaluate('document.querySelector("[data-view=document] .tab[data-active=true]").dataset.documentId');
      assert.equal(homeDocument, activeId);
      assert.equal((await runtime.dispatch('document.status', { id: homeDocument, homeWorkspace: workspace.id })).dirty, true);
      await assert.rejects(runtime.dispatch('tool.invoke', { name: 'document_read', session: first.id, input: { id: homeDocument } }), /Agent/u);
      await openChat();
      await until(() => evaluate('document.querySelector(".document-body")?.textContent.includes("WorkBench document change")'),
        'the same document draft stays open when returning to the chat');

      const copies = join(home, 'Saved copies');
      const original = readFileSync(join(home, name));
      mkdirSync(copies);
      await evaluate('document.querySelector(".document-mode").click()');
      await until(() => evaluate('Boolean(document.querySelector(".office-file-menu[aria-label=文件]")) && !document.querySelector(".document-ribbon").hidden'), 'Word file menu');
      await evaluate('document.querySelector(".office-file-menu[aria-label=文件]").click()');
      await evaluate('Array.from(document.querySelectorAll(".menu button")).find(item => item.textContent.trim() === "另存为").click()');
      await until(() => evaluate(`${pathPicker} && Boolean(${pickerRow('Saved copies')})`), 'Save As uses the common folder list');
      await evaluate(`${pickerRow('Saved copies')}.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))`);
      await until(() => evaluate(`${pathPicker}.querySelector('.path-picker-toolbar input').value.endsWith('Saved copies')
        && !${pickerAccept}.disabled`), 'Save As navigates to the selected folder');
      await evaluate(`(() => {
        const filename = ${pathPicker}.querySelector('[aria-label="文件名"]');
        filename.value = 'saved.docx';
        filename.dispatchEvent(new Event('input'));
      })()`);
      await shot('save-as-picker');
      await evaluate(`${pickerAccept}.click()`);
      await until(async () => existsSync(join(copies, 'saved.docx')) && await evaluate(`!${pathPicker} && ${dirty}.hidden`),
        'Save As writes a separate file through the shared chooser');
      assert.deepEqual(readFileSync(join(home, name)), original);
      await openFileTree();
      const copiesRow = fileRow('Saved copies');
      await until(() => evaluate(`Boolean(${copiesRow})`), 'the real Save As destination is visible in the current workspace');
      await evaluate(`if (${copiesRow}.getAttribute('aria-expanded') === 'false') ${copiesRow}.click()`);
      await until(() => evaluate(`Boolean(${fileRow('saved.docx')})`), 'the Save As copy is visible without changing workspace');
    }
    console.log('Web verified native document editing and responsive ribbon for ' + name);
  }
  console.log('DOCX, XLSX, PPTX and PDF support search and copy in read mode and switch to editing in one additional Dock');
  return rightDock;
}
