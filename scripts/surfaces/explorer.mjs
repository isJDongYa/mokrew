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
import { readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

export async function checkExplorer(web, project, navigation, fixtures) {
  const { evaluate, until, shot, dockId, openFileTree, rail, moveWindow } = web;
  const { runtime, workspace, otherWorkspace } = project;
  const { choose, fileScope, searchScope, fileRow, leftDock } = navigation;
  const { notes, guide, guidePath, nestedExponent, matrix, bracketedArray, shortFormula, wideFormula, previewCode, svg } = fixtures;
  await choose(fileScope, workspace.id);
  await evaluate('document.querySelector("#activity [data-rail-view=search]").click()');
  await choose(searchScope, otherWorkspace.id);
  assert.equal(await evaluate(searchScope + '.selectedOptions[0].textContent'), otherWorkspace.name);
  const searchInput = (fields) => evaluate(`(() => {
    for (const [field, value] of ${JSON.stringify(fields)}) {
      const input = document.querySelector('.search-form ' + field);
      input.value = value;
      input.dispatchEvent(new Event('input', { bubbles: true }));
    }
  })()`);
  const searchPaths = () => evaluate('[...document.querySelectorAll(".search-result-list .search-location")].map(path => path.textContent)');
  assert.equal(await evaluate('document.querySelector(".search-form [aria-label=替换为]").parentElement.hidden'), true);
  await searchInput([['input[type=search]', 'needle'], ['[aria-label^=包含路径]', 'notes/**/*.md']]);
  await until(() => evaluate('document.querySelectorAll(".search-result-list > li > button.search-hit").length === 2'),
    'matching lines appear as individual result rows');
  assert.deepEqual(await searchPaths(), ['notes/guide.md', 'notes/private/keep.md']);
  assert.equal(await evaluate('document.querySelector(".search-hit").title.endsWith("guide.md:2:7")'), true);
  await searchInput([['[aria-label^=排除路径]', 'notes/private/']]);
  await until(() => evaluate('document.querySelector(".navigator-feedback")?.textContent.includes("2 处匹配，1 个文件")'), 'case insensitive, filtered workspace search');
  assert.deepEqual(await searchPaths(), ['notes/guide.md']);
  const additionalMatch = join(notes, 'live-match.md');
  writeFileSync(additionalMatch, 'needle from an external editor');
  await until(async () => (await searchPaths()).includes('notes/live-match.md'), 'an active search sees external additions')
    .catch(async error => {
      const state = await evaluate(`({
        notice: document.querySelector('.navigator-feedback')?.textContent,
        filters: [...document.querySelectorAll('.search-form input')].map(i => i.value),
      })`);
      throw new Error(JSON.stringify({state, paths:await searchPaths()}), {cause:error});
    });
  rmSync(additionalMatch);
  await until(async () => !(await searchPaths()).includes('notes/live-match.md'), 'an active search sees external removals');
  await evaluate('document.querySelector(".search-hit").click()');
  await until(() => evaluate('document.querySelector(".editor-position")?.textContent === "行 2，列 7"'), 'search result reveals the exact line and column');
  await shot('search-jump');
  const setText = value => evaluate(`monaco.editor.getModels()[0].setValue(${JSON.stringify(value)})`);
  await setText(guide.replaceAll('\r\n', '\n') + 'Local edit');
  await evaluate('document.querySelector(".search-action[aria-expanded]").click()');
  const replacementField = '[aria-label=替换为]';
  const searchControls = await evaluate(`['input[type=search]', '${replacementField}', '[aria-label^=包含路径]', '[aria-label^=排除路径]']
    .map(selector => {
      const input = document.querySelector('.search-form ' + selector);
      const { left, right, height } = input.getBoundingClientRect();
      return { left, right, height, radius: getComputedStyle(input).borderRadius };
    })`);
  assert.equal(searchControls[0].left, searchControls[1].left);
  assert.equal(searchControls[0].right, searchControls[3].right);
  assert.ok(searchControls.every(control => control.height === 30 && control.radius === '0px'));
  await searchInput([[replacementField, 'thread']]);
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('.search-replacement-preview')].map(pair => {
    const before = pair.querySelector('mark');
    return [before.textContent, getComputedStyle(before).textDecorationLine, pair.querySelector('ins').textContent];
  })`), [['Needle', 'line-through', 'thread'], ['NEEDLE', 'line-through', 'thread']]);
  await shot('search-replace');
  await searchInput([[replacementField, '']]);
  assert.equal(await evaluate('document.querySelectorAll(".search-excerpt mark:not(.replace-before)").length'), 2);
  const replace = () => evaluate('document.querySelector(".search-form [aria-label=全部替换]").click()');
  await replace();
  await until(() => evaluate('document.querySelector("#notice").textContent.includes("未保存的改动")'), 'replace refuses to overwrite an open draft');
  assert.equal(readFileSync(guidePath, 'utf8'), guide);
  await setText(guide.replaceAll('\r\n', '\n'));
  await replace();
  await until(() => evaluate('document.querySelector(".navigator-feedback")?.textContent.includes("已替换 2 处")'), 'empty replacement applied');
  assert.equal(await evaluate('document.querySelector("[role=menuitem][aria-label=允许这次]")'), null);
  assert.equal(readFileSync(guidePath, 'utf8'), '# Surface guide\r\nStart  and .\r\n');
  assert.equal(readFileSync(join(notes, 'private', 'keep.md'), 'utf8'), 'Keep needle.\n');
  assert.equal(readFileSync(join(notes, 'ignore.txt'), 'utf8'), 'Keep needle.\n');
  assert.equal(runtime.snapshot().selectedWorkspaceId, workspace.id);
  await until(() => evaluate('monaco.editor.getModels()[0].getValue().includes("Start  and .")'), 'open clean editor refreshed after replacement');
  const editorAction = label => evaluate(`document.querySelector(${JSON.stringify('.editor-toolbar [aria-label="' + label + '"]')}).click()`);
  const maximizeEditor = async active => {
    await evaluate('document.querySelector("[data-window=editor] .dock-nav-menu").click()');
    await evaluate('document.querySelector(' + JSON.stringify('[role=menuitem][aria-label="' + (active ? '最大化' : '取消最大化') + '"]') + ').click()');
    await until(() => evaluate(`document.querySelectorAll('.dock').length === ${active ? 1 : 3}
      && ${active ? '' : '!'}(document.querySelector('[data-window=editor]').getBoundingClientRect().width > 1100)`),
    active ? 'the editor uses the full window' : 'the workspace restores the three Docks');
  };
  const rendersInlineExtensions = paper => evaluate(`(() => {
    const root = ${paper};
    const mark = root.querySelector('p mark');
    const details = root.querySelector('details');
    const scripts = root.querySelector('p:has(sub)');
    return root.querySelector('p kbd')?.textContent === 'Enter'
      && [...root.querySelectorAll('p code')].some(code => code.textContent === '<kbd>Enter</kbd>')
      && mark && getComputedStyle(mark).fontWeight === '600' && !mark.hasAttribute('onclick')
      && details?.open && details.querySelector('summary')?.textContent === 'HTML details'
      && details.querySelector('p')?.textContent === 'Block HTML content.'
      && scripts?.querySelector('sub')?.textContent === '2' && scripts.querySelector('sup')?.textContent === '2'
      && scripts.querySelector('sub').nextSibling?.textContent.startsWith('O')
      && scripts.querySelector('del')?.textContent === 'removed'
      && scripts.querySelector('code')?.textContent === 'H~2~O x^2^' && scripts.textContent.includes('Escaped x^2^');
  })()`);
  const checkMarkdownContrast = async article => {
    const pairs = await evaluate(`(() => {
      const root = ${article};
      const selectors = ['.markdown-heading-content', 'blockquote p', 'th', 'td', 'p code', 'mark', 'summary', '.markdown-renderer > p',
        '.task-list-item', '.markdown-code-label', '.markdown-code-copy', '.language-ts .token.keyword', '.language-ts .token.string'];
      if (root.matches('.markdown-preview-content')) selectors.push('.markdown-math-invalid > code');
      return selectors.map(selector => {
        const node = root.querySelector(selector);
        let surface = node;
        while (getComputedStyle(surface).backgroundColor === 'rgba(0, 0, 0, 0)') surface = surface.parentElement;
        return [selector, getComputedStyle(node).webkitTextFillColor, getComputedStyle(surface).backgroundColor];
      });
    })()`);
    const luminance = rgb => {
      const [r, g, b] = rgb.match(/\d+/gu).map(value => Number(value) / 255)
        .map(channel => channel <= .04045 ? channel / 12.92 : ((channel + .055) / 1.055) ** 2.4);
      return .2126 * r + .7152 * g + .0722 * b;
    };
    for (const [selector, ink, background] of pairs) {
      const a = luminance(ink);
      const b = luminance(background);
      assert.ok((Math.max(a, b) + .05) / (Math.min(a, b) + .05) >= 4.5, selector + ' contrast: ' + ink + ' on ' + background);
    }
  };
  const themedFlowchart = article => evaluate(`(async () => {
    const image = ${article}?.querySelector('.markdown-diagram');
    if (!image?.naturalWidth) return false;
    const svg = new DOMParser().parseFromString(await window.testDiagrams.get(image.src).text(), 'image/svg+xml');
    const [start, end] = svg.querySelectorAll('.nodeLabel');
    const palette = getComputedStyle(image);
    const output = document.createElement('span');
    output.style.color = palette.getPropertyValue('--markdown-emphasis');
    return svg.querySelector('style').textContent.includes('color:' + palette.getPropertyValue('--text').trim())
      && start.style.color === '' && end.style.color === output.style.color;
  })()`);
  const isWrapped = () => evaluate('document.querySelector(".editor-toolbar [aria-label=自动换行]").getAttribute("aria-pressed")');
  assert.equal(await isWrapped(), 'true');
  await editorAction('自动换行');
  assert.equal(await isWrapped(), 'false');
  await editorAction('预览 Markdown');
  assert.equal(await evaluate('document.querySelector(".editor-preview h1 .markdown-heading-content").textContent'), 'Surface guide');
  await shot('editor-markdown');
  await evaluate('document.querySelector("#activity [data-rail-view=editor]").click()');
  assert.equal(await dockId('editor'), undefined);
  await evaluate('document.querySelector("#activity [data-rail-view=editor]").click()');
  await until(() => evaluate('document.querySelector(".editor-preview h1 .markdown-heading-content")?.textContent === "Surface guide"'), 'editor restores Markdown preview');
  await editorAction('显示源文件');
  assert.equal(await isWrapped(), 'false');
  await setText('# Dirty change');
  await evaluate('document.querySelector("[data-view=editor] .tab-close").click()');
  await until(() => evaluate('Boolean(document.querySelector(".editor-close-dialog[open]"))'), 'editor dirty close prompt');
  await shot('editor-dirty-close');
  await evaluate('document.querySelector(".editor-close-dialog [aria-label=取消]").click()');
  assert.equal(await evaluate('monaco.editor.getModels()[0].getValue()'), '# Dirty change');
  await evaluate('document.querySelector("[data-view=editor] .tab-close").click()');
  await until(() => evaluate('Boolean(document.querySelector(".editor-close-dialog[open]"))'), 'dirty close reopened');
  await evaluate('document.querySelector(".editor-close-dialog [aria-label=放弃]").click()');
  await until(() => dockId('editor-empty'), 'closing the last file leaves the empty Editor');
  await openFileTree();
  await until(() => evaluate(`Boolean(${fileRow('reading-preview.md')})`), 'Markdown fixture in the file tree');
  await evaluate(fileRow('reading-preview.md') + '.click()');
  await until(() => evaluate(`(() => {
    const lines = document.querySelector('.editorHost .view-lines');
    const font = [...document.fonts].find(face => face.family.includes('Fira Code'));
    return lines && font?.status === 'loaded' && getComputedStyle(lines).fontSize === '14px'
      && getComputedStyle(lines).fontFamily.includes('Fira Code') && monaco.editor.getModels()[0].getOptions().tabSize === 2;
  })()`), 'source uses the packaged Fira Code and two-space indentation');
  await shot('editor-source');
  await editorAction('预览 Markdown');
  const article = 'document.querySelector(".markdown-preview-content")';
  await evaluate('document.fonts.ready.then(() => true)');
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${article};
    const heading = paper.querySelector('h1');
    const section = paper.querySelector('h2');
    return [getComputedStyle(paper).fontFamily.split(',')[0], getComputedStyle(paper).paddingInlineStart,
      Math.round(parseFloat(getComputedStyle(heading).fontSize)), getComputedStyle(paper.firstElementChild).display,
      parseFloat(getComputedStyle(section).marginBlockStart) > parseFloat(getComputedStyle(section.nextElementSibling).marginBlockStart),
      [...document.fonts].filter(face => face.family.includes('Sarasa UI SC') && face.status === 'loaded').length];
  })()`), ['"Sarasa UI SC"', '36px', 23, 'flow-root', true, 2]);
  await checkMarkdownContrast(article);
  assert.equal(await evaluate(`getComputedStyle(${article}.querySelector('.markdown-subtitle em')).fontStyle`), 'normal');
  assert.deepEqual(await evaluate(`[...${article}.querySelectorAll('.markdown-outline a')].map(link => link.getAttribute('href'))`),
    ['#editor-preview', '#usage', '#html-destination', '#usage-2', '#' + encodeURIComponent('最后一节')]);
  assert.ok(await rendersInlineExtensions(article), 'the editor renders HTML, superscripts, and subscripts');
  assert.deepEqual(await evaluate(`(() => {
    const table = ${article}.querySelector('.markdown-table table');
    const cell = getComputedStyle(table.querySelector('tbody td:last-child'));
    const header = getComputedStyle(table.querySelector('th'));
    const frame = getComputedStyle(table.parentElement);
    return [table.textContent.includes('Document'), frame.borderInlineStartWidth, frame.borderRadius,
      cell.borderInlineStartWidth, cell.borderBlockEndWidth, header.borderBlockEndWidth,
      cell.textAlign, cell.whiteSpace, header.backgroundColor !== 'rgba(0, 0, 0, 0)'];
  })()`), [true, '1px', '7px', '0px', '0px', '1px', 'right', 'nowrap', true]);
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const pre = paper.querySelector('.markdown-code-block:has(.language-text) pre');
    return pre.scrollWidth > pre.clientWidth && paper.parentElement.scrollWidth <= paper.parentElement.clientWidth;
  })()`), 'long Markdown source scrolls within its code block');
  assert.equal(await evaluate(`${article}.querySelectorAll('input[type=checkbox]:disabled').length`), 2);
  assert.equal(await evaluate(`${article}.querySelectorAll('.katex').length`), 15);
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const math = [...paper.querySelectorAll('.markdown-math-block')];
    return math.length === 10 && paper.querySelectorAll('blockquote .katex-display').length === 2
      && paper.textContent.includes('Costs $5 and $10.')
      && [...paper.querySelectorAll('.markdown-code-block pre')].some(block => block.textContent.includes('user_config = dev_value'))
      && paper.querySelector('.markdown-math-invalid').textContent.includes('unknownFixtureMath');
  })()`));
  const repairedExpressions = [nestedExponent, '\\left|\\frac{dx}{dy} \\right|', '\\left\\|\\vec{v} \\right\\|'];
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${article};
    const sources = [...paper.querySelectorAll('.markdown-math-inline annotation')].map(node => node.textContent);
    return sources.filter(source => ${JSON.stringify(repairedExpressions)}.includes(source));
  })()`), repairedExpressions, 'nested exponents and incomplete delimiters render inline');
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const surfaces = [...paper.querySelectorAll('.markdown-math-surface')];
    const formula = source => surfaces.find(surface => surface.querySelector('annotation')?.textContent === source);
    const matrices = ${JSON.stringify([matrix, bracketedArray])}.map(source => formula(source));
    return matrices.every(surface => surface?.querySelectorAll('mtable mtr').length === 2)
      && [...paper.querySelectorAll('p sup')].some(sup => sup.textContent === '{ab}')
      && [...paper.querySelectorAll('p')].some(p => p.textContent.includes('This is an unfinished example.'));
  })()`), 'complete matrix environments render while braced scripts and ordinary prose retain their syntax');
  assert.ok(await evaluate(`(() => {
    const surfaces = [...${article}.querySelectorAll('.markdown-math-surface')];
    const formula = source => surfaces.find(surface => surface.querySelector('annotation')?.textContent === source);
    const short = formula(${JSON.stringify(shortFormula)});
    const wide = formula(${JSON.stringify(wideFormula)});
    if (!short || !wide || short.scrollWidth !== short.clientWidth || short.scrollHeight !== short.clientHeight
      || wide.scrollWidth <= wide.clientWidth) return false;
    wide.scrollLeft = wide.scrollWidth;
    return wide.scrollLeft > 0;
  })()`), 'formulas that fit have no scrollbar and wide formulas can scroll horizontally');
  await evaluate(`${article}.querySelector('[data-footnote-ref]').click()`);
  assert.ok(await evaluate(`document.activeElement.textContent.includes('Shared preview note')`));
  assert.equal(await evaluate(`${article}.querySelector('[data-footnotes] h2').textContent`), '脚注');
  assert.equal(await evaluate(`${article}.querySelector('p code').textContent`), '$price$');
  assert.deepEqual(await evaluate(`(() => {
    const block = ${article}.querySelector('.markdown-code-block:has(.language-ts)');
    const keyword = block.querySelector('.token.keyword');
    const literal = block.querySelector('.token.string');
    const meta = block.querySelector('.markdown-code-meta').getBoundingClientRect();
    const pre = block.querySelector('pre').getBoundingClientRect();
    const copy = block.querySelector('.markdown-code-copy');
    return [block.querySelector('.markdown-code-label').textContent, keyword.textContent, getComputedStyle(keyword).color, getComputedStyle(literal).color,
      copy.textContent, copy.getAttribute('aria-label'), getComputedStyle(copy.querySelector('.icon')).maskImage.includes('/copy.svg'),
      meta.top >= block.getBoundingClientRect().top && meta.bottom <= pre.top];
  })()`), ['TypeScript', 'const', 'rgb(242, 165, 62)', 'rgb(141, 179, 127)', '', '复制', true, true]);
  const codeCopy = `${article}.querySelector('.markdown-code-block:has(.language-ts) .markdown-code-copy')`;
  await evaluate(codeCopy + '.click()');
  assert.equal(await evaluate('navigator.clipboard.readText()'), previewCode);
  assert.equal(await evaluate(codeCopy + '.textContent'), '');
  assert.equal(await evaluate(`${codeCopy}.getAttribute('aria-label')`), '已复制');
  assert.equal(await evaluate(`getComputedStyle(${codeCopy}.querySelector('.icon')).maskImage.includes('/check.svg')`), true);
  await until(() => evaluate(`${codeCopy}.getAttribute('aria-label') === '复制'`), 'code copy icon returns after feedback');
  assert.equal(await evaluate(codeCopy + '.textContent'), '');
  assert.equal(await evaluate(`getComputedStyle(${codeCopy}.querySelector('.icon')).maskImage.includes('/copy.svg')`), true);
  await evaluate(`${article}.querySelector('.markdown-math-block').dispatchEvent(new MouseEvent('dblclick'))`);
  assert.equal(await evaluate('navigator.clipboard.readText()'), 'E = mc^2');
  await until(() => evaluate(`(() => {
    const diagram = ${article}?.querySelector('.markdown-diagram');
    const fallback = ${article}?.querySelector('.markdown-diagram-status');
    return diagram?.naturalWidth > 0 && fallback?.closest('.markdown-mermaid').querySelector('pre:not([hidden])')?.textContent.includes('not a Mermaid diagram');
  })()`), 'bundled Mermaid renders a diagram and preserves unrenderable source');
  assert.ok(await themedFlowchart(article), 'the editor diagram uses the theme text and highlights its output');
  await shot('editor-reading-preview');
  await maximizeEditor(true);
  assert.ok(await evaluate(`(() => {
    const paper = ${article};
    const rect = paper.getBoundingClientRect();
    const viewport = paper.parentElement;
    return rect.width === 1072 && paper.firstElementChild.getBoundingClientRect().width === 1000
      && Math.abs(rect.left - viewport.getBoundingClientRect().left - (viewport.clientWidth - rect.width) / 2) < 1;
  })()`), 'wide Markdown preview centers a 1000-pixel content area inside the page padding');
  await maximizeEditor(false);
  await evaluate(`${article}.querySelector('p a[href="#html-destination"]').click()`);
  assert.ok(await evaluate('document.activeElement.id.endsWith("-html-destination")'));
  await evaluate(`${article}.querySelector('.markdown-outline li:last-child a').click()`);
  assert.ok(await evaluate('document.activeElement.id.endsWith("-最后一节")'));
  assert.ok(await evaluate(`${article}.parentElement.scrollTop > 0`));
  await evaluate(fileRow('editor-logo.svg') + '.click()');
  await until(() => evaluate('monaco.editor.getModels()[0]?.getValue().startsWith("<svg")'), 'SVG source loaded in the editor');
  await setText(svg.replace('width="120" height=', 'width="144" height='));
  await editorAction('预览 SVG');
  await until(() => evaluate('document.querySelector(".editor-svg-preview img")?.naturalWidth === 144'), 'SVG preview reads the current unsaved draft');
  await editorAction('显示源文件');
  assert.ok(await evaluate('monaco.editor.getModels()[0].getValue().includes(\'width="144"\')'));
  const closeActiveFile = () => evaluate('document.querySelector("[data-view=editor] .tab[data-active=true] .tab-close").click()');
  await closeActiveFile();
  await until(() => evaluate('Boolean(document.querySelector(".editor-close-dialog[open]"))'), 'SVG draft prompts before closing');
  await evaluate('document.querySelector(".editor-close-dialog [aria-label=放弃]").click()');
  await until(() => evaluate(`${article}?.parentElement.scrollTop > 0`), 'the Markdown tab restores preview and scroll position');
  await closeActiveFile();
  await until(() => dockId('editor-empty'), 'the editor returns to its empty state');
  await rail('editor');
  assert.equal(await dockId('editor-empty'), undefined);
  await openFileTree();
  assert.equal(await evaluate(fileScope + '.value'), workspace.id);
  await evaluate('document.querySelector("#activity [data-rail-view=search]").click()');
  assert.equal(await evaluate(searchScope + '.value'), otherWorkspace.id);
  await evaluate('document.querySelector("#activity [data-rail-view=search]").click()');
  await openFileTree();
  await moveWindow('search', 8);
  assert.equal(await dockId('search'), '8');
  assert.equal(await dockId('files'), leftDock);
  await moveWindow('search', leftDock);
  assert.equal(await dockId('search'), leftDock);
  assert.equal(await dockId('files'), undefined);
  await rail('files');
  assert.equal(await dockId('files'), leftDock);
  assert.equal(await dockId('search'), undefined);
  console.log('Graphical workspace search, direct replacement, editor jump, Markdown preview and dirty close verified');
  return { maximizeEditor, rendersInlineExtensions, themedFlowchart, checkMarkdownContrast };
}
