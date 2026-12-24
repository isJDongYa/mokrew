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
import { copyFileSync, readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { checkWindowHeaders } from '../check-window-headers.mjs';

export async function checkConversation(web, project, navigation, markdown, fixtures, replies) {
  const { dockId, rail, until, evaluate, scrollbarPaint, shot, resize, call, management, setting, backManagement,
    closeManagement, pathPicker, pickerRow, pickerAccept } = web;
  const { runtime, host, first, nested, home, workspace, otherWorkspace } = project;
  const { openChat, selectorFor, centerDock, mockClipboard, secondaryGroup, openHome, primaryGroup, treeRow,
    defaultGroup, choose, chatLabel } = navigation;
  const { rendersInlineExtensions, themedFlowchart, checkMarkdownContrast } = markdown;
  const { page, fixture, previewCode, specimens, hitPrefix, queuedFixture, retryText,
    liveReasoning, lastReasoning, liveReply, homeInput, homeTitle } = fixtures;
  await openChat();
  if (!(await dockId('terminal'))) await rail('terminal');
  await until(() => evaluate('document.querySelector(".terminal-pane .xterm-rows")?.textContent.includes("pty-ok")'), 'terminal output in the Web workbench');
  await until(() => evaluate(`(() => {
    const viewport = document.querySelector('.terminal-body .xterm-viewport');
    return viewport.scrollHeight > viewport.clientHeight && viewport.offsetWidth - viewport.clientWidth === 10;
  })()`), 'terminal scrollback uses the shared width and stays scrollable');
  assert.equal((await scrollbarPaint('.terminal-body .xterm-viewport')).clip, 'padding-box');
  const terminalDock = await dockId('terminal');
  await checkWindowHeaders(evaluate);
  await shot('terminal-narrow-light');
  await evaluate('document.querySelector(\'#activity button[aria-label="Session tree"]\').click()');
  await runtime.dispatch('browser.click', { ...page, selector: '#field' });
  await runtime.dispatch('browser.type', { ...page, text: 'external-browser' });
  await runtime.dispatch('browser.click', { ...page, selector: '#check' });
  assert.match((await runtime.dispatch('browser.read', page)).text, /external-browser fixture\.ts/);
  await runtime.dispatch('browser.click', { ...page, selector: '#field' });
  await runtime.dispatch('provider.set', { id: 'surface-fixture', url: fixture + '/v1', protocol: 'openai-chat' });
  const modelContextWindow = 65_536;
  runtime.store.write(state => {
    state.providers.find(item => item.id === 'surface-fixture').manualModels = [
      { id: 'surface-model', label: 'Workspace Review · Full Context', contextWindow: modelContextWindow,
        thinking: { reasoning: true, adjustable: true, levels: ['low', 'medium', 'high'] } },
      { id: 'quick-model', label: 'Quick model', thinking: { reasoning: false } },
    ];
  });
  await runtime.dispatch('model.use', { modelId: 'surface-model' });
  await runtime.dispatch('session.permissionMode', { id: first.id, mode: 'full' });
  const initial = await runtime.dispatch('message.send', { text: 'Make a visible change', session: first.id });
  const chatRow = selectorFor('session', initial.sessionId);
  await resize(1280, 900);
  await call('Page.navigate', { url: host.address.url });
  await until(() => evaluate(`Boolean(${chatRow})`), 'the workspace tree receives the active conversation');
  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=Settings]');
  await setting('Model providers');
  const contextChoice = 'document.querySelector(\'select[aria-label="Context window limit"]\')';
  assert.deepEqual(await evaluate(`[...${contextChoice}.options].map(option => option.textContent)`),
    ['256K', '512K', '768K', '1M', 'Model default']);
  assert.equal(await evaluate(`${contextChoice}.value`), '512K');
  const selectContext = value => evaluate(`(() => {
    const select = ${contextChoice};
    select.value = ${JSON.stringify(value)};
    select.dispatchEvent(new Event('change', { bubbles: true }));
  })()`);
  await selectContext('1M');
  await until(async () => await runtime.dispatch('settings.get', { key: 'contextWindowLimit' }) === '1M'
    && await evaluate(`!${contextChoice}.disabled`), 'Web saves the context window in the runtime');
  await runtime.dispatch('settings.set', { values: { contextWindowLimit: 'model-default' } });
  await until(() => evaluate(`${contextChoice}.value === 'model-default'`), 'Web receives the model-default setting');
  await selectContext('512K');
  await until(async () => await runtime.dispatch('settings.get', { key: 'contextWindowLimit' }) === '512K'
    && await evaluate(`!${contextChoice}.disabled`), 'Web restores the default context cap');
  await until(() => evaluate('Boolean(document.querySelector("section[aria-label=Unconnected] [data-preset-id=deepseek]"))'),
    'provider catalog group has loaded');
  const azurePreset = 'section[aria-label=Unconnected] [data-preset-id=azure]';
  await evaluate('document.querySelector(' + JSON.stringify(azurePreset) + ').scrollIntoView({block:"center"})');
  await management(azurePreset);
  await until(() => evaluate('Boolean(document.querySelector(".provider-form:modal form"))'), 'open the preset connection dialog');
  await evaluate(`(() => {
    const form = document.querySelector('.provider-form form');
    form.querySelector('input[type=url]').value = ${JSON.stringify(fixture + '/v1')};
    form.querySelector('input[type=text]').value = 'team-model';
    form.requestSubmit();
  })()`);
  const secondProvider = () => runtime.snapshot().providers.find(item => item.presetId === 'azure');
  await until(async () => secondProvider() && await evaluate('Boolean(document.querySelector(".management-provider"))'),
    'connect a built-in provider from the unconnected group');
  assert.equal(secondProvider().hasKey, false);
  await backManagement();
  assert.equal(await evaluate('Boolean(document.querySelector("section[aria-label=Unconnected] [data-preset-id=azure]"))'), false);
  const azureChoice = '.provider-connection-row:has(button[aria-label="Azure OpenAI"]) .provider-use';
  await management(azureChoice);
  await until(async () => runtime.snapshot().activeProviderId === secondProvider().id
    && await evaluate('Boolean(document.querySelector(' + JSON.stringify(azureChoice + '[aria-pressed=true]') + '))'),
    'select another connected provider');
  await until(() => evaluate('[...document.querySelectorAll(".composer-model-name")].some(item => item.textContent === "team-model")'),
    'the input model follows the provider selected in settings');
  await management('.provider-connection-row:has(button[aria-label=surface-fixture]) .provider-use');
  await until(() => runtime.snapshot().activeProviderId === 'surface-fixture', 'restore the first connected provider');
  await evaluate(`(() => {
    const filter = document.querySelector('.management-controls input[type=search]');
    filter.value = 'surface-fixture';
    filter.dispatchEvent(new Event('input'));
  })()`);
  await management('.management-list-link[aria-label=surface-fixture]');
  assert.ok(await evaluate('document.querySelector(".management-provider .management-list").textContent.includes("Workspace Review")'));
  await management('.management-provider button[aria-label="Test connection"]');
  await until(() => evaluate('document.querySelector(".provider-feedback")?.textContent === "Connection succeeded · surface-model"'
    + ' && !document.querySelector(".management-provider button[aria-label=\\"Test connection\\"]").disabled'), 'provider detail performs a connection test');
  await shot('management-provider');
  await backManagement();
  assert.ok(await evaluate('document.querySelector(".management-controls input").value === "surface-fixture"'
    + ' && document.activeElement.getAttribute("aria-label") === "surface-fixture"'));
  await closeManagement();
  await evaluate(`${chatRow}.querySelector('.tree-label').click()`);
  assert.equal(await dockId('session'), centerDock);
  assert.equal(await dockId('terminal'), terminalDock);
  await until(() => evaluate('Boolean(document.querySelector(".terminal-pane .xterm"))'), 'terminal mounts alongside an editor after reload');
  assert.equal(await dockId('browser'), undefined);
  await openChat(nested.id);
  assert.equal(await evaluate('document.querySelectorAll(".terminal-tab").length'), 0);
  await checkWindowHeaders(evaluate);
  await openChat();
  const activityButton = `document.querySelector('.turn:last-child .activity-toggle')`;
  const openActivity = async () => {
    await until(() => evaluate(`Boolean(${activityButton})`), 'one activity control');
    await evaluate(`if (${activityButton}.getAttribute('aria-expanded') === 'false') ${activityButton}.click()`);
  };
  await until(() => evaluate(`${activityButton}?.textContent.includes('10 actions') && !document.querySelector('.toolrow')`),
    'all ten calls share one collapsed entry');
  await openActivity();
  const commandCard = `document.querySelector('.terminal-execution[data-call="surface-call-0"]')`;
  await until(() => evaluate(`Boolean(${commandCard}?.dataset.state === 'running')`), 'full mode runs the command directly');
  assert.ok(await evaluate('!document.querySelector(".review-actions")'));
  assert.equal(await evaluate(`${commandCard}.querySelector('.tool-body').hidden`), true);
  assert.equal(await evaluate('document.querySelector(".turn-actions") === null'), true);
  assert.ok(await evaluate(`(() => {
    const list = document.querySelector('.tool-event-list');
    const create = list.querySelector('[data-call="surface-call-1"]');
    const read = list.querySelector('[data-call="surface-call-3"]');
    const paper = getComputedStyle(read);
    return !list.querySelector('.tool-history-toggle')
      && list.querySelectorAll(':scope > .toolrow:not([hidden])').length === 10
      && !list.closest('.turn').querySelector('.assistant-author')
      && create.querySelector('.tool-name').textContent === 'Create file'
      && read.querySelector('.tool-name').textContent === 'Read file'
      && getComputedStyle(create.querySelector('.tool-operation-icon')).color !== getComputedStyle(read.querySelector('.tool-operation-icon')).color
      && paper.backgroundColor === 'rgba(0, 0, 0, 0)' && paper.borderRadius === '0px'
      && paper.borderInlineStartWidth === '0px' && paper.borderBlockStartWidth === '0px'
      && [...list.querySelectorAll('.tool-body')].every(body => body.hidden);
  })()`), 'running and pending actions appear in order with no group heading or card');
  const runningTurn = (await runtime.dispatch('session.show', { id: initial.sessionId })).turns.at(-1);
  const inputBudget = runningTurn.inputBudget;
  assert.ok(Number.isInteger(inputBudget) && inputBudget > 0 && inputBudget < modelContextWindow);
  const contextPercent = await evaluate(`parseFloat(document.querySelector('.context-ring').style.getPropertyValue('--context-fill'))`);
  assert.equal(contextPercent, 100 * (runningTurn.estimate / inputBudget));
  const singleAction = action => evaluate(`(() => {
    const buttons = document.querySelectorAll('.composer-commands button');
    const [long, context, primary] = buttons;
    if (buttons.length !== 3 || !long.matches('.composer-long')
      || !context.matches('.context-button') || !primary.matches('.composer-primary')) return false;
    const expand = long.getBoundingClientRect();
    const ring = context.getBoundingClientRect();
    const send = primary.getBoundingClientRect();
    return !primary.textContent && primary.dataset.action === ${JSON.stringify(action)}
      && expand.width > 0 && expand.right <= ring.left && ring.left - expand.right <= 8
      && ring.width > 0 && send.width > 0 && ring.right <= send.left && send.left - ring.right <= 8
      && Math.abs(ring.top + ring.height / 2 - send.top - send.height / 2) < 1;
  })()`);
  assert.ok(await singleAction('stop'), 'context usage sits immediately to the left of the primary button');
  assert.ok(await evaluate(`(() => {
    const stop = document.querySelector('.composer-primary');
    const disc = getComputedStyle(stop, '::before');
    const glyph = getComputedStyle(stop.querySelector('.icon'));
    return disc.width === disc.height && parseFloat(disc.width) >= 30 && disc.borderRadius === '50%'
      && glyph.width === glyph.height && parseFloat(glyph.width) >= 12;
  })()`), 'the stop action has a circular face and a square glyph');
  assert.ok(await evaluate(`(() => {
    const box = document.querySelector('.composer');
    const editor = box.querySelector('textarea');
    const ring = box.querySelector('.context-ring').getBoundingClientRect();
    const readout = box.querySelector('.context-ring > span').getBoundingClientRect();
    return box.dataset.phase === 'running' && Math.abs(editor.clientHeight - 2 * parseFloat(getComputedStyle(editor).lineHeight)) < 2
      && Math.abs(ring.left + ring.right - readout.left - readout.right) < 0.1
      && readout.left > ring.left && readout.right < ring.right;
  })()`), 'the composer and centered context indicator remain readable during execution');
  await evaluate(`document.querySelector('.context-button').click()`);
  const values = await evaluate(`Array.from(document.querySelectorAll('.context-popover dd'), item => item.textContent)`);
  assert.deepEqual(values, [runningTurn.estimate.toLocaleString('en-US'), inputBudget.toLocaleString('en-US'), '125', '150']);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  await shot('conversation-light');
  const lightScrollbar = await scrollbarPaint('.timeline');
  assert.deepEqual([lightScrollbar.size, lightScrollbar.inset, lightScrollbar.clip], [['10px', '10px'], '3px', 'padding-box']);
  assert.ok(await evaluate(`(() => {
    const messages = document.querySelector('.messages').getBoundingClientRect();
    const composer = document.querySelector('.composer').getBoundingClientRect();
    const reply = document.querySelector('.messages .response');
    const reading = reply.getBoundingClientRect();
    return messages.width <= 1000 && Math.abs((messages.left + messages.right) - (composer.left + composer.right)) < 2
      && Math.abs(reading.left - messages.left) < 1 && Math.abs(reading.right - messages.right) < 1
      && getComputedStyle(reply).fontSize === '16px'
      && getComputedStyle(reply).backgroundColor === 'rgba(0, 0, 0, 0)'
      && getComputedStyle(reply).paddingInlineStart === '0px'
      && getComputedStyle(document.querySelector('.messages .user-bubble')).fontSize === '15px'
      && Boolean(reply.querySelector('table'));
  })()`), 'Markdown spans the conversation column');
  const reply = `document.querySelector('.messages .chat-markdown-body.response')`;
  assert.deepEqual(await evaluate(`[...${reply}.querySelectorAll('.markdown-renderer > .markdown-heading')].map(heading => [
    heading.tagName, getComputedStyle(heading).fontSize, getComputedStyle(heading, '::before').content !== 'none',
  ])`), [
    ['H3', '17px', false], ['H2', '18px', true], ['H3', '17px', false], ['H4', '16px', false],
  ], 'reply headings keep their size at the start and only level two has a marker');
  assert.ok(await rendersInlineExtensions(reply), 'the Agent reply renders HTML, superscripts, and subscripts');
  await until(() => evaluate(`(() => {
    const diagram = ${reply}?.querySelector('.markdown-diagram');
    return diagram?.naturalWidth > 0 && getComputedStyle(diagram.closest('.markdown-mermaid')).backgroundColor === 'rgb(236, 238, 242)';
  })()`), 'chat renders Mermaid in the light theme');
  assert.ok(await themedFlowchart(reply), 'the light diagram uses dark labels');
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${reply};
    const keyword = paper.querySelector('.language-ts .token.keyword');
    return [getComputedStyle(paper).fontFamily.split(',')[0], getComputedStyle(paper.firstElementChild).display,
      getComputedStyle(keyword).color, paper.querySelector('p code').textContent,
      paper.querySelectorAll('.katex').length, paper.querySelectorAll('.markdown-table table').length,
      paper.querySelectorAll('input[type=checkbox]:checked:disabled').length, paper.querySelectorAll('blockquote').length];
  })()`), ['"Sarasa UI SC"', 'flow-root', 'rgb(113, 67, 21)', '$price$', 1, 1, 1, 1]);
  await checkMarkdownContrast(reply);
  assert.deepEqual(await evaluate(`[...${reply}.querySelectorAll('.markdown-code-copy')].map(control => [
    control.textContent, control.getAttribute('aria-label'), Boolean(control.querySelector('.icon')),
  ])`), [['', 'Copy', true], ['', 'Copy', true]], 'code and Mermaid blocks use icon-only copy buttons');
  await mockClipboard();
  await evaluate(`${reply}.querySelector('.markdown-code-block .markdown-code-copy').click()`);
  assert.equal(await evaluate('navigator.clipboard.readText()'), previewCode);
  await evaluate(`${reply}.querySelector('.markdown-outline li:last-child a').click()`);
  assert.ok(await evaluate(`${reply}.contains(document.activeElement) && document.activeElement.id.endsWith('-next-step')`));
  await resize(440, 695);
  await until(() => evaluate('document.querySelectorAll(".dock").length === 1 && innerWidth === 440'), 'light narrow conversation');
  assert.ok(await evaluate(`(() => {
    const paper = ${reply};
    const messages = paper.closest('.messages');
    return Math.abs(paper.getBoundingClientRect().width - messages.getBoundingClientRect().width) < 1
      && paper.scrollWidth <= paper.clientWidth;
  })()`), 'Markdown also fits the narrow conversation column');
  await shot('conversation-narrow-light');
  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=Settings]');
  await setting('General');
  await evaluate('document.querySelector("button[aria-label=Dark]").click()');
  await management('.management-footer .primary-button');
  await shot('settings-narrow-dark');
  await closeManagement();
  await resize(1280, 900);
  await until(() => evaluate(`innerWidth === 1280 && Boolean(${chatRow})`), 'session tree restored after widening');
  await evaluate(`${chatRow}.querySelector('.tree-label').click()`);
  await until(() => evaluate(`document.documentElement.dataset.theme === 'dark' && ${commandCard}?.dataset.state === 'running'`), 'dark conversation and live execution');
  await until(() => themedFlowchart(reply), 'the diagram labels and output follow the switch to dark mode');
  await checkMarkdownContrast(reply);
  const darkScrollbar = await scrollbarPaint('.timeline');
  assert.deepEqual(darkScrollbar.size, lightScrollbar.size);
  assert.notEqual(darkScrollbar.color, lightScrollbar.color);
  await shot('conversation-dark');

  await resize(440, 695);
  await until(() => evaluate('document.querySelectorAll(".dock").length === 1 && Boolean(document.querySelector(".composer textarea"))'), 'compact conversation');
  const fillComposer = text => evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    editor.value = ${JSON.stringify(text)};
    editor.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await evaluate(`window.composerAction = document.querySelector('.composer-primary');
    window.composerActionBounds = window.composerAction.getBoundingClientRect()`);
  assert.ok(await singleAction('stop'));
  assert.equal(await evaluate(`window.composerAction.getAttribute('aria-label')`), 'Stop');
  await evaluate(`document.querySelector('.composer textarea').focus()`);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', windowsVirtualKeyCode: 13 });
  assert.ok((await runtime.dispatch('session.show', { id: initial.sessionId })).activeTurnId);
  await fillComposer('Keep the tool output in the same turn.');
  assert.ok(await evaluate(`(() => {
    const composer = document.querySelector('.composer');
    const send = composer.querySelector('.composer-primary');
    const rect = send.getBoundingClientRect();
    const hit = document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2);
    return send === window.composerAction && rect.x === window.composerActionBounds.x && rect.y === window.composerActionBounds.y
      && rect.width === window.composerActionBounds.width && !send.querySelector('.composer-picker').contains(hit)
      && send.getAttribute('aria-label') === 'Queue' && !send.disabled && send.contains(hit) && rect.right <= composer.getBoundingClientRect().right
      && rect.right >= composer.getBoundingClientRect().right - 12;
  })()`), 'the send control stays clickable at the right edge');
  const modelButton = '.composer-model:not(.composer-permission, .configure-model, .composer-thinking)';
  const modelLabel = `document.querySelector(${JSON.stringify(modelButton + ' .composer-model-name')}).textContent`;
  const showModels = () => evaluate(`document.querySelector(${JSON.stringify(modelButton)}).click()`);
  const menuAction = label => '[role="menuitem"][aria-label=' + JSON.stringify(label) + ']';
  const chooseModel = async label => {
    const matches = `Array.from(document.querySelectorAll('[role=menuitem]')).find(item => {
      const name = item.getAttribute('aria-label');
      return name === ${JSON.stringify(label)} || name?.startsWith(${JSON.stringify(label + ' · ')});
    })`;
    await until(() => evaluate(`Boolean(${matches})`), 'model menu shows ' + label);
    await evaluate(`(${matches}).click()`);
  };
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.textContent)`),
    ['default', 'low', 'medium', 'high']);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('high'))}).click()`);
  await until(async () => (await runtime.dispatch('session.show', { id: initial.sessionId })).model?.thinking?.level === 'high'
    && await evaluate(`document.querySelector('.composer-thinking').textContent.includes('high')`),
    'thinking effort set through its own menu');
  await showModels();
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.getAttribute('aria-label'))`),
    ['Workspace Review · Full Context', 'Quick model']);
  await chooseModel('Quick model');
  await until(() => evaluate(`${modelLabel}.startsWith('Quick model')`), 'alternate model selected');
  assert.ok(await evaluate(`(() => { const button = document.querySelector('.composer-thinking');
    return !button.hidden && button.disabled && button.textContent === 'default'; })()`));
  await showModels();
  await chooseModel('Workspace Review · Full Context');
  await until(() => evaluate(`${modelLabel}.includes('Workspace Review')`), 'original model selected');
  await shot('conversation-narrow');
  const clickControl = async selector => {
    const point = await evaluate(`(() => {
      const rect = document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect();
      return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', button: 'left', buttons: 1, clickCount: 1, ...point });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', button: 'left', clickCount: 1, ...point });
  };
  assert.ok(await singleAction('queue'));
  const contextPoint = await evaluate(`(() => {
    const rect = document.querySelector('.context-button').getBoundingClientRect();
    return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
  })()`);
  const contextRows = role => evaluate(`(() => {
    const panel = document.querySelector('.context-popover[role="${role}"]');
    if (!panel) return false;
    const rows = [...panel.querySelectorAll('dt')];
    const bounds = panel.getBoundingClientRect();
    return panel.querySelector('strong')?.textContent === document.querySelector('.context-ring').textContent
      && bounds.left >= 0 && bounds.right <= innerWidth && rows.length >= 2
      && rows.every((row, i) => row.offsetTop === row.nextElementSibling.offsetTop
        && (!i || row.offsetTop > rows[i - 1].offsetTop));
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...contextPoint });
  await until(() => contextRows('tooltip'), 'hover shows separate labeled rows beside the context ring');
  await shot('composer-context-hover');
  await clickControl('.context-button');
  await until(() => contextRows('dialog'), 'click opens the same rows in a narrow composer');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  assert.ok(await singleAction('queue'));
  await clickControl('.composer-primary .composer-picker');
  await until(() => evaluate(`document.querySelector('[role=menuitemradio][aria-label=Queue]')?.getAttribute('aria-checked') === 'true'`), 'queue selected by default');
  await shot('composer-turn-actions');
  await clickControl('[role=menuitemradio][aria-label="Add to turn"]');
  await until(() => singleAction('steer'), 'selecting a mode changes the same button');
  assert.ok(await evaluate(`document.activeElement === document.querySelector('.composer textarea')
    && document.activeElement.value === 'Keep the tool output in the same turn.'`));
  await shot('composer-add-to-turn');
  await fillComposer('  ');
  assert.ok(await singleAction('stop'));
  await fillComposer('Keep the tool output in the same turn.');
  assert.ok(await singleAction('queue'), 'a freshly typed draft does not inherit the previous mode');
  await clickControl('.composer-primary .composer-picker');
  await until(() => evaluate(`Boolean(document.querySelector('[role=menuitemradio][aria-label="Add to turn"]'))`), 'reopen turn actions');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'ArrowDown', windowsVirtualKeyCode: 40 });
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Enter', windowsVirtualKeyCode: 13 });
  await until(() => singleAction('steer'), 'keyboard selection changes mode without sending');
  await clickControl('.composer-primary');
  await until(async () => {
    const session = await runtime.dispatch('session.show', { id: initial.sessionId });
    return session.turns.at(-1).supplements.some(input => input.text === 'Keep the tool output in the same turn.')
      && await singleAction('stop');
  }, 'steering through the fixed composer action');
  await evaluate('document.querySelector(".composer-attach").click()');
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('[role=menuitem]')].map(item => item.textContent.trim())`),
    ['Reference files', 'Reference a folder', 'Use skill']);
  await evaluate(`[...document.querySelectorAll('[role=menuitem]')].find(item => /reference.*files|files.*reference/i.test(item.textContent)).click()`);
  await until(() => evaluate(`Boolean(${pathPicker}?.querySelector('.path-picker-row'))`), 'the picker lists files on the runtime');
  assert.equal(await evaluate(`Boolean(${pathPicker}.querySelector('.path-picker-device') || document.querySelector('.composer input[type=file]'))`), false);
  assert.equal(await evaluate(`${pathPicker}.querySelector('.path-picker-locations').getClientRects().length`), 0,
    'the narrow Web picker hides shortcuts');
  assert.deepEqual(await evaluate(`[...${pathPicker}.querySelector('.path-picker-header').children]
    .filter(item => item.getClientRects().length).map(item => item.tagName)`), ['H2', 'BUTTON']);
  await shot('attachment-picker-narrow');
  writeFileSync(join(home, 'fixture.png'), Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'));
  writeFileSync(join(home, 'composer-notes.txt'), 'Local text fixture.');
  const paths = specimens.map(([name]) => name).concat('fixture.png', 'composer-notes.txt');
  await evaluate(`(() => {
    const form = ${pathPicker}.querySelector('.path-picker-toolbar');
    form.querySelector('input').value = ${JSON.stringify(home)};
    form.requestSubmit();
  })()`);
  await until(() => evaluate(`Boolean(${pickerRow('composer-notes.txt')})`), 'the Web picker navigates on the runtime');
  for (const name of paths) {
    await evaluate(`${pickerRow(name)}.dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true }))`);
  }
  await evaluate(`${pickerAccept}.click()`);
  await until(() => evaluate(`document.querySelectorAll('.composer-attachment').length === 6`), 'six runtime file references');
  const fileDraft = () => runtime.dispatch('workbench.list').then(rows => rows.find(row => row.kind === 'composer' && row.sessionId === initial.sessionId));
  await until(async () => (await fileDraft())?.value.references.length === paths.length, 'runtime paths saved as composer references');
  assert.deepEqual((await fileDraft()).value.references.map(item => [item.kind, item.path]),
    paths.map(name => ['file', realpathSync(join(home, name))]));
  const resourceCount = runtime.store.read().resources.length;
  await evaluate(`(() => {
    const transfer = new DataTransfer();
    transfer.items.add(new File(['fixture'], 'fixture.png', { type: 'image/png' }));
    transfer.items.add(new File(['fixture'], 'notes.txt', { type: 'text/plain' }));
    const composer = document.querySelector('.composer');
    composer.dispatchEvent(new DragEvent('dragover', { dataTransfer: transfer, cancelable: true }));
    composer.dispatchEvent(new DragEvent('drop', { dataTransfer: transfer, cancelable: true }));
  })()`);
  assert.equal(await evaluate(`document.querySelectorAll('.composer-attachment').length`), 6, 'Web drops keep the current references');
  assert.equal(runtime.store.read().resources.length, resourceCount, 'a local device drop does not create runtime resources');
  assert.ok(await evaluate(`(() => {
    const tray = document.querySelector('.composer-tags');
    const editor = document.querySelector('.composer textarea');
    const items = [...tray.querySelectorAll('.composer-attachment')];
    const lines = new Set(items.filter(item => !item.hidden).map(item => item.offsetTop));
    return new Set(items.map(item => item.dataset.kind)).size === 6
      && new Set(items.map(item => getComputedStyle(item).backgroundColor)).size === 6
      && tray.getBoundingClientRect().bottom <= editor.getBoundingClientRect().top
      && lines.size <= 2 && (items.every(item => !item.hidden) || !tray.querySelector('.composer-overflow').hidden)
      && Math.abs(editor.clientHeight - 2 * parseFloat(getComputedStyle(editor).lineHeight)) < 2
      && items.every(item => item.querySelector('.attachment-extension').textContent.startsWith('.'));
  })()`), 'the colored labels wrap above the editor');
  await shot('composer-attachments-dark');
  await evaluate(`document.querySelectorAll('.composer-attachment > button:last-child').forEach(button => button.click())`);
  await fillComposer(Array.from({ length: 12 }, (_, index) => 'Draft line ' + index).join('\n'));
  assert.ok(await evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    return document.querySelector('.attachments').hidden && editor.clientHeight > 2 * parseFloat(getComputedStyle(editor).lineHeight)
      && editor.clientHeight <= 8 * parseFloat(getComputedStyle(editor).lineHeight) + 1 && editor.scrollHeight > editor.clientHeight;
  })()`), 'long drafts scroll in the compact composer');
  await evaluate(`document.querySelector('.composer textarea').setSelectionRange(5, 11); document.querySelector('.composer-long').click()`);
  assert.ok(await evaluate(`(() => {
    const editor = document.querySelector('.composer textarea');
    return editor.clientHeight > 300 && editor.selectionStart === 5 && editor.selectionEnd === 11
      && document.querySelector('.session').hasAttribute('data-longform');
  })()`), 'long form keeps the original draft and caret');
  assert.ok(await singleAction('queue'), 'long form keeps the context ring beside the send action');
  await shot('conversation-long-form');
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', windowsVirtualKeyCode: 27 });
  assert.ok(await evaluate(`!document.querySelector('.session').hasAttribute('data-longform') && document.querySelector('.composer textarea').value.startsWith('Draft line 0')`));
  await fillComposer('');
  console.log('Context budget, stateful composer and steering verified on Web in both themes and a narrow Dock');
  await evaluate(`${commandCard}.querySelector('.tool-name').click()`);
  await until(() => evaluate(`(() => {
    const card = ${commandCard};
    const output = card?.querySelector('.terminal-execution-stdout');
    return card?.dataset.state === 'running' && output?.textContent.includes('**raw terminal**')
      && !card.querySelector('.tool-body').hidden;
  })()`), 'expanding a running command reveals its live plain-text output');
  writeFileSync(join(home, '.release-fixture-command'), 'done');
  await runtime.sessions.waitRequest(initial.requestId, AbortSignal.timeout(7000), false);
  await until(() => evaluate(`document.querySelector('.turn:last-child .response:last-of-type')?.textContent.includes('Fixture complete')
    && !document.querySelector('.turn:last-child .assistant-author')`), 'the final model answer is shown without a speaker label');
  await until(() => evaluate(`(() => {
    const card = ${commandCard};
    const output = card?.querySelector('.terminal-execution-viewport');
    return card?.dataset.state === 'completed' && card.querySelector('.tool-state').textContent === 'Exit 0'
      && card.hasAttribute('data-expanded') && !card.hidden
      && output?.textContent.includes('line 18')
      && output.querySelector('.terminal-execution-stderr').textContent.trim() === 'diagnostic'
      && output.querySelector('strong') === null && !card.querySelector('.tool-body').hidden;
  })()`), 'the terminal keeps expansion and displays stdout, stderr and exit status');
  const eventList = `${commandCard}.closest('.tool-event-list')`;
  const visibleCalls = `[...${eventList}.querySelectorAll(':scope > .toolrow:not([hidden])')].map(row => row.dataset.call)`;
  assert.deepEqual(await evaluate(visibleCalls), Array.from({ length: 10 }, (_, i) => 'surface-call-' + i));
  assert.equal(await evaluate(`${activityButton}.getAttribute('aria-expanded')`), 'true');
  await evaluate(`${activityButton}.click()`);
  assert.ok(await evaluate(`!${commandCard} && !document.querySelector('.assistant-thought')`));
  await openActivity();
  assert.ok(await evaluate(`${commandCard}.querySelector('.tool-body').hidden`), 'opening history does not load detail bodies');
  const readTool = `document.querySelector('.toolrow[data-call="surface-call-3"]')`;
  await until(() => evaluate(`${readTool}?.querySelector('.tool-file-link')?.title.endsWith('/reading-preview.md')`), 'file read links to the resolved editor file');
  assert.ok(await evaluate(`(() => {
    const file = ${readTool}.querySelector('.tool-file-link');
    return file.clientWidth >= file.scrollWidth;
  })()`), 'the filename remains visible when its directory is abbreviated');
  await evaluate(`${readTool}.querySelector('.tool-disclosure .icon').click()`);
  assert.deepEqual(await evaluate(`(() => {
    const paper = ${readTool}.querySelector('.tool-body .chat-markdown-body');
    return [getComputedStyle(paper.querySelector('.markdown-renderer')).display,
      paper.querySelector('.markdown-table table').textContent.includes('Document'),
      getComputedStyle(paper.querySelector('.markdown-table')).borderInlineStartWidth];
  })()`), ['flow-root', true, '1px']);
  assert.ok(await rendersInlineExtensions(`${readTool}.querySelector('.tool-body .chat-markdown-body')`),
    'tool details render HTML, superscripts, and subscripts');
  await evaluate(`${readTool}.querySelector('.tool-operation-icon').click()`);
  assert.equal(await evaluate(`${readTool}.querySelector('.tool-body').hidden`), true);
  await evaluate(`${readTool}.querySelector('.tool-summary').click()`);
  assert.equal(await evaluate(`${readTool}.querySelector('.tool-disclosure').getAttribute('aria-pressed')`), 'true');
  await shot('conversation-execution');
  const footer = 'document.querySelector(".turn:last-child .turn-actions")';
  await until(() => evaluate(`${footer}?.querySelectorAll('button').length === 2`), 'one copy row follows the whole answer');
  const finished = (await runtime.dispatch('session.show', { id: initial.sessionId })).turns.at(-1);
  const time = await evaluate(`(() => {
    const nodes = ${footer}.closest('.turn').querySelectorAll('time.turn-ended-at');
    const node = nodes[0];
    return { count: nodes.length, iso: node?.dateTime, text: node?.textContent, title: node?.title,
      label: node?.getAttribute('aria-label'), visible: !!node?.getClientRects().length };
  })()`);
  assert.equal(time.count, 1);
  assert.equal(time.iso, new Date(finished.endedAt).toISOString());
  assert.ok(time.visible);
  assert.match(time.text, /\d\d:\d\d$/u);
  assert.match(time.title, /^Ended at .*\d\d:\d\d:\d\d$/u);
  assert.equal(time.label, time.title);
  assert.equal(await evaluate('document.querySelector(".response .message-actions")'), null);
  await evaluate(`${footer}.querySelector('[aria-label="Copy turn as plain text"]').click()`);
  const copiedText = await evaluate('navigator.clipboard.readText()');
  assert.ok(!copiedText.includes(time.text));
  assert.match(copiedText, /Review complete[\s\S]*Fixture complete/);
  assert.doesNotMatch(copiedText, /### Review complete|\x60{3}|Check the execution before composing the answer|raw terminal|Preview hit/);
  await evaluate(`${footer}.querySelector('[aria-label="Copy turn as Markdown"]').click()`);
  assert.match(await evaluate('navigator.clipboard.readText()'), /### Review complete[\s\S]*Fixture complete/);

  const callRow = index => `document.querySelector('.toolrow[data-call="surface-call-${index}"]')`;
  const matchingCall = (await runtime.dispatch('session.show', { id: initial.sessionId })).turns.at(-1)
    .steps.flatMap(step => step.tools ?? []).find(tool => tool.name === 'file_search');
  assert.ok(matchingCall.result.detailResource);
  await evaluate(`${callRow(3)}.querySelector('.tool-disclosure').click()`);
  await evaluate(`${callRow(4)}.querySelector('.tool-disclosure').click()`);
  const nextOutputPage = `${callRow(4)}.querySelector('.tool-load-state:not([hidden]) button[aria-label="Next page"]:not(:disabled)')`;
  await until(() => evaluate(`Boolean(${nextOutputPage})`), 'externalized search offers another page');
  await until(() => evaluate(`(() => {
    if (${callRow(4)}.querySelectorAll('.tool-result-list .search-hit').length === 160) return true;
    ${nextOutputPage}?.click();
    return false;
  })()`), 'externalized search restores its matching rows after reading the pages');
  assert.ok(await evaluate(`(() => {
    const body = ${callRow(4)}.querySelector('.tool-body');
    const hit = body.querySelector('.search-hit');
    const output = body.querySelector('.tool-result');
    const summary = ${callRow(4)}.querySelector('.tool-summary-label');
    return !body.querySelector('.tool-raw') && output.scrollHeight > output.clientHeight
      && body.scrollHeight === body.clientHeight && hit.querySelector('mark').textContent === 'Preview hit'
      && hit.querySelector('.search-excerpt').textContent.startsWith('09:15:07 POST /upload Preview hit')
      && hit.scrollWidth === hit.clientWidth
      && getComputedStyle(body).backgroundColor === 'rgba(0, 0, 0, 0)'
      && getComputedStyle(body).borderInlineStartWidth === '0px'
      && Math.abs(summary.getBoundingClientRect().left - output.getBoundingClientRect().left) < 1;
  })()`), 'unframed tool output aligns with the summary text');
  await evaluate(`${callRow(4)}.querySelector('.tool-body').scrollIntoView({block:'center'})`);
  await shot('conversation-search-tool');
  const resultViewport = `${callRow(4)}.querySelector('.tool-result')`;
  const grab = await evaluate(`(() => {
    const view = ${resultViewport};
    view.scrollTop = 0;
    const bounds = view.getBoundingClientRect();
    const gutter = view.offsetWidth - view.clientWidth;
    return { x: bounds.right - gutter / 2, y: bounds.top + 13, gutter };
  })()`);
  assert.equal(grab.gutter, 10);
  const point = { x: grab.x, y: grab.y };
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
  await shot('conversation-scrollbar-hover');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', button: 'left', buttons: 1, clickCount: 1, ...point });
  const end = { x: point.x, y: point.y + 50 };
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', button: 'left', buttons: 1, ...end });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', button: 'left', clickCount: 1, ...end });
  await until(() => evaluate(`${resultViewport}.scrollTop > 100`), 'the thin scrollbar thumb drags inside the tool output');
  await evaluate(`${resultViewport}.scrollTop = 0`);
  assert.equal(await evaluate(`Boolean(${callRow(4)}.querySelector('a[href*="resource"], .tool-raw, .tool-parameters'))`), false);
  await evaluate(`${callRow(5)}.querySelector('.tool-disclosure').click()`);
  assert.match(await evaluate(`${callRow(5)}.querySelector('.tool-item-link')?.textContent`), /matches\.txt/);
  await evaluate(`${callRow(6)}.querySelector('.tool-disclosure').click()`);
  assert.equal(await evaluate(`${callRow(6)}.querySelector('.tool-file-link').textContent`), 'Download fixture');
  assert.match(await evaluate(`${callRow(6)}.querySelector('.tool-output').textContent`), /Cookie installed/);
  await evaluate(`${callRow(7)}.querySelector('.tool-disclosure').click()`);
  assert.match(await evaluate(`${callRow(7)}.querySelector('.tool-result .tool-fields').textContent`), /sample1\.docx.*DOCX/u);
  assert.equal(await evaluate(`${callRow(8)}.querySelector('.tool-file-link').textContent`), 'Fixture child');
  assert.equal(await evaluate(`document.querySelectorAll('.toolrow[data-expanded]').length`), 1);
  await evaluate(`${callRow(4)}.querySelector('.tool-disclosure').click()`);
  await evaluate(`${callRow(4)}.querySelectorAll('.search-hit')[1].click()`);
  await until(() => evaluate(`document.querySelector(".editor-position")?.textContent === "Ln 2, Col ${hitPrefix.length + 1}"`),
    'an expanded conversation search result opens its file at the actual match');
  await openChat();
  await openActivity();
  await evaluate(`${callRow(9)}.querySelector('.tool-disclosure').click()`);
  assert.deepEqual(await evaluate(`(() => {
    const row = ${callRow(9)};
    return [row.dataset.operation, row.querySelector('.tool-name').textContent,
      ...[...row.querySelectorAll('.tool-change .tool-output')].map(change => change.textContent)];
  })()`), ['change', 'Modify file', 'Change this line.', 'Changed by the fixture.']);
  await evaluate(`${callRow(9)}.querySelector('.tool-file-link').click()`);
  await until(() => evaluate(`monaco.editor.getModels().some(model => model.getValue() === 'Changed by the fixture.\\n')`),
    'a modified file link opens the changed file in the editor');
  await openChat();
  console.log('Conversation uses shared Markdown, whole-turn copy, live terminal output, and typed tool details with file navigation');
  const edited = await runtime.dispatch('message.send', { session: initial.sessionId, mode: 'replace', text: 'Replace the opening message' });
  await runtime.sessions.waitRequest(edited.requestId, AbortSignal.timeout(7000), false);
  for (const file of ['run-effect.txt', 'notes-effect.txt']) assert.equal(readFileSync(join(home, file), 'utf8'), 'retained');
  await runtime.dispatch('browser.click', { ...page, selector: '#check' });
  assert.match((await runtime.dispatch('browser.read', page)).text, /retained/);
  assert.equal((await runtime.dispatch('session.show', { id: initial.sessionId })).turns.length, 1);
  console.log('Replacing a message retained its file, command and browser effects');

  const queued = await runtime.dispatch('message.send', { text: queuedFixture, workspace: workspace.id });
  const queuedSession = () => runtime.dispatch('session.show', { id: queued.sessionId });
  await until(async () => Boolean((await queuedSession()).activeTurnId),
    'the test turn is running while ordinary input can be queued');
  const activeQueuedTurn = (await queuedSession()).activeTurnId;
  await runtime.dispatch('session.stop', { id: queued.sessionId, turnId: runningTurn.id });
  assert.equal((await queuedSession()).activeTurnId, activeQueuedTurn);
  const queuedRow = selectorFor('session', queued.sessionId);
  await evaluate(`document.querySelector('#activity button[aria-label="Session tree"]').click()`);
  await until(() => evaluate(`Boolean(${queuedRow})`), 'queued fixture in the tree');
  await evaluate(`${queuedRow}.querySelector('.tree-label').click()`);
  await fillComposer('Send this once the active turn stops.');
  await evaluate(`document.querySelector('.composer-primary[data-action="queue"]').click()`);
  await until(async () => {
    const session = await runtime.dispatch('session.show', { id: queued.sessionId });
    return session.queue.some(input => input.text === 'Send this once the active turn stops.')
      && await singleAction('stop');
  }, 'regular input is queued through the primary button');
  await fillComposer('Keep this draft');
  await evaluate(`document.querySelector('.composer textarea').focus()`);
  await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'ArrowDown', windowsVirtualKeyCode: 40, modifiers: 1 });
  await until(() => evaluate(`Boolean(document.querySelector('[role=menuitem][aria-label="Stop turn and pause queue"]'))`), 'stop stays reachable with a draft');
  await clickControl('[role=menuitem][aria-label="Stop turn and pause queue"]');
  await until(async () => (await queuedSession()).queuePaused && await evaluate(`!!document.querySelector('.queue-count.paused')`), 'stop pauses pending messages');
  assert.equal((await queuedSession()).turns.length, 1);
  assert.equal(await evaluate(`document.querySelector('.composer textarea').value`), 'Keep this draft');
  await evaluate(`document.querySelector('.queue-toggle').click(); document.querySelector('.queue-edit').click()`);
  await until(() => evaluate(`document.querySelector('.composer textarea').value === 'Send this once the active turn stops.'`), 'edit the paused item');
  await fillComposer('Unsent local changes');
  const queuedItem = (await queuedSession()).queue[0];
  await runtime.dispatch('message.queue', {
    session: queued.sessionId, action: 'edit', text: 'Edited elsewhere',
    target: { requestId: queuedItem.requestId, kind: 'queued', version: queuedItem.pendingVersion ?? 0 },
  });
  await until(() => evaluate(`document.querySelector('.queue-keep').getBoundingClientRect().width > 0
    && document.querySelector('.composer-primary').disabled`), 'stale edit is recoverable and cannot overwrite another client');
  await evaluate(`document.querySelector('.queue-keep').click()`);
  assert.equal(await evaluate(`document.querySelector('.composer textarea').value`), 'Keep this draft\nUnsent local changes');
  await evaluate(`document.querySelector('.queue-toggle').click(); document.querySelector('.queue-edit').click()`);
  await until(() => evaluate(`document.querySelector('.composer textarea').value === 'Edited elsewhere'`), 'reload the latest queued text');
  await fillComposer('Send this once the active turn stops.');
  await evaluate(`document.querySelector('.composer-primary[data-action="saveQueue"]').click()`);
  await until(async () => (await queuedSession()).queue[0].text === 'Send this once the active turn stops.'
    && await evaluate(`document.querySelector('.composer textarea').value === 'Keep this draft\\nUnsent local changes'
      && document.querySelector('.queue-pause')?.disabled === false`), 'save restores the earlier draft and queue position');
  await evaluate(`document.querySelector('.queue-pause').click()`);
  await until(async () => {
    const session = await runtime.dispatch('session.show', { id: queued.sessionId });
    return session.turns[0].status === 'stopped' && session.turns[1]?.status === 'complete'
      && await evaluate(`document.querySelector('.composer-primary').dataset.action === 'send'`);
  }, 'resuming executes the queued turn once and returns to send');

  await fillComposer(retryText);
  await evaluate(`(() => {
    const fetchAction = window.fetch.bind(window);
    window.composerRequests = [];
    window.fetch = async (url, options) => {
      const message = url === '/api/action' && options?.body ? JSON.parse(options.body) : undefined;
      if (message?.action === 'message.receipt' && window.dropReceipt
        && message.args.requestId === window.composerRequests[0]) {
        window.dropReceipt = false;
        throw new TypeError('Fixture receipt lookup interrupted');
      }
      if (message?.action !== 'message.send' || message.args.text !== ${JSON.stringify(retryText)}) return fetchAction(url, options);
      window.composerRequests.push(message.args.requestId);
      const response = await fetchAction(url, options);
      if (window.composerRequests.length === 1) {
        await new Promise(resolve => { window.dropComposerResponse = resolve });
        window.dropReceipt = true;
        throw new TypeError('Fixture reply interrupted');
      }
      return response;
    };
    document.querySelector('.composer-primary').click();
  })()`);
  await until(() => evaluate(`Boolean(window.dropComposerResponse)`), 'submitted draft accepted at the server');
  assert.ok(await evaluate(`document.querySelector('.composer').dataset.phase === 'sending'
    && getComputedStyle(document.querySelector('.composer-edge'), '::after').animationName === 'composer-flash'
    && document.querySelector('.composer-primary').disabled`));
  await evaluate('window.dropComposerResponse()');
  await until(() => evaluate(`document.querySelector('.composer-primary').dataset.action === 'retry'`), 'retry appears in the primary slot');
  await resize(820, 695);
  await until(() => evaluate(`document.querySelectorAll('.dock').length > 1
    && document.querySelector('.composer-primary')?.dataset.action === 'retry'`), 'the retry stays available when the Dock is recreated');
  assert.equal(await evaluate(`document.querySelector('.composer textarea').value`), retryText);
  assert.ok(await evaluate(`document.querySelector('.composer-actions .composer-feedback:not([hidden])').textContent.includes('Draft kept')`));
  await shot('composer-retry');
  await evaluate(`document.querySelector('.composer-primary').click()`);
  await until(async () => Boolean(replies.continueComposerReply)
    && await evaluate(`document.querySelector('.composer').dataset.phase === 'running'
      && document.querySelector('.composer textarea').value === ''
      && document.querySelector('.composer-feedback').hidden`), 'the accepted retry clears its draft and notice');
  const requests = await evaluate('window.composerRequests');
  assert.equal(typeof requests[0], 'string');
  assert.deepEqual(requests, [requests[0], requests[0]]);
  const viewed = await runtime.dispatch('session.show', { id: queued.sessionId });
  assert.equal(viewed.turns.filter(turn => turn.input.text === retryText).length, 1);
  const retryTurn = viewed.turns.find(turn => turn.input.text === retryText);
  const activeThought = `document.querySelector('.turn[data-turn="${retryTurn.id}"] .turn-activity')`;
  await until(() => evaluate(`${activeThought}?.hasAttribute('data-live')
    && ${activeThought}.querySelector('.activity-toggle').getAttribute('aria-expanded') === 'false'
    && !${activeThought}.querySelector('.assistant-thought') && !${activeThought}.parentElement.querySelector('.response')`),
    'reasoning is collected behind one activity control');
  const toggleThought = () => evaluate(`${activeThought}.querySelector('.activity-toggle').click()`);
  await evaluate(`window.streamedThought = ${activeThought}`);
  await toggleThought();
  assert.equal(await evaluate(`${activeThought}.querySelector('.assistant-thought-viewport').textContent`), liveReasoning);
  await until(() => evaluate(`(() => {
    const view = window.streamedThought.querySelector('.assistant-thought-viewport');
    return !window.streamedThought.querySelector('.tool-event-list').hidden && view.clientHeight === 240
      && view.scrollTop > 0 && view.scrollHeight - view.scrollTop - view.clientHeight < 2;
  })()`), 'expanded reasoning follows the live tail');
  await evaluate(`new Promise(resolve => {
    const view = window.streamedThought.querySelector('.assistant-thought-viewport');
    view.addEventListener('scroll', () => resolve(true), { once: true });
    view.scrollTop = 0;
  })`);
  replies.continueComposerReply();
  await until(() => evaluate(`(() => {
    const panel = window.streamedThought;
    const viewport = panel.querySelector('.assistant-thought-viewport');
    return panel.isConnected && !panel.querySelector('.tool-event-list').hidden && viewport.clientHeight === 240
      && viewport.scrollTop === 0 && viewport.textContent === ${JSON.stringify(liveReasoning + lastReasoning)};
  })()`), 'streaming preserves the reading position when the user scrolls up');
  await toggleThought();
  assert.ok(await evaluate(`!window.streamedThought.querySelector('.assistant-thought')`));
  await toggleThought();
  assert.ok(await evaluate(`window.streamedThought.querySelector('.assistant-thought-viewport').textContent.endsWith('answer. 👩🏽‍💻')`));
  const borderAnimation = `getComputedStyle(document.querySelector('.composer-edge'), '::before').animationName`;
  assert.equal(await evaluate(borderAnimation), 'composer-sweep');
  await shot('composer-running');
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'reduce' }] });
  assert.equal(await evaluate(borderAnimation), 'none');
  assert.ok(await singleAction('stop'));
  await call('Emulation.setEmulatedMedia', { features: [] });
  await until(() => evaluate(`document.querySelector('.stream strong')?.textContent === 'Visible while streaming'
    && document.querySelector('.stream .token.keyword')?.textContent === 'const'`), 'a streamed reply uses the shared Markdown renderer');
  await evaluate('window.streamedReply = document.querySelector(".stream")');
  replies.finishComposerReply();
  await until(() => evaluate('!document.querySelector(".stream") && window.streamedReply.isConnected'), 'final reply retains its rendered Markdown');
  assert.ok(await evaluate(`window.streamedThought === ${activeThought} && !window.streamedThought.querySelector('.tool-event-list').hidden
    && !window.streamedThought.hasAttribute('data-live') && window.streamedThought.nextElementSibling === window.streamedReply`));
  const finalChat = await runtime.dispatch('session.show', { id: queued.sessionId });
  const finalStep = finalChat.turns.find(turn => turn.id === retryTurn.id).steps.at(-1);
  assert.equal(finalStep.text, liveReply);
  assert.equal(finalStep.reasoning, liveReasoning + lastReasoning);
  assert.ok(Number.isFinite(finalStep.reasoningDurationMs) && finalStep.reasoningDurationMs >= 0);
  assert.ok(await evaluate(`window.streamedThought.querySelector('.assistant-thought-label').textContent.startsWith('Thought for ')
    && getComputedStyle(window.streamedReply).backgroundColor === 'rgba(0, 0, 0, 0)'`));
  assert.equal(finalStep.continuation, undefined);
  await shot('conversation-reasoning');
  runtime.store.write(next => {
    const previous = next.sessions.find(session => session.id === queued.sessionId).turns.find(turn => turn.id === retryTurn.id).steps.at(-1);
    delete previous.reasoning;
    delete previous.reasoningDurationMs;
  });
  await openChat(first.id);
  await openChat(queued.sessionId);
  await until(() => evaluate(`${activeThought}?.querySelector('.tool-event-list').hidden
    && !${activeThought}.querySelector('.assistant-thought') && ${activeThought} !== window.streamedThought`),
    'reopened history defaults to one folded entry, including older stored continuations');
  await toggleThought();
  assert.equal(await evaluate(`${activeThought}.querySelector('.assistant-thought-viewport').textContent`), liveReasoning + lastReasoning);
  console.log('One activity control preserves the reading position and recovers stored reasoning');
  console.log('Composer attachments, model menu, status motion and idempotent retry verified');

  await resize(1280, 900);
  if (!(await dockId('sessions'))) await rail('sessions');
  const templateBody = 'Open with a concise plan.';
  await runtime.dispatch('template.save', { id: 'home-fixture', name: 'Home fixture', body: templateBody });
  await until(() => evaluate(`Boolean(${secondaryGroup})`), 'workspace group for a new chat');
  const beforeSend = new Set((await runtime.dispatch('session.list')).map(session => session.id));
  const draftContents = () => evaluate(`({
    text: document.querySelector('.composer textarea')?.value,
    attachments: [...document.querySelectorAll('.composer-attachment .attachment-name')].map(chip => chip.textContent),
  })`);
  await openHome(primaryGroup);
  await fillComposer('Primary workspace draft');
  await openChat();
  assert.notEqual((await draftContents()).text, 'Primary workspace draft');
  await evaluate(`${treeRow}.querySelector('.tree-more').click()`);
  assert.equal(await evaluate(`Boolean(document.querySelector('[role=menuitem][aria-label="New child chat"]'))`), false);
  await openHome(primaryGroup);
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), workspace.id);
  assert.equal((await draftContents()).text, 'Primary workspace draft');
  await fillComposer('Updated in the workspace home');
  await openHome(primaryGroup);
  assert.equal((await draftContents()).text, 'Updated in the workspace home');
  await openHome(secondaryGroup);
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), otherWorkspace.id);
  await evaluate('document.querySelector(".session-template-button").click()');
  await until(() => evaluate(`Boolean(document.querySelector('.template-picker:modal [data-template-id="home-fixture"]'))`),
    'chat home opens a modal template picker');
  await evaluate(`document.querySelector('[data-template-id="home-fixture"]').click()`);
  await fillComposer(homeInput);
  const homeAttachments = ['home-image.png', 'home-notes.txt'];
  const homePaths = homeAttachments.map(name => join(otherWorkspace.path, name));
  copyFileSync(join(home, 'fixture.png'), homePaths[0]);
  writeFileSync(homePaths[1], 'Notes for the home draft');
  await evaluate('document.querySelector(".composer-attach").click()');
  await evaluate(`document.querySelector('[role=menuitem][aria-label="Reference files"]').click()`);
  await until(() => evaluate(`Boolean(${pickerRow(homeAttachments[1])})`), 'home picker lists files from the selected workspace');
  for (const name of homeAttachments) {
    await evaluate(`${pickerRow(name)}.dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true }))`);
  }
  await evaluate(`${pickerAccept}.click()`);
  await until(async () => (await draftContents()).attachments.join() === homeAttachments.join(), 'home drafts include the image and text paths');
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('.composer-attachment')].map(chip => chip.dataset.hint)`),
    homePaths.map(path => realpathSync(path)));
  const homeDraft = { text: homeInput, attachments: homeAttachments };
  assert.equal((await runtime.dispatch('session.list')).length, beforeSend.size);
  await shot('chat-home-workspace');
  await evaluate(`(() => {
    const fetchAction = window.fetch.bind(window);
    window.fetch = (url, options) => {
      const message = url === '/api/action' && options?.body ? JSON.parse(options.body) : undefined;
      if (message?.action !== 'message.send' || message.args.text !== ${JSON.stringify(homeInput)}) return fetchAction(url, options);
      window.fetch = fetchAction;
      window.failedHomeRequest = message.args.requestId;
      window.homeReferencePayload = message.args.references;
      return Promise.reject(new TypeError('Fixture request interrupted'));
    };
    document.querySelector('.session-home .composer-primary').click();
  })()`);
  await until(() => evaluate('document.querySelector(".session-home .composer-primary").dataset.action === "retry"'), 'failed homepage send keeps its retry');
  const failedHomeRequest = await evaluate('window.failedHomeRequest');
  assert.deepEqual(await evaluate('window.homeReferencePayload'), homeAttachments.map((name, index) =>
    ({ kind: 'file', workspaceId: otherWorkspace.id, name, path: realpathSync(homePaths[index]) })));
  assert.equal((await runtime.dispatch('session.list')).length, beforeSend.size);
  await openHome(defaultGroup);
  assert.deepEqual(await draftContents(), { text: '', attachments: [] });
  await fillComposer('Default workspace draft');
  await choose('document.querySelector(".session-workspace-select")', otherWorkspace.id);
  assert.deepEqual(await draftContents(), homeDraft);
  await call('Page.reload', {});
  await until(() => evaluate('document.querySelector(".session-home .composer-primary")?.dataset.action === "retry"'), 'home draft still has its retry after reload');
  assert.deepEqual(await draftContents(), homeDraft);
  assert.equal(await evaluate('document.querySelector(".session-workspace-select").value'), otherWorkspace.id);
  await evaluate('document.querySelector(".session-home .composer-primary").click()');
  await until(() => evaluate(`${chatLabel} === ${JSON.stringify(homeTitle)} && !document.querySelector(".session-home")`),
    'sending creates the session and the independent summary updates its header');
  const createdHome = (await runtime.dispatch('session.list')).find(session => !beforeSend.has(session.id));
  assert.equal(createdHome.workspaceId, otherWorkspace.id);
  assert.equal(createdHome.systemPrompt, templateBody);
  await until(async () => (await runtime.dispatch('session.show', { id: createdHome.id })).turns.at(-1)?.status === 'complete',
    'the Agent finishes on the new chat');
  const sent = await runtime.dispatch('session.show', { id: createdHome.id });
  assert.equal(sent.turns[0].input.requestId, failedHomeRequest);
  assert.equal(sent.turns[0].input.text, homeInput);
  assert.deepEqual(sent.turns[0].input.references.map(ref => ref.path), homePaths.map(path => realpathSync(path)));
  assert.doesNotMatch(sent.turns[0].input.prompt, /Notes for the home draft/);
  assert.deepEqual(sent.resources, []);
  assert.deepEqual(await evaluate(`(() => {
    const row = document.querySelector('.user-row');
    const attachments = row.querySelector('.user-attachments');
    const bubble = row.querySelector('.user-bubble');
    const actions = row.querySelector('.user-actions');
    return [[...attachments.querySelectorAll('.conversation-attachment')].map(link => link.textContent),
      attachments.getBoundingClientRect().bottom <= bubble.getBoundingClientRect().top,
      bubble.getBoundingClientRect().bottom <= actions.getBoundingClientRect().top];
  })()`), [homeAttachments, true, true]);
  await shot('conversation-attachments');
  assert.equal((await runtime.dispatch('session.list')).length, beforeSend.size + 1);
  await openHome(secondaryGroup);
  assert.deepEqual(await draftContents(), { text: '', attachments: [] });
  await openHome(defaultGroup);
  assert.deepEqual(await draftContents(), { text: 'Default workspace draft', attachments: [] });
  console.log('Workspace homes keep separate text, image and file drafts across switching, failure and reload, and only send creates an Agent chat');
  return { modelLabel, menuAction, showModels, chooseModel, fillComposer, activityButton, openActivity };
}
