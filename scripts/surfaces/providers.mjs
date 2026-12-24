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

export async function checkProviders(web, project, openChat, composer, fixtures, replies) {
  const { management, setting, until, evaluate, shot, closeManagement, call } = web;
  const { runtime, first } = project;
  const { modelLabel, menuAction, showModels, chooseModel, fillComposer, activityButton, openActivity } = composer;
  const { fixture, rejectedModelInput, rejectedModelMessage, rejectedEffortInput, rejectedEffortMessage,
    groupedToolInput, missingFileInput, automaticRetryInput } = fixtures;

  await management('#activity [data-rail-view=account]');
  await management('.management-home button[aria-label=Settings]');
  await setting('Model providers');
  await management('.management-controls button[aria-label="Add custom provider"]');
  await until(() => evaluate('Boolean(document.querySelector(".provider-form:modal .provider-model-edit-row"))'), 'open custom model fields');
  await evaluate(`(() => {
    const form = document.querySelector('.provider-form form');
    form.querySelector('input[type=text]').value = 'Team model fixture';
    form.querySelector('select').value = 'openai-chat';
    form.querySelector('input[type=url]').value = ${JSON.stringify(fixture + '/v1')};
    const add = form.querySelector('button[aria-label="Add model"]');
    add.click();
    add.click();
    const rows = form.querySelectorAll('.provider-model-edit-row');
    for (const [index, id, levels] of [[0, 'team-review', ' careful, Deep-Review, '],
      [1, 'team-speed', 'quick,long'], [2, 'team-default', '']]) {
      rows[index].querySelector('input').value = id;
      rows[index].querySelector('input[name=levels]').value = levels;
    }
  })()`);
  await shot('provider-custom-models');
  await evaluate('document.querySelector(".provider-form form").requestSubmit()');
  const customProvider = () => runtime.snapshot().providers.find(provider => provider.name === 'Team model fixture');
  await until(async () => customProvider()?.manualModels.length === 3 && await evaluate('Boolean(document.querySelector(".management-provider"))'),
    'save the custom provider with three models');
  await management('.management-controls button[aria-label="Edit models"]');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('.provider-model-edit-row input[name=levels]'), field => field.value)`),
    ['careful, Deep-Review', 'quick, long', '']);
  await evaluate(`(() => {
    const form = document.querySelector('.provider-form form');
    form.querySelectorAll('.provider-model-edit-row input[name=levels]')[1].value = 'fast-lane, extended';
    form.requestSubmit();
  })()`);
  await until(async () => customProvider()?.manualModels[1]?.thinking.levels?.[0] === 'fast-lane'
    && await evaluate('!document.querySelector(".provider-form[open]")'), 'edit only the second model’s levels');
  await management('.provider-selection .provider-use');
  await until(() => runtime.snapshot().activeProviderId === customProvider().id, 'activate the custom provider');
  await closeManagement();
  await until(() => evaluate(`${modelLabel} === 'team-review' && document.querySelector('.composer-thinking').textContent === 'careful'`),
    'the first configured model and level appear in the composer');
  const showEffort = () => evaluate(`document.querySelector('.composer-thinking').click()`);
  const effortLabels = () => evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.textContent)`);
  await showEffort();
  assert.deepEqual(await effortLabels(), ['careful', 'Deep-Review']);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('Deep-Review'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'Deep-Review'`), 'choose an arbitrary custom level');
  await showModels();
  await chooseModel('team-speed');
  await until(() => evaluate(`${modelLabel} === 'team-speed' && document.querySelector('.composer-thinking').textContent === 'fast-lane'`),
    'switching models selects its first configured level');
  await showEffort();
  assert.deepEqual(await effortLabels(), ['fast-lane', 'extended']);
  await showModels();
  await chooseModel('team-default');
  await until(() => evaluate(`${modelLabel} === 'team-default' && document.querySelector('.composer-thinking').disabled
    && document.querySelector('.composer-thinking').textContent === 'default'`), 'a model without levels uses only default');
  console.log('Custom provider model IDs and levels can be created, edited, and selected independently');

  const outdated = await runtime.dispatch('provider.set', { presetId: 'deepseek', url: fixture + '/v1' });
  await runtime.dispatch('provider.use', { id: outdated.id });
  const errorChat = await runtime.dispatch('session.new', { name: 'Outdated model catalog' });
  await openChat(errorChat.id);
  await until(() => evaluate(`${modelLabel} === 'deepseek-flash'`), 'the built-in default model is shown');
  const sendFromComposer = async input => {
    await fillComposer(input);
    await evaluate('document.querySelector(".composer-primary").click()');
  };
  const diagnostic = turnId => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(
    (turnId ? '.turn[data-turn="' + turnId + '"] ' : '') + '.turn-actions .turn-diagnostic[data-level=error] .turn-diagnostic-text',
  )})).at(-1)?.textContent ?? ''`);
  await sendFromComposer(rejectedModelInput);
  await until(async () => (await diagnostic()).includes(rejectedModelMessage),
    'the conversation shows the model rejection from the HTTP response');
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('[role=menuitem]'), item => item.textContent)`),
    ['default', 'none', 'low', 'high', 'max']);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('max'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'max'`), 'the catalog effort is selected');
  await sendFromComposer(rejectedEffortInput);
  await until(async () => (await diagnostic()).includes(rejectedEffortMessage),
    'the conversation shows the thinking rejection from the streaming response');
  const failedChat = await runtime.dispatch('session.show', { id: errorChat.id });
  assert.doesNotMatch(JSON.stringify(failedChat), /has been removed|is unsupported/u);
  const failedTurnId = failedChat.turns.at(-1).id;
  assert.match(await diagnostic(failedChat.turns[0].id), new RegExp(rejectedModelMessage, 'u'));
  assert.match(await diagnostic(failedTurnId), new RegExp(rejectedEffortMessage, 'u'));
  const retryButton = 'button[aria-label="Resume generation"]';
  const inlineRetry = `.turn[data-turn="${failedTurnId}"] .turn-actions ${retryButton}.message-action`;
  const retry = `document.querySelector(${JSON.stringify(inlineRetry)})`;
  await call('Page.reload', {});
  await until(() => evaluate('Boolean(document.querySelector("#activity [data-rail-view=sessions]"))'), 'the reloaded workbench is ready');
  await openChat(errorChat.id);
  await until(() => evaluate(`Boolean(${retry}?.querySelector('.icon'))`), 'the failed turn keeps its inline retry after reload');
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(retryButton)}).length`), 1);
  assert.equal(await evaluate(`${retry}.textContent`), '');
  assert.equal(await evaluate(`${retry}.hasAttribute('data-hint')`), false);
  assert.equal(await diagnostic(failedTurnId), 'Turn failed', 'a reopened turn retains its outcome without the provider message');
  const turnTimes = () => evaluate(`[...document.querySelectorAll('.turn[data-turn="${failedTurnId}"] time.turn-ended-at')].map(node => node.dateTime)`);
  assert.deepEqual(await turnTimes(), [new Date(failedChat.turns.at(-1).endedAt).toISOString()]);
  assert.doesNotMatch(await evaluate('document.querySelector(".messages").innerText'), /has been removed|is unsupported/u);
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('max'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'max'`), 'the rejected effort is selected again');
  await evaluate(`${retry}.click()`);
  await until(async () => (await diagnostic(failedTurnId)).includes(rejectedEffortMessage), 'a failed retry shows its error in the original turn');
  assert.equal(await evaluate(`${retry}.nextElementSibling?.classList.contains('turn-diagnostics')`), true);
  await evaluate(`document.querySelector('.composer-thinking').click()`);
  await evaluate(`document.querySelector(${JSON.stringify(menuAction('default'))}).click()`);
  await until(() => evaluate(`document.querySelector('.composer-thinking').textContent === 'default'`), 'a valid reasoning level is selected');
  await evaluate(`${retry}.click()`);
  await until(async () => {
    const chat = await runtime.dispatch('session.show', { id: errorChat.id });
    return chat.turns.length === 2 && chat.turns.at(-1).id === failedTurnId && chat.turns.at(-1).status === 'complete';
  }, 'resuming succeeds in the same turn');
  await until(async () => !(await diagnostic(failedTurnId))
    && await evaluate(`!document.querySelector(${JSON.stringify(retryButton)})`),
  'the completed turn clears both the inline retry and its diagnostic');
  const retried = (await runtime.dispatch('session.show', { id: errorChat.id })).turns.at(-1);
  assert.deepEqual(await turnTimes(), [new Date(retried.endedAt).toISOString()]);
  assert.equal(replies.modelDirectoryLookups, 0);
  await sendFromComposer(groupedToolInput);
  await until(() => evaluate(`${activityButton}?.textContent.includes('3 actions')
    && document.querySelector('.turn:last-child .response')?.textContent === 'Fixture complete'`),
    'one compact entry spans multiple requests in a turn');
  await openActivity();
  assert.ok(await evaluate(`(() => {
    const turn = document.querySelector('.turn:last-child');
    const lists = turn.querySelectorAll('.tool-event-list');
    return lists.length === 1 && !lists[0].querySelector('[aria-expanded]')
      && [...lists[0].children].map(el => el.dataset.call ?? el.className).join('/') === 'group-1/group-2/assistant-thought/group-3';
  })()`), 'reasoning and actions remain in chronological order without subgroups');
  await sendFromComposer(missingFileInput);
  await until(async () => {
    const chat = await runtime.dispatch('session.show', { id: errorChat.id });
    const last = chat.turns.at(-1);
    return last.input.text === missingFileInput && last.status === 'complete';
  }, 'the file tool failure is saved in the completed turn');
  const fileTurn = (await runtime.dispatch('session.show', { id: errorChat.id })).turns.at(-1);
  const fileTool = fileTurn.steps[0].tools[0];
  assert.equal(fileTool.result.ok, false);
  await openChat(first.id);
  await openChat(errorChat.id);
  const failedTool = `.turn[data-turn="${fileTurn.id}"] .toolrow[data-call="${fileTool.id}"][data-state="failed"]`;
  await until(() => evaluate(`${activityButton}?.closest('.turn-activity').hasAttribute('data-issues')`),
    'the folded summary calls attention to unsuccessful actions');
  await openActivity();
  assert.ok(await evaluate(`Boolean(document.querySelector(${JSON.stringify(failedTool)}))`));
  await evaluate(`document.querySelector(${JSON.stringify(failedTool + ' .tool-disclosure')}).click()`);
  assert.ok(await evaluate(`Boolean(document.querySelector(${JSON.stringify(failedTool + ' .tool-error')})?.textContent.trim())`));
  assert.equal(await diagnostic(fileTurn.id), '', 'the failed tool does not mark the completed turn as failed');
  await sendFromComposer(automaticRetryInput);
  const automaticRetryNotice = '.messages .turn:last-child .turn-actions .turn-diagnostic[data-level=info]';
  await until(() => Boolean(replies.finishAutomaticRetry) && evaluate(`Boolean(document.querySelector(${JSON.stringify(automaticRetryNotice)}))`),
    'automatic retry shows its progress in the running turn');
  replies.finishAutomaticRetry();
  await until(() => evaluate(`!document.querySelector(${JSON.stringify(automaticRetryNotice)})`), 'automatic retry clears its progress on recovery');
  assert.equal(replies.automaticRetryAttempts, 2);
  console.log('Local provider catalog, live model errors, a clean transcript on reopen, and same-turn recovery verified');
  return outdated;
}
