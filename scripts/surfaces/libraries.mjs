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
import { dirname, join } from 'node:path';

export async function checkLibraries(web, runtime, browserSkill) {
  const { dockId, rail, until, evaluate, shot } = web;

  if (!(await dockId('skills'))) await rail('skills');
  const skillDisclosure = '[...document.querySelectorAll(".skill-entry")].find(item => item.querySelector(".skill-entry-name")?.textContent === "Web reference fixture")?.querySelector(".skill-entry-disclosure")';
  await until(() => evaluate(`Boolean(${skillDisclosure})`), 'the skills library opens');
  await evaluate(`if (${skillDisclosure}.getAttribute('aria-expanded') === 'false') ${skillDisclosure}.click()`);
  for (let cycle = 0; cycle < 3; cycle++) {
    const skillFile = join(browserSkill, 'outside-edit.md');
    writeFileSync(skillFile, 'Added outside Mokrew');
    await until(() => evaluate('Boolean(document.querySelector("[data-skill-file=\\\"outside-edit.md\\\"]"))'),
      'external skill package changes refresh an expanded branch');
    assert.equal(await evaluate(`${skillDisclosure}.getAttribute('aria-expanded')`), 'true');
    rmSync(skillFile);
    await until(() => evaluate('!document.querySelector("[data-skill-file=\\\"outside-edit.md\\\"]")'),
      'the skill library reflects an external deletion');
    assert.equal(await evaluate(`${skillDisclosure}.getAttribute('aria-expanded')`), 'true');
  }
  await rail('skills');

  const customPrompt = await runtime.dispatch('template.save', {
    id: 'surface-prompt', name: 'Surface: prompt', language: 'en', body: 'Follow the surface prompt.',
  });
  await runtime.dispatch('template.save', {
    id: customPrompt.id, language: 'zh-CN', body: '按此模板执行。',
  });
  assert.equal(customPrompt.directoryName, 'Surface- prompt');
  await rail('templates');
  const bundledPrompt = 'document.querySelector(\'[data-prompt-id="mokrew-default"] [title="PROMPT.zh-CN.md"]\')';
  const customDirectory = 'document.querySelector(\'[data-prompt-id="surface-prompt"]\')';
  await until(() => evaluate(`Boolean(${bundledPrompt})`), 'system prompt sidebar lists the built-in language files');
  await until(() => evaluate(`${customDirectory}?.querySelectorAll('.prompt-versions li').length === 2`),
    'the sidebar lists both custom language files');
  assert.equal(await evaluate(`${bundledPrompt}.closest('.prompt-entry').querySelector('.prompt-directory-name').textContent`), 'default');
  assert.equal(await evaluate(`${customDirectory}.querySelector('.prompt-directory-name').textContent`), customPrompt.directoryName);
  assert.ok(await evaluate(`(() => {
    const bounds = Array.from(${customDirectory}.querySelectorAll('.prompt-language-row'), row => row.getBoundingClientRect());
    return bounds.length === 2 && bounds[0].height > 0 && bounds[1].height > 0 && bounds[1].top >= bounds[0].bottom;
  })()`));
  assert.ok(await evaluate(`Array.from(${customDirectory}.querySelectorAll('.prompt-language-name, .prompt-language-detail'),
    text => text.scrollWidth <= text.clientWidth).every(Boolean)`));
  await shot('system-prompt-library');
  const togglePromptDirectory = () => evaluate(`${customDirectory}.querySelector('.prompt-directory-toggle').click()`);
  const isPromptDirectoryFolded = () => evaluate(`${customDirectory}.querySelector('.prompt-directory-toggle').getAttribute('aria-expanded') === 'false'
    && ${customDirectory}.querySelector('.prompt-versions').hidden`);
  const searchPrompts = term => evaluate(`(() => {
    const search = document.querySelector('.prompt-toolbar input[type=search]');
    search.value = ${JSON.stringify(term)};
    search.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  const matchingFiles = () => evaluate(`Array.from(${customDirectory}.querySelectorAll('.prompt-language-row'), row => row.title)`);
  await togglePromptDirectory();
  assert.ok(await isPromptDirectoryFolded());
  const promptLanguageFile = join(dirname(customPrompt.path), 'PROMPT.fr.md');
  writeFileSync(promptLanguageFile, 'Un exemple écrit en dehors de Mokrew.');
  await until(async () => (await matchingFiles()).includes('PROMPT.fr.md'), 'external language files update the prompt library');
  assert.ok(await isPromptDirectoryFolded());
  rmSync(promptLanguageFile);
  await until(async () => !(await matchingFiles()).includes('PROMPT.fr.md'), 'external deletion updates prompt variants');
  await searchPrompts('PROMPT.ZH-CN.MD');
  assert.equal(await isPromptDirectoryFolded(), false);
  assert.deepEqual(await matchingFiles(), ['PROMPT.zh-CN.md']);
  const chineseLabel = await evaluate(`${customDirectory}.querySelector('.prompt-language-name').textContent`);
  await searchPrompts('Surface ' + chineseLabel);
  assert.deepEqual(await matchingFiles(), ['PROMPT.zh-CN.md']);
  await searchPrompts(customPrompt.directoryName);
  assert.equal(await evaluate("document.querySelectorAll('.prompt-entry').length"), 1);
  assert.deepEqual(await matchingFiles(), ['PROMPT.en.md', 'PROMPT.zh-CN.md']);
  await searchPrompts('no-such-prompt');
  assert.equal(await evaluate("document.querySelectorAll('.prompt-entry').length"), 0);
  assert.ok(await evaluate("Boolean(document.querySelector('.prompt-panel [role=status]')?.textContent)"));
  await searchPrompts('');
  assert.ok(await isPromptDirectoryFolded());
  await togglePromptDirectory();
  const attachedEditor = text => `monaco.editor.getEditors().find(editor => editor.getDomNode()?.isConnected
    && editor.getValue().includes(${JSON.stringify(text)}))`;
  const bundledEditor = attachedEditor('你是墨伴的任务执行者');
  await evaluate(`${bundledPrompt}.click()`);
  await until(() => evaluate(`Boolean(${bundledEditor}?.getOption(monaco.editor.EditorOption.readOnly))`),
    'built-in prompt opens as a read-only Markdown file');
  await evaluate(`${bundledEditor}.getDomNode().closest('.editor-pane').querySelector('.prompt-variables-button').click()`);
  await until(() => evaluate(`Array.from(document.querySelectorAll('.prompt-variable-list dt code'), entry => entry.textContent)
    .includes('{{ workspace.defaultCwd }}')`), 'prompt editor shows the variable catalogue for a read-only template');
  await evaluate("document.querySelector('.prompt-variable-heading button').click()");
  const customPromptButton = 'document.querySelector(\'[data-prompt-id="surface-prompt"] [title="PROMPT.en.md"]\')';
  if (await evaluate(`Boolean(document.querySelector('#activity [data-rail-view="templates"][aria-pressed="false"]'))`)) {
    await rail('templates');
  }
  await until(() => evaluate(`Boolean(${customPromptButton})`), 'system prompt sidebar lists the custom prompt');
  await evaluate(`${customPromptButton}.click()`);
  const customEditor = attachedEditor('Follow the surface prompt.');
  await until(() => evaluate(`${customEditor}?.getOption(monaco.editor.EditorOption.readOnly) === false`),
    'custom language file opens in the editable Markdown editor');
  await evaluate(`${customEditor}.getDomNode().closest('.editor-pane').querySelector('.prompt-variables-button').click()`);
  await until(() => evaluate(`document.querySelector('.prompt-variable-syntax')?.textContent.includes('{{#if workspace.virtual}}')`),
    'custom prompt editor shows the conditional syntax');
  await evaluate("document.querySelector('.prompt-variable-heading button').click()");
  await evaluate(`${customEditor}.setValue('Follow the surface prompt. Edited in the workbench.');`);
  await evaluate(`${customEditor}.getDomNode().closest('.editor-pane').querySelector('.editor-tools button:last-child').click()`);
  await until(() => readFileSync(customPrompt.path, 'utf8').includes('Edited in the workbench.'), 'custom prompt saves to its language file');
  console.log('System prompt library searches and folds directory rows, opens read-only bundled files, and saves custom language files');
}
