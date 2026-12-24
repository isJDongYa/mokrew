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
import { selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { createServer } from 'node:http';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-52-native-review-anchors.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const canvas = '.slide-surface[data-document-page="1"]';
const action = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
const show = '.office-slideshow[open]';
const notesText = 'Speaker-only note for the delivery team.';
const translation = '嵌入的图稿和链接';
const typo = 'transfferrecheck';
export const pptxReviewActionsFixtures = [name];

export async function checkPptxReviewActionsDesktop(context) {
  const { hit, mouseClick, call, until, evaluate, ui, shot, openOffice, activeDocument, host, resize, waitForForm,
    saveDocument, reopenSavedOffice, toggleMax, savedChecklistSamples, passed, project } = context;
  const native = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const edit = () => hit('enter native presentation edit mode', '.document-mode[aria-label="编辑"]');
  const tab = label => hit('open the ' + label + ' ribbon', ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const shape = id => canvas + ' [data-slide-shape=' + JSON.stringify(id) + ']';
  const titleShape = shape('2');
  const form = '.form-popover form';
  const fill = async (selector, value) => {
    await until(() => evaluate('Boolean(' + ui(form + ' ' + selector) + ')'), 'access the native form field');
    await evaluate(`(() => { const field = ${ui(form + ' ' + selector)}; field.value=${JSON.stringify(value)}; field.form.requestSubmit() })()`);
    await waitForForm();
  };
  await resize(1550, 960);
  await openOffice(name, canvas);
  await edit();
  const first = (await native()).slides[0], second = (await native()).slides[1];
  const source = first.elements.find(item => item.id === '2');
  const menuNotes = '.office-notes:not([hidden]) textarea';
  await until(() => evaluate('Boolean(' + ui(menuNotes) + ')'), 'show the separate speaker note editor');
  await evaluate(`(() => { const input = ${ui(menuNotes)}; input.focus(); input.select() })()`);
  await call('Input.insertText', { text: notesText });
  await evaluate(ui(menuNotes) + '.blur()');
  await until(async () => (await native()).slides[0].notes?.text === notesText, 'write native notes independent of comments and slide text');
  await hit('select the native title object', titleShape);
  await tab('绘图工具');
  await hit('configure a native click action', action('单击跳转到幻灯片'));
  await fill('select', second.id);
  const hoverShape = first.elements.find(item => item.clickAction?.kind === 'external') ?? first.elements.find(item => item.name === 'Reference link');
  assert.ok(hoverShape?.id && hoverShape.id !== source.id);
  await hit('select the different native action button', shape(hoverShape.id));
  await tab('绘图工具');
  await hit('configure a separate hover action', action('悬停跳转到幻灯片'));
  await fill('select', second.id);
  const edited = (await native()).slides[0];
  assert.equal(edited.elements.find(item => item.id === source.id).clickAction.target, second.partPath);
  assert.equal(edited.elements.find(item => item.id === hoverShape.id).hoverAction.target, second.partPath);

  await tab('审阅');
  await hit('open the accessibility reading order inspector', action('阅读顺序'));
  const order = '.office-properties:not([hidden]) [data-slide-reading-order]';
  const row = id => order + '[data-slide-object=' + JSON.stringify(id) + ']';
  const declared = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(order)})).map(node=>node.dataset.slideObject)`);
  assert.deepEqual(declared, edited.elements.filter(item => item.hidden !== true && item.type !== 'content-part').map(item => item.id));
  await hit('mark a visible title as decorative in the native shape', row(source.id) + ' button[aria-label="标记为装饰性"]');
  await until(async () => (await native()).slides[0].elements.find(item => item.id === source.id).decorative === true, 'save the native decorative marker');
  await until(() => evaluate(ui(row(source.id)) + '?.dataset.slideReadingOrder === ""'), 'exclude decorated native object from the numbered reading order');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.equal((await native()).slides[0].elements.find(item => item.id === source.id).decorative, true);
  const entries = unzipSync(readFileSync(join(project, name)));
  const slideXml = Buffer.from(entries[first.partPath]).toString();
  assert.match(slideXml, /<adec:decorative\b[^>]+val="1"/u);
  assert.match(slideXml, /<a:hlinkClick\b[^>]*action="ppaction:\/\/hlinksldjump"/u);
  assert.match(slideXml, /<a:hlinkHover\b[^>]*action="ppaction:\/\/hlinksldjump"/u);
  const toolBar = '.document-reading-controls ';
  const noteToggle = toolBar + 'button[aria-label="显示讲者备注"]';
  const commentToggle = toolBar + 'button[aria-label="批注窗格"]';
  if (!(await evaluate(ui(noteToggle) + '?.getAttribute("aria-pressed") === "true"'))) await hit('enable the read-only notes pane', noteToggle);
  if (!(await evaluate(ui(commentToggle) + '?.getAttribute("aria-pressed") === "true"'))) await hit('enable the read-only comments pane', commentToggle);
  await until(() => evaluate(ui(menuNotes) + '?.value === ' + JSON.stringify(notesText) + ' && Boolean(' + ui('.office-properties:not([hidden]) .slide-comment-card') + ')'), 'render notes and comments in their independent reader panes');
  assert.equal(await evaluate(ui(canvas) + '?.textContent.includes(' + JSON.stringify(notesText) + ')'), false);
  await evaluate(`Object.defineProperty(navigator,'clipboard',{configurable:true,value:{writeText:async value=>window.pptxCopiedNativeForTest=value}})`);
  const copyOrdered = '.document-reading-controls button[aria-label="按阅读顺序复制"]';
  await until(() => evaluate('Boolean(' + ui(copyOrdered) + ')'), 'show the reader copy action');
  await mouseClick(copyOrdered);
  const clipboard = await until(() => evaluate('window.pptxCopiedNativeForTest'), 'provide ordered page text on the clipboard');
  await evaluate('delete navigator.clipboard');
  assert.equal(clipboard, [
    'NORTH BAY FIELD TEST',
    'The chart image is embedded as a native picture with an alternative description',
    'Echo Ink QA   /   01',
    'Reference link',
  ].join('\n'));
  await shot('checklist-pptx-review-reader-separated-panes');

  await edit();
  await tab('放映');
  await mouseClick(action('从当前页放映'));
  const projected = id => show + ' [data-presentation-shape=' + JSON.stringify(id) + ']';
  const stage = show + ' .office-slideshow-stage';
  // A previous frame can remain visible while the next slide's pictures decode.
  const pointOnFirst = id => until(() => evaluate(`(() => {
    const stage = ${ui(stage)};
    if (!stage || stage.dataset.slideId !== ${JSON.stringify(first.id)} || stage.hasAttribute('aria-busy')) return;
    const node = ${ui(projected(id))};
    if (!node) return;
    const box = node.getBoundingClientRect();
    const x = box.left + box.width / 2, y = box.top + box.height / 2;
    if (node.contains(document.elementFromPoint(x, y))) return {x, y};
  })()`), 'the first slide accepts pointer input on ' + id);
  await pointOnFirst(source.id);
  await mouseClick(projected(source.id));
  await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(second.id)), 'actual click uses the native slide relationship');
  await mouseClick(show + ' button[aria-label="上一页"]');
  const point = await pointOnFirst(hoverShape.id);
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...point });
  await until(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(second.id)), 'actual mouse motion uses the saved hover relationship');
  await hit('close the show', show + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-52-native-review-actions-reopened.pptx'));
  }
  passed('PPTX-P235','PPTX-P236','PPTX-R018','PPTX-R019','PPTX-E304','PPTX-E305');

  await tab('开始');
  await hit('prepare a misspelled word using native Replace text', action('替换文字'));
  await evaluate(`(() => {
    const node = ${ui(form)};
    const [from,to] = node.querySelectorAll('input');
    from.value=${JSON.stringify(source.text)};
    to.value=${JSON.stringify(source.text + ' ' + typo)};
    node.requestSubmit();
  })()`);
  await waitForForm();
  await hit('include the title in proofreading', titleShape);
  await tab('审阅');
  const review = '.office-properties:not([hidden]) [data-slide-object="2"] button[aria-label="标记为装饰性"]';
  if (!(await evaluate('Boolean(' + ui(review) + ')'))) await hit('open reading order to include the native title', action('阅读顺序'));
  await hit('include the title in the native reading order', review);
  await until(async () => (await native()).slides[0].elements.find(item => item.id === source.id).decorative === false, 'unmark decorative for the proofing test');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  const proofedTitle = (await native()).slides[0].elements.find(item => item.id === source.id);
  assert.equal(proofedTitle.text, source.text + ' ' + typo);
  assert.equal(proofedTitle.decorative, false);
  await edit();
  await tab('审阅');
  await hit('start the actual local spelling checker', action('当前页拼写检查'));
  await until(() => evaluate(ui('.office-slide-spelling[open] .office-slide-spelling-list') + '?.textContent.includes(' + JSON.stringify(typo) + ')'), 'native dictionary identifies the deliberate typo');
  await hit('close the spelling results', '.office-slide-spelling[open] button[aria-label="关闭"]');
  passed('PPTX-E338');

  let requestBody = '';
  const server = createServer((request, response) => {
    if (request.url === '/v1/models') { response.end(JSON.stringify({ data: [{ id: 'pptx-review-fixture' }] })); return }
    request.on('data', chunk => { requestBody += chunk.toString() });
    request.on('end', () => {
      response.writeHead(200, { 'content-type': 'text/event-stream' });
      response.end('data: ' + JSON.stringify({ type:'response.output_text.delta', delta:JSON.stringify({ suggestions:[{ text:translation,reason:'Reference translation' }] }) })
        + '\n\ndata: {"type":"response.completed"}\n\n');
    });
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  try {
    await host.runtime.dispatch('provider.set', { id:'pptx-review-fixture', protocol:'openai-responses', url:'http://127.0.0.1:' + server.address().port + '/v1' });
    await host.runtime.dispatch('model.use', { provider:'pptx-review-fixture', modelId:'pptx-review-fixture' });
    await hit('select the authored title', titleShape);
    await evaluate(ui(titleShape) + '.dispatchEvent(new KeyboardEvent("keydown",{key:"F2",bubbles:true}))');
    const input = titleShape + ' ' + slideTextEditor;
    await until(() => evaluate('Boolean(' + ui(input) + ')'), 'activate actual native slide text');
    await evaluate(selectSlideText(ui(input), 0, source.text.length));
    await until(() => evaluate('Boolean(' + ui(action('所选文字的翻译建议') + ':not([disabled])') + ')'), 'enable translation only with selected text');
    await hit('open translations for the selected native text', action('所选文字的翻译建议'));
    const request = '.office-selection-review[open] button[aria-label="请求建议"]';
    await until(() => evaluate('Boolean(' + ui(request + ':not([disabled])') + ')'), 'enable review with the configured loopback test provider');
    await hit('request translation for only the selected text', request);
    await until(() => evaluate(ui('.office-selection-review[open] .office-assistance-results') + '?.textContent.includes(' + JSON.stringify(translation) + ')'), 'render the actual returned translation suggestion');
    assert.ok(requestBody.includes(source.text) && !requestBody.includes(typo));
    await hit('close the translation panel', '.office-selection-review[open] button[aria-label="关闭建议"]');
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-52-native-proofreading-reopened.pptx'));
    passed('PPTX-E339');
  } finally { server.close() }
  await toggleMax(false);
}
