import assert from 'node:assert/strict';
import { once } from 'node:events';
import { copyFileSync, readFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const name = 'docx-88-spillway-translation-review.docx';
export const reviewAssistanceFixtures = [name];
const paper = '.office-page[data-document-page="1"]';
const pane = '.word-review-assistance:not([hidden])';
const sourceId = 'word:para:00008802';
const paragraph = paper + ' [data-paragraph="' + sourceId + '"]';
const action = '.document-ribbon button[data-office-command-id="Proofread and translate"]';
const entry = index => pane + ' [data-word-suggestion="' + index + '"]';
const control = label => pane + ' button[aria-label=' + JSON.stringify(label) + ']';
const modelName = 'fixture-review-88';
const prefix = 'At the morning switch, ';
const selected = 'the relay is checks twice';
const suffix = ' before power is restored.';
const proof = 'the relay is checked twice';
const first = '继电器需要检查两次';
const chosen = '应复核继电器两遍';
const privateOutside = 'Keep the on-call roster private.';

async function localReviewProvider(host) {
  const requests = [];
  const server = createServer(async (request, response) => {
    if (request.url === '/v1/models') {
      response.writeHead(200, { 'content-type': 'application/json' });
      response.end(JSON.stringify({ data: [{ id: modelName }] }));
      return;
    }
    if (request.url !== '/v1/responses') { response.writeHead(404); response.end(); return }
    const parts = [];
    for await (const chunk of request) parts.push(chunk);
    const body = JSON.parse(Buffer.concat(parts).toString());
    requests.push(body);
    const suggestions = body.instructions.startsWith('Translate') ? [
      { text:first, reason:'保留原文次数' }, { text:chosen, reason:'适合交接记录' },
    ] : [{ text:proof, reason:'Correct the verb after is.' }];
    response.writeHead(200, { 'content-type': 'text/event-stream' });
    const payload = JSON.stringify({ suggestions });
    response.end('data: ' + JSON.stringify({ type:'response.output_text.delta', delta:payload }) + '\n\n'
      + 'data: ' + JSON.stringify({ type:'response.completed' }) + '\n\n');
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  try {
    await host.runtime.dispatch('provider.set', { id:modelName, name:'Loopback review', protocol:'openai-responses',
      url:'http://127.0.0.1:' + server.address().port + '/v1' });
    await host.runtime.dispatch('model.use', { provider:modelName, modelId:modelName });
  } catch (error) { server.close(); server.closeAllConnections(); throw error }
  return { requests, close() { server.close(); server.closeAllConnections() } };
}

export async function checkDocxReviewAssistance({ openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until,
  shot, passed, hit, valueOf, mouseClick, toggleMax, resize, project, savedChecklistSamples, host, ui }) {
  const fixture = join(project, name);
  const initial = unzipSync(readFileSync(fixture));
  const mock = await localReviewProvider(host);
  const status = id => host.runtime.dispatch('document.status', { id });
  const contains = (node, value) => until(() => evaluate(ui(node) + '?.innerText.includes(' + JSON.stringify(value) + ')'),
    value + ' is visible in ' + node);
  const word = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument(), view:'workbench' })).content.word;
  async function selectRange() {
    await evaluate(`(() => {
      const owner = ${ui(paragraph)};
      owner.focus({ preventScroll:true });
      const run = [...owner.querySelectorAll('.word-run')].find(item => item.textContent === ${JSON.stringify(selected)});
      getSelection().setBaseAndExtent(run.firstChild,0,run.firstChild,run.textContent.length);
      const box = owner.getBoundingClientRect();
      owner.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, button:0, clientX:box.x+2, clientY:box.y+2 }));
    })()`);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  }
  async function suggest(kind, expected) {
    await selectRange();
    await mouseClick(action);
    await contains(pane + ' .word-assistance-source', selected);
    await contains(pane + ' .word-assistance-model', 'Loopback review · ' + modelName);
    await valueOf(pane + ' select[aria-label="审阅类型"]', kind);
    if (kind === 'translate') await valueOf(pane + ' select[aria-label="目标语言"]', 'zh-CN');
    await hit('submit only the selected Word range to the configured review provider', control('请求建议') + ':not(:disabled)');
    await contains(entry(0), expected);
  }
  async function exactly(text, query = paragraph) {
    assert.equal(await evaluate(ui(query) + '.innerText.trim()'), text);
  }
  function nativeParagraph(xml, id) {
    return xml.match(new RegExp('<w:p [^>]*w14:paraId="' + id + '"[^>]*>[\\s\\S]*?<\\/w:p>', 'u'))[0];
  }
  try {
    await resize(1560, 960);
    await openOffice(name, paper);
    await hit('activate the native Word editor', 'button.document-mode[aria-label="编辑"]');
    await hit('open Word Review', '[role=tab][aria-label="审阅"]');
    const id = await activeDocument();
    const before = await status(id);
    assert.ok(!(await word()).trackChanges);

    await suggest('proofread', proof);
    await contains(entry(0), 'Correct the verb after is.');
    await exactly(prefix + selected + suffix);
    assert.equal((await status(id)).revision, before.revision);
    assert.equal((await status(id)).dirty, false);

    await suggest('translate', first);
    await contains(entry(1), chosen);
    const layout = await evaluate(`(() => {
      const pane = ${ui(pane)};
      const source = ${ui(paragraph)};
      const a = pane.getBoundingClientRect(), b = source.getBoundingClientRect();
      return a.left > b.left && a.width > 180 && a.height > 200 && source.getClientRects().length > 0;
    })()`);
    assert.equal(layout, true, 'the original Word page and bilingual review pane are simultaneously visible');
    await exactly(prefix + selected + suffix);
    await shot('docx-88-translation-with-native-source');

    await host.runtime.dispatch('document.command', { id, command: {
      kind:'word.setRunFormat', paragraphId:'word:para:00008803', startOffset:0, endOffset:4, format:{bold:true},
    }});
    await until(() => evaluate(ui(control('插为修订')) + '?.disabled'), 'suggestion cannot write after the document revision changes');
    await exactly(prefix + selected + suffix);
    await suggest('translate', first);
    await hit('choose the alternative translation', entry(1));
    assert.equal(await evaluate(ui(entry(1)) + '.getAttribute("aria-pressed")'),'true');
    assert.equal(await evaluate(ui(entry(0)) + '.getAttribute("aria-pressed")'),'false');
    await assert.rejects(host.runtime.dispatch('document.command',{id,command:{
      kind:'word.replaceTextAsRevision', paragraphId:sourceId, startOffset:prefix.length, endOffset:prefix.length + selected.length,
      expected:'stale source span', text:chosen,
    }}), /选区文字已经变化/u);
    await hit('insert the selected alternative as native Word revisions', control('插为修订') + ':not(:disabled)');
    await contains(paragraph + ' [data-word-revision] ~ [data-word-revision]', chosen);
    await contains(pane + ' .word-assistance-status', '已插为修订');
    const changed = await word();
    assert.ok(!changed.trackChanges, 'the global Track Changes setting remains unaltered');
    assert.equal(changed.revisions.length, 2);
    assert.deepEqual(mock.requests.map(body => ({
      model: body.model, instruction: body.instructions.split('.')[0], tools: body.tools, store: body.store,
      text: body.input.filter(entry => entry.role === 'user').map(entry => entry.content),
    })),[
      {model:modelName,instruction:'Proofread the selection in its original language',tools:undefined,store:false,text:[selected]},
      {model:modelName,instruction:'Translate the selection into zh-CN',tools:undefined,store:false,text:[selected]},
      {model:modelName,instruction:'Translate the selection into zh-CN',tools:undefined,store:false,text:[selected]},
    ]);
    assert.ok(mock.requests.every(body => !JSON.stringify(body).includes(privateOutside)));

    await saveDocument();
    const archive = unzipSync(readFileSync(fixture));
    const xml = strFromU8(archive['word/document.xml']);
    const changedParagraph = nativeParagraph(xml,'00008802');
    assert.match(changedParagraph, /<w:del [^>]*w:author="mokrew"[^>]*>[\s\S]*?<w:delText>the relay is checks twice<\/w:delText>[\s\S]*?<\/w:del>/u);
    assert.match(changedParagraph, /<w:ins [^>]*w:author="mokrew"[^>]*>[\s\S]*?<w:color w:val="275584"[^>]*\/>[\s\S]*?<w:t(?: [^>]*)?>应复核继电器两遍<\/w:t>[\s\S]*?<\/w:ins>/u);
    assert.ok(changedParagraph.includes(prefix) && changedParagraph.includes(suffix));
    assert.deepEqual(Buffer.from(archive['word/settings.xml']), Buffer.from(initial['word/settings.xml']));
    await reopenSavedOffice(name,paper);
    assert.equal((await word()).revisions.length, 2);
    await contains(paragraph + ' [data-word-revision] ~ [data-word-revision]', chosen);
    await shot('docx-88-reopened-native-translation-revision');
    if (savedChecklistSamples) copyFileSync(fixture,join(savedChecklistSamples,'docx-translation-revision-saved.docx'));
    passed('DOCX-E260','DOCX-E261','DOCX-E273');
    await toggleMax(false);
    await resize(1280, 900);
  } finally { mock.close() }
}
