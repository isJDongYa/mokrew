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
import { once } from 'node:events';
import { readFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { localDocxDriver, paperSpellingFixtures } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { clickWordRibbon } from './docx-ribbon-controls.mjs';

const name = 'docx-88-spillway-translation-review.docx';
const [spelling] = paperSpellingFixtures;
export const reviewAssistanceFixtures = [name, spelling];
const modelName = 'fixture-review-88';
const sourceId = 'word:para:00008802';
const prefix = 'At the morning switch, ';
const selected = 'the relay is checks twice';
const suffix = ' before power is restored.';
const corrected = 'the relay is checked twice';
const ribbon = '.document-ribbon:not([hidden]) ';
const review = ribbon + '[data-office-tab="review"]';
const search = '.office-command-search';
const copySelection = 'button[data-office-command-id="Copy selection"]';
const pin = 'review / Word count';
const oldPin = 'review / Proofread and translate';

// The isolated runtime has a usable default model even when the document is
// opened without a chat session. Never retain a request body or forward it.
export async function localReviewProvider(host) {
  const requests = [];
  const server = createServer((request, response) => {
    if (request.method === 'GET' && request.url === '/v1/models') {
      response.writeHead(200, { 'content-type': 'application/json' });
      response.end(JSON.stringify({ data: [{ id: modelName }] }));
      return;
    }
    requests.push(request.method + ' ' + request.url);
    request.resume();
    response.writeHead(400);
    response.end();
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  const close = () => { server.close(); server.closeAllConnections() };
  try {
    await host.runtime.dispatch('provider.set', { id:modelName, name:'Loopback review', protocol:'openai-responses',
      url:'http://127.0.0.1:' + server.address().port + '/v1' });
    await host.runtime.dispatch('model.use', { provider:modelName, modelId:modelName });
    const { defaultModel } = host.runtime.snapshot();
    assert.equal(defaultModel?.providerId, modelName);
    assert.equal(defaultModel.modelId, modelName);
    return { requests, close };
  } catch (error) { close(); throw error }
}

export async function checkDocxReviewAssistance(context) {
  const { activeDocument, call, evaluate, host, mouseClick, passed, project, reopenSavedOffice,
    resize, saveDocument, shot, toggleMax, ui, until } = context;
  const { line, observe, press, record, roundtrip, scenario, select, status, word } = localDocxDriver(context);
  const idle = () => evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const dismiss = async selector => {
    await press('Escape', 'Escape', 27);
    await until(() => evaluate('!' + ui(selector)), 'dismiss ' + selector);
  };
  const evidence = { searches:[], surfaces:[] };
  const archive = file => unzipSync(readFileSync(join(project, file)));
  const initial = archive(name);
  const paragraph = line('00008802');
  const pinKey = 'mokrew:' + host.runtime.snapshot().tree + ':word-pinned-ribbon';
  const mock = await localReviewProvider(host);

  async function inspect(surface) {
    await idle();
    const hits = await evaluate(`[...document.querySelectorAll(
      '.office-review-assistance, [data-office-command-id="Proofread and translate"], [data-office-pinned="review / Proofread and translate"], ' +
      '.document-ribbon button, .menu [role^="menuitem"], .office-command-result, .document-pane button, .office-group-popup button'
    )].filter(node=>node.matches('.office-review-assistance, [data-office-command-id="Proofread and translate"], [data-office-pinned="review / Proofread and translate"]')
      || /翻译|请求建议|插为修订|AI\\s*校对|Proofread and translate|Request suggestions/i.test(node.getAttribute('aria-label')||node.textContent))
      .map(node=>node.getAttribute('aria-label')||node.className)`);
    assert.deepEqual(hits, [], surface);
    evidence.surfaces.push(surface);
  }
  async function query(label, expected) {
    await mouseClick(ribbon + '.office-command-launcher');
    await observe(search + ' input:focus');
    await call('Input.insertText', {text:label});
    await until(() => evaluate(ui(search+' input')+'?.value==='+JSON.stringify(label)), 'query ' + label);
    if (expected) await observe(search + ' button[aria-label=' + JSON.stringify(label) + ']:enabled');
    else await observe(search + ' .office-command-empty');
    const matches = await evaluate('Array.from(document.querySelectorAll(".office-command-result"),b=>b.ariaLabel)');
    if (expected) assert.ok(matches.includes(label));
    else assert.deepEqual(matches, []);
    evidence.searches.push({label,matches});
    await inspect('search ' + label);
    if (label === '翻译') await shot('docx-88-no-translation-search');
    await dismiss(search);
  }
  async function reviewTab() {
    await mouseClick(review);
    await observe(review+'[aria-selected=true]');
    await observe(ribbon + copySelection);
    await observe(ribbon + '[data-office-pinned="' + pin + '"]');
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".office-pinned-actions [data-office-pinned]"),b=>b.dataset.officePinned)'), [pin]);
  }

  try {
    // Observe attempts at the renderer boundary as well as traffic reaching the
    // provider. A rejected or cancelled request should also fail this check.
    await evaluate(`(()=>{
      const key=${JSON.stringify(pinKey)}, prior=localStorage.getItem(key), original=window.fetch;
      localStorage.setItem(key,JSON.stringify(${JSON.stringify([oldPin, pin])}));
      const trace=window.docxReviewTrace={requests:[],saves:0,restore(){
        window.fetch=original;
        if(prior===null)localStorage.removeItem(key);else localStorage.setItem(key,prior);
      }};
      window.fetch=async(input,options)=>{
        const url=new URL(input instanceof Request?input.url:input,location.href);
        if(url.pathname==='/api/action' && typeof options?.body==='string'){
          const {action}=JSON.parse(options.body);
          if(action==='document.save')trace.saves++;
          if(action==='model.reviewText'){
            trace.requests.push(action);
            throw new Error('Unexpected model request from DOCX');
          }
        }
        return original(input,options);
      };
    })()`);
    await resize(1800, 960);
    await scenario(name);
    await reviewTab();
    const before = await status();
    assert.ok(!(await word()).trackChanges);
    await select(paragraph, paragraph, 0, 0);
    await inspect('review with caret');
    const selectSource = async () => assert.equal(await select(paragraph, paragraph, prefix.length,
      prefix.length + selected.length, true), selected);
    await selectSource();
    await inspect('review with backward selection');
    await shot('docx-88-local-review');
    await mouseClick(ribbon + '[data-office-pinned="' + pin + '"]');
    await observe('[data-word-count-scope]');
    await inspect('restored quick access word count');
    await dismiss('[data-word-count-scope]');
    await selectSource();
    const point = await evaluate(`(()=>{
      const box=Array.from(getSelection().getRangeAt(0).getClientRects()).find(r=>r.width>2 && r.height>2);
      return {x:box.x+box.width/2,y:box.y+box.height/2};
    })()`);
    for (const type of ['mousePressed','mouseReleased']) {
      await call('Input.dispatchMouseEvent', { type, ...point, button:'right', buttons:type==='mousePressed'?2:0, clickCount:1 });
    }
    const copy = '.menu [role=menuitem][aria-label="复制"]';
    await observe(copy);
    await inspect('selection context menu');
    await shot('docx-88-local-context-menu');
    await dismiss(copy);
    await select(paragraph, line('00008803'), prefix.length, 4);
    await inspect('review across paragraphs');
    await query('校对与翻译', false);
    await query('AI 校对', false);
    await query('拼写检查', true);

    await resize(860, 900);
    await idle();
    assert.ok(await evaluate(ui('.document-ribbon') + '.offsetWidth <= 860'));
    await selectSource();
    await inspect('narrow review');
    await clickWordRibbon(context, copySelection);
    const current = '[role=menuitem][aria-label="复制当前正文选区"]';
    await observe(current);
    await inspect('narrow copy selection menu');
    await shot('docx-88-narrow-copy-selection');
    await dismiss(current);
    await query('翻译', false);
    await query('复制选区', true);
    await resize(1800, 960);
    await idle();
    assert.equal((await status()).revision, before.revision);
    assert.equal((await status()).dirty, false);
    assert.equal((await word()).blocks[1].text, prefix + selected + suffix);

    // Exercise the native AST command independently of the removed suggestion UI.
    const id = await activeDocument();
    const replace = expected => host.runtime.dispatch('document.command', { id, command:{
      kind:'word.replaceTextAsRevision', paragraphId:sourceId, startOffset:prefix.length,
      endOffset:prefix.length+selected.length, expected, text:corrected, revisionAuthor:'Local reviewer',
    }});
    await assert.rejects(replace('stale source span'), /选区文字已经变化/u);
    assert.equal((await status()).revision, before.revision);
    await replace(selected);
    const changed = w => !w.trackChanges && w.revisions.length === 2 &&
      w.revisions.every(entry=>entry.author==='Local reviewer') &&
      w.revisions.some(entry=>entry.type==='insert' && entry.text===corrected) &&
      w.revisions.some(entry=>entry.type==='delete' && entry.text===selected);
    const visible = () => until(() => evaluate(`Array.from(${ui(paragraph)}.querySelectorAll('[data-word-revision]'))
      .some(entry=>entry.textContent===${JSON.stringify(corrected)})`), 'native insertion appears on the page');
    await visible();
    assert.ok(changed(await word()));
    await roundtrip(w=>!w.revisions.length && w.blocks[1].text===prefix+selected+suffix, changed);
    await visible();
    await saveDocument();
    const saved = archive(name);
    const xml = strFromU8(saved['word/document.xml']);
    const body = xml.match(/<w:p [^>]*w14:paraId="00008802"[^>]*>[\s\S]*?<\/w:p>/u)[0];
    assert.match(body, /<w:del [^>]*w:author="Local reviewer"[^>]*>[\s\S]*?<w:delText>the relay is checks twice<\/w:delText>[\s\S]*?<\/w:del>/u);
    assert.match(body, /<w:ins [^>]*w:author="Local reviewer"[^>]*>[\s\S]*?<w:color w:val="275584"[^>]*\/>[\s\S]*?<w:t(?: [^>]*)?>the relay is checked twice<\/w:t>[\s\S]*?<\/w:ins>/u);
    assert.ok(body.includes(prefix) && body.includes(suffix));
    assert.deepEqual(saved['word/settings.xml'], initial['word/settings.xml']);
    await reopenSavedOffice(name, paragraph);
    assert.ok(changed(await word()));
    assert.equal((await word()).blocks[2].text, 'Keep the on-call roster private.');
    await visible();
    await inspect('reopened native revision');
    await shot('docx-88-reopened-native-revision');
    record('docx-88-native-revisions', name, (await word()).revisions);

    // Open a real misspelling from the file tree with the same model configured.
    await toggleMax(false);
    await scenario(spelling);
    await reviewTab();
    const typo = line('00006402');
    const original = 'speling at the intake. Keep second speling in the raw import.';
    const correction = original.replace('speling', 'spelling');
    const initialStatus = await status();
    const initialBytes = readFileSync(join(project, spelling));
    const selection = () => evaluate('(' + (selector => {
      const p = document.querySelector(selector), selected = getSelection();
      const offset = (node, n) => {
        if (!p.contains(node)) return null;
        const prefix = new Range();
        prefix.selectNodeContents(p);
        prefix.setEnd(node, n);
        return prefix.toString().length;
      };
      return {text:selected.toString(),anchor:offset(selected.anchorNode,selected.anchorOffset),
        focus:offset(selected.focusNode,selected.focusOffset)};
    }).toString() + ')(' + JSON.stringify(typo) + ')');
    const backward = {text:'speling',anchor:7,focus:0};
    const positions = [];
    const unchanged = async (step,expected) => {
      await idle();
      const snapshot = await status();
      for (const key of ['cursor','revision','dirty']) assert.equal(snapshot[key],initialStatus[key],step);
      assert.deepEqual(readFileSync(join(project,spelling)),initialBytes);
      assert.equal((await word()).blocks[1].text,original);
      const range = await selection();
      assert.deepEqual(range,expected,step);
      positions.push({step,...range});
    };
    const formatting = w => w.blocks[1].runs.map(({text,bold,color,language})=>({text,bold:!!bold,color,language}));
    const initialRuns = formatting(await word());
    assert.equal(initialRuns.length,2);
    assert.deepEqual(initialRuns[0],{text:'speling',bold:true,color:'#0E628B',language:'en-US'});
    assert.equal(initialRuns[1].text,original.slice(7));
    assert.equal(initialRuns[1].bold,false);
    const fixedRuns = [{...initialRuns[0],text:'spelling'},initialRuns[1]];
    const reverseTypo = async () => assert.equal(await select(typo,typo,0,7,true),'speling');
    await reverseTypo();
    await unchanged('reverse selection',backward);
    const clipboard = await installMemoryClipboard(context);
    try {
      await clickWordRibbon(context,copySelection);
      await observe(current+':enabled');
      await shot('docx-64-t267-copy-selection');
      await mouseClick(current);
      await until(async()=>!!(await clipboard.read())['text/html'],'rich selection reached the memory clipboard');
      const copied = await clipboard.read();
      assert.equal(copied['text/plain'],'speling');
      const html = copied['text/html'];
      assert.equal(await evaluate('new DOMParser().parseFromString('+JSON.stringify(html)+',"text/html").body.textContent'),'speling');
      assert.match(html,/data-echo-word-selection/u);
      evidence.copied = copied;
      await unchanged('copy',backward);
    } finally { await clipboard.dispose() }
    const suggestion = '[role=menuitem][aria-label="spelling"]';
    const suggest = async expected => {
      await clickWordRibbon(context, 'button[data-office-command-id="Spelling suggestions"]:enabled');
      await observe(suggestion+':enabled');
      const caption = await evaluate(ui(suggestion)+'.closest(".menu").querySelector(".menu-label").textContent');
      assert.equal(caption,'speling · en-US');
      await unchanged('suggestions for '+caption,expected);
    };
    await suggest(backward);
    await inspect('system spelling suggestions');
    await shot('docx-64-local-spelling-with-model-configured');
    await dismiss(suggestion);
    await unchanged('cancel backward suggestion',backward);
    await select(typo,typo,3,3);
    const caret = {text:'',anchor:3,focus:3};
    await suggest(caret);
    await dismiss(suggestion);
    await unchanged('cancel at insertion point',caret);
    await reverseTypo();
    await suggest(backward);
    await mouseClick(suggestion);
    const fixed = w => w.blocks[1].text === correction;
    await until(async()=>fixed(await word()), 'only the first typo was corrected');
    assert.equal((await status()).cursor,initialStatus.cursor+1);
    assert.deepEqual(formatting(await word()),fixedRuns);
    await roundtrip(w=>w.blocks[1].text===original && assertRuns(w,initialRuns),w=>fixed(w) && assertRuns(w,fixedRuns));
    function assertRuns(w,expected) {
      assert.deepEqual(formatting(w),expected);
      return true;
    }
    await saveDocument();
    await reopenSavedOffice(spelling, typo);
    assert.ok(fixed(await word()));
    assert.deepEqual(formatting(await word()),fixedRuns);
    assert.equal(await evaluate(ui(typo)+'.textContent'), correction);
    const savedSpelling = strFromU8(archive(spelling)['word/document.xml']);
    const correctedParagraph = savedSpelling.match(/<w:p [^>]*w14:paraId="00006402"[^>]*>[\s\S]*?<\/w:p>/u)[0];
    const runs = [...correctedParagraph.matchAll(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/gu)].map(match=>match[0]);
    assert.equal(runs.length,2);
    assert.match(runs[0], /<w:b\b[^>]*\/>[\s\S]*?<w:color w:val="0E628B"\/>[\s\S]*?<w:lang w:val="en-US"\/>[\s\S]*?<w:t(?:\s[^>]*)?>spelling<\/w:t>/u);
    assert.match(runs[1], /<w:b w:val="0"\/>[\s\S]*?<w:t xml:space="preserve"> at the intake\. Keep second speling in the raw import\.<\/w:t>/u);
    evidence.t267 = {positions,initialRuns,reopenedRuns:formatting(await word()),correctedParagraph};
    await inspect('reopened local spelling');
    await shot('docx-64-reopened-local-spelling');
    const trace = await evaluate('({requests:window.docxReviewTrace.requests,saves:window.docxReviewTrace.saves})');
    assert.ok(trace.saves >= 2, 'the renderer request observer saw both saves');
    assert.deepEqual(trace.requests, []);
    assert.deepEqual(mock.requests, []);
    record('docx-local-review', spelling, {...evidence,model:modelName,trace,providerRequests:mock.requests});
    passed('DOCX-UI-T267', 'DOCX-X131-local-review-only', 'DOCX-native-revision-roundtrip', 'DOCX-system-spelling-roundtrip');
    await toggleMax(false);
    await resize(1280, 900);
  } finally {
    mock.close();
    await evaluate('window.docxReviewTrace?.restore();delete window.docxReviewTrace');
  }
}

// Keep the actual replacement returned by the local dictionary. Once an
// authorized edit changes its source, neither a stale menu nor a fresh caller
// replaying the same proofing command may change the other occurrence.
export async function checkStaleSpelling(context){
  const {host,evaluate,resize,mouseClick,activeDocument,until,ui,saveDocument,reopenSavedOffice,shot,passed}=context;
  const d=localDocxDriver(context);
  const mock=await localReviewProvider(host);
  try{
    await resize(1880,940);
    await d.scenario(spelling);
    const id=await activeDocument(),selector=d.line('00006402');
    const original=(await d.word()).blocks[1],before=await d.status();
    assert.equal(original.text,'speling at the intake. Keep second speling in the raw import.');
    await d.select(selector,selector,0,7,true);
    await mouseClick(review);
    await clickWordRibbon(context,'button[data-office-command-id="Spelling suggestions"]:enabled');
    const option='[role=menuitem][aria-label="spelling"]';
    await d.observe(option);
    const suggestion=await evaluate(ui(option)+'.ariaLabel');
    const command={kind:'word.replaceFoundRanges',ranges:[{paragraphId:original.id,startOffset:0,endOffset:7,expected:'speling'}],replacement:suggestion};
    await shot('spelling-stale-original');
    const reply=await host.runtime.dispatch('tool.invoke',{workspace:context.workspace.id,name:'document_edit',
      input:{id,revision:before.revision,command:{kind:'word.editTextSelection',paragraphId:original.id,startOffset:0,endOffset:7,expectedText:'speling',text:'station'}}});
    assert.ok(reply.ok,reply.text);
    const final=original.text.replace('speling','station');
    const changed=w=>w.blocks[1].text===final;
    await until(()=>evaluate(ui(selector)+'.textContent==='+JSON.stringify(final)),'remote AST edit visible');
    const updated=await d.status();
    assert.equal(updated.cursor,before.cursor+1);
    const showing=await evaluate('Boolean('+ui(option)+'?.getClientRects().length)');
    assert.equal(showing,false,'stale suggestions close on a new AST revision');
    let reason;
    await assert.rejects(host.runtime.dispatch('document.command',{id,command}),err=>{reason=err.message;return /preview is stale/u.test(reason)});
    assert.equal((await d.status()).revision,updated.revision);
    assert.ok(changed(await d.word()));
    await shot('spelling-stale-rejected');
    await d.roundtrip(w=>w.blocks[1].text===original.text,changed);
    await saveDocument();
    await reopenSavedOffice(spelling,selector);
    assert.ok(changed(await d.word()));
    assert.deepEqual(mock.requests,[]);
    await shot('spelling-stale-reopened');
    d.record('stale-spelling',spelling,{original:original.text,command,final,showing,reason,requests:mock.requests});
    passed('DOCX stale local suggestion');
  }finally{mock.close()}
}
