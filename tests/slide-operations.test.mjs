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
import test from 'node:test';
import { installed } from '../scripts/document-check.mjs';

const { encodeBase64, decodeBase64 } = await installed('workbench/dist/ui/values.js');
const { createSlideOperations } = await installed('growth.document.pptx/dist/ui/slide-operations.js');

test('image fragments encode as a single stream, respecting subarray boundaries', () => {
  const source = Uint8Array.from({length:131077},(_,index)=>index % 256);
  assert.equal(encodeBase64(),'');
  for (const end of [0,1,2,3,8191,8192,8193,16384,131076]) {
    const value = source.subarray(1,1+end);
    const result = encodeBase64(value.subarray(0,1),value.subarray(1,8193),value.subarray(8193));
    assert.equal(result, Buffer.from(value).toString('base64'));
    assert.deepEqual(decodeBase64(result), value);
  }
});

function harness() {
  const edits = [], reads = [];
  const slides = [{id:'A'}, {id:'B'}];
  const deck = { id:'current', panes:{}, commitInput() {} };
  const context = {
    app:{language:'en'}, slide:0, shapes:[], editable:true, pendingMutation:Promise.resolve(),
    document:{revision:4, cursor:2}, pageChoice:0, presentation:{slides,sections:[]},
    currentSlide:()=>slides[context.slide],
    async read(request) { reads.push(request); return {content:deck.plan,document:{revision:context.document.revision}}; },
    async edit(command,intent) { edits.push({command,intent}); context.document.cursor++; },
  };
  const {pages,objects} = createSlideOperations(context,deck);
  return {deck,context,pages,objects,edits,reads,signature:pages.roster().signature};
}

test('finishing an input that changes the slide order invalidates the previous insertion point', async () => {
  const {deck,context,pages,edits,signature} = harness();
  deck.commitInput = async () => { context.presentation.slides.reverse(); };
  await assert.rejects(pages.edit([{kind:'presentation.addSlide'}],signature), /order changed/);
  assert.deepEqual(edits,[]);
});

test('native slide paste respects its prepared revision and batches pages in order', async () => {
  const {deck,context,pages,reads,edits,signature} = harness();
  const native = {kind:'slides',origin:deck.id,token:'test',slideIds:['A','B'],active:'B'};
  deck.plan = {duplicateIds:native.slideIds};
  await pages.paste(2,signature,{plain:'',native});
  assert.deepEqual(reads,[{view:'slide-clipboard',token:'test',sameDocument:true,native:true}]);
  assert.deepEqual(edits,[{
    command:{kind:'document.batch',commands:[
      {kind:'presentation.duplicateSlide',slideId:'A',position:2},
      {kind:'presentation.duplicateSlide',slideId:'B',position:3},
    ]},
    intent:{kind:'copy',active:'B',slideIds:native.slideIds},
  }]);
  let commits = 0;
  deck.commitInput = async () => { if (++commits===2) context.document.revision++; };
  await assert.rejects(pages.paste(2,signature,{plain:'',native}), /order changed/);
  assert.equal(edits.length,1);
});

test('an object paste cannot follow the user to another slide while waiting for a write', async () => {
  const {context,objects,edits} = harness();
  context.pendingMutation = Promise.resolve().then(() => {context.slide=1;});
  await objects.paste({plain:'',native:{kind:'objects',token:'test'}});
  assert.deepEqual(edits,[]);
});

test('a return to the same slide or a switch to the master supersedes a pending paste', async () => {
  const {deck,context,objects,edits} = harness();
  const source = {plain:'',native:{kind:'objects',token:'saved'}};
  context.pendingMutation = Promise.resolve().then(() => { context.pageChoice += 2 });
  await objects.paste(source);
  assert.deepEqual(edits,[]);
  context.pendingMutation = Promise.resolve().then(() => { deck.panes.master = {partPath:'master'} });
  await objects.paste(source);
  assert.deepEqual(edits,[]);
  delete deck.panes.master;
  await objects.paste(source);
  assert.deepEqual(edits.map(edit=>edit.command),[{kind:'presentation.pasteShapes',slideId:'A',clipboardToken:'saved'}]);
});
