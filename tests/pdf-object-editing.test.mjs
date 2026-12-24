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
import { createPdfObjectEditing } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-object-editing.js';
import { pdfTextCarets } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-selection.js';

function setup() {
  const changes = [];
  const image = { name: 'Shared', editTarget: { documentId:'invoice', nodeId:'x1' }, occurrenceId:'second' };
  const request = new AbortController();
  const lifetime = new AbortController();
  const host = {
    app: {language:'en', popups:{closeAll(){}}}, lifetime:lifetime.signal, signal:request.signal,
    snapshot:{}, page:2, selection:{page:2, image}, documentRoot:new EventTarget(),
    document:{id:'invoice', mode:'edit', revision:12, astRevision:6, name:'invoice.pdf'},
    choose(_title, _anchor, _accept, apply) { this.upload = apply },
    reader:{beginImageCrop(_page, _image, commit) { this.finish = commit; return true }},
    async apply(edit) { changes.push(edit) },
  };
  return {host, changes, image, request, lifetime, editor:createPdfObjectEditing(host, {filling:false})};
}

test('a PDF crop with a move is one AST command for the selected image occurrence', async () => {
  const {host,changes,image,editor} = setup();
  editor.cropImage(2,image);
  const region = {x:14,y:9,width:65,height:40};
  const placement = {x:23,y:16};
  await host.reader.finish(region, placement);
  const identity = {pageNumber:2, imageName:image.name, target:image.editTarget};
  assert.deepEqual(changes, [{operation:'batch',edits:[
    {operation:'setImagePlacement', ...identity, ...placement},
    {operation:'setImageCrop', ...identity, ...region},
  ]}]);
});

test('page crops and replacement files cannot cross a document, revision, view or permission change', async () => {
  for (const change of [
    ({host})=>{host.document.id='other'},
    ({host})=>{host.document.astRevision++},
    ({host})=>{host.document.revision++},
    ({host})=>{host.document.mode='read'},
    ({host})=>{host.snapshot.pdfAccess={modify:false}},
    ({request})=>request.abort(),
    ({lifetime})=>lifetime.abort(),
  ]) {
    const f = setup();
    f.editor.cropImage(2,f.image);
    f.editor.replaceImage({},2,f.image);
    change(f);
    await assert.rejects(f.host.reader.finish({x:0}), /changed|abort/iu);
    await assert.rejects(f.host.upload({mime:'image/png',base64:'YQ=='}), /changed|abort/iu);
    assert.deepEqual(f.changes, []);
  }
});

test('selecting another occurrence of a shared image invalidates the replacement', async () => {
  const {host,changes,image,editor} = setup();
  editor.replaceImage({},2,image);
  host.selection.image = {...image,occurrenceId:'first'};
  await assert.rejects(host.upload({mime:'image/png',base64:'YQ=='}), /selection changed/u);
  assert.deepEqual(changes, []);
});

test('PDF text edit history respects surrogate boundaries, ranges, page identity and multi-object deletes', () => {
  const target = { documentId:'a', nodeId:'b', streamIndex:1, textOperandIndex:2 };
  const selection = { page:1, text:{text:'a😀bc',editTarget:target} };
  const change = { operation:'replaceText',target, pageNumber:1, text:'a😁bc' };
  assert.deepEqual(pdfTextCarets(selection,change),{before:1,after:3});
  assert.deepEqual(pdfTextCarets(selection,{operation:'batch',edits:[{...change,replacements:[{start:1,end:3,text:'字'}]}]}),
    {before:1,after:2});
  for (const wrong of [{pageNumber:2},{target:{...target,documentId:'c'}},{text:'a😀bc'}]) {
    assert.equal(pdfTextCarets(selection,{...change,...wrong}),undefined);
  }
  for (const multiple of [{nativeTextRange:{}},{textBlocks:[{},{}]}]) {
    assert.equal(pdfTextCarets({...selection,...multiple},change),undefined);
  }
});
