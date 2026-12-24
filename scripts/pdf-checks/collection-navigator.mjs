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
import {inspectUi} from './support/inspect-ui.mjs';
import {engine, fixtures as samples, out as output, sample, sha} from './support/runtime.mjs';

import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';

import {readFileSync, writeFileSync} from 'node:fs';

import {join, resolve} from 'node:path';

const fixtures=join(samples,'arlington-collection-navigator');
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
const {createPdfIncrementalUpdate}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {readPdfDocumentBuffer}=await engine('pdfEngine');
const manifest=JSON.parse(readFileSync(join(fixtures,'fixture-source.json'),'utf8'));
const input=join(fixtures,'portfolio-collection-views.pdf');
const bytes=sample('arlington-collection-navigator/portfolio-collection-views.pdf');
assert.equal(sha(bytes),manifest.sha256);

const before=await readPdfDocumentBuffer(input,bytes);
const collection=before.catalogResources.collection;
assert.deepEqual(collection.navigator,{layouts:['Tree','D'],selected:'Tree'});
assert.deepEqual(collection.folders.map(item=>[item.id,item.parentId,item.name]),[
  [0,undefined,'Harbor station'],[1,0,'Survey'],[2,0,'Readings'],
]);
assert.deepEqual([...before.attachments].map(attachment=>[attachment.filename,attachment.collectionFolderId]),[['Survey.pdf',1],['Notes.txt',2]]);
const session=createPdf2DocumentSession(input,bytes);
const first=before.attachments[0];
assert.equal(session.apply({kind:'pdf.updateAttachment',attachmentId:first.id,filename:'Revised chart.pdf'}).changed,true);
const saved=session.save();
const beforeAsset=session.readPreviewResource(first.resourceId).bytes;
session.close();
const outputPath=join(output,'native-navigator-reopened.pdf');
writeFileSync(outputPath,saved);
const after=await readPdfDocumentBuffer(outputPath,saved);
assert.deepEqual(after.catalogResources.collection.navigator,collection.navigator);
assert.deepEqual(after.catalogResources.collection.folders,collection.folders);
assert.deepEqual(after.attachments.map(attachment=>[attachment.filename,attachment.collectionFolderId]),[['Revised chart.pdf',1],['Notes.txt',2]]);
const opened=createPdf2DocumentSession(outputPath,saved);
assert.deepEqual(opened.readPreviewResource(after.attachments[0].resourceId).bytes,beforeAsset);
opened.close();

const model=parsePdfDocumentModel(bytes);
const navigatorRef=model.resolve(model.catalog.entries.Collection).entries.Navigator;
assert.equal(navigatorRef.kind,'ref');
const describe=(layouts)=>createPdfIncrementalUpdate(model,{objects:[{ref:navigatorRef,value:{kind:'dict',entries:{
  Type:{kind:'name',value:'Navigator'},
  Layout:Array.isArray(layouts) ? layouts.map(value=>({kind:'name',value})) : {kind:'name',value:layouts},
}}}]});
const fallback=await readPdfDocumentBuffer(input,describe(['FilmStrip','D','Tree']));
assert.deepEqual(fallback.catalogResources.collection.navigator,{layouts:['FilmStrip','D','Tree'],selected:'D'});
const preferred=await readPdfDocumentBuffer(input,describe(['Linear','Tree','D']));
assert.equal(preferred.catalogResources.collection.navigator.selected,'Tree');
const single=await readPdfDocumentBuffer(input,describe('Tree'));
assert.deepEqual(single.catalogResources.collection.navigator,{layouts:['Tree'],selected:'Tree'});
const legacy=Buffer.from(bytes); legacy.write('1.7',5,'ascii');
assert.equal((await readPdfDocumentBuffer(input,legacy)).catalogResources.collection.navigator,undefined);
assert.deepEqual(readFileSync(input),bytes);

const cases=Object.fromEntries(Object.entries({before,after,fallback,preferred}).map(([key,snapshot])=>[key,{
  attachments:snapshot.attachments,collection:snapshot.catalogResources.collection,
}]));
const browser=String.raw`
import {mountPdfAttachments} from './pdf-attachments.js';
const cases=proofInputs;
const assert=(condition,message)=>{if(!condition)throw new Error(message);};
window.run=async()=>{
  const root=document.body.appendChild(document.createElement('main'));
  const results={};
  for(const [key,state] of Object.entries(cases)) {
    root.replaceChildren();
    const opened=[];
    const closed=new Set();
    const mount=()=>mountPdfAttachments(root,state.attachments,state.collection,(name,id)=>opened.push([name,id]),closed);
    mount();
    const expected=key==='fallback'?'D':'Tree';
    assert(root.dataset.pdfCollectionLayout===expected,'incorrect negotiated layout for '+key);
    const button=[...root.querySelectorAll('button')].find(entry=>entry.textContent.includes(key==='after'?'Revised chart.pdf':'Survey.pdf'));
    assert(button,'chart button missing');
    if(expected==='Tree') {
      const folder=root.querySelector('[data-pdf-collection-folder="1"]');
      assert(folder.parentElement.dataset.pdfCollectionFolder==='0' && folder.contains(button),'chart is not under survey folder and root');
      await new Promise(resolve=>{folder.addEventListener('toggle',resolve,{once:true}); folder.querySelector('summary').click();});
      assert(!folder.open && closed.has(1),'folder collapse state was lost');
      button.focus();
      assert(!button.checkVisibility() && document.activeElement!==button,'collapsed file is visible or reachable');
      root.replaceChildren(); mount();
      const reopened=root.querySelector('[data-pdf-collection-folder="1"]');
      assert(!reopened.open && !reopened.querySelector('button').checkVisibility(),'render lost collapsed state');
      await new Promise(resolve=>{reopened.addEventListener('toggle',resolve,{once:true}); reopened.querySelector('summary').click();});
      const visible = reopened.querySelector('button');
      visible.focus();
      assert(reopened.open && !closed.has(1) && visible.checkVisibility() && document.activeElement===visible,
        'folder did not restore access to the file');
    } else assert(!root.querySelector('details'),'Details fallback should show flat file list');
    root.querySelector('button').click();
    assert(opened[0]?.[1]===state.attachments[0].resourceId,'click lost the real native attachment resource ID');
    results[key]={layout:expected,folderCount:root.querySelectorAll('details').length,download:opened[0]};
  }
  return results;
};`;
const observed=await inspectUi(browser,cases,800,600);
assert.equal(observed.before.layout,'Tree');
assert.equal(observed.after.layout,'Tree');
assert.equal(observed.fallback.layout,'D');
writeFileSync(join(output,'verified-navigator.json'),JSON.stringify({sha256:sha(bytes),reopened:sha(saved),
  verifiedAttachment:sha(beforeAsset),observed},null,2)+'\n');
