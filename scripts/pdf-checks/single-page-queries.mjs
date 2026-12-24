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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { observeEngine } from './support/observe-engine.mjs';

const probes=['parsePdfDocumentModel','compilePdfDocumentAst','interpretPdfPage','decodeContentAst',
  'createDocumentSnapshot','decodePdfStreamDataWithDiagnostics'];
let current={};
const observe=(key,item)=>{(current[key]??=[]).push(item)};
const samples=[
  ['pdf-50-canal-native-links-bookmarks-and-text.pdf',1,'RED','RED TIDE','EDIT'],
  ['pdf-07-long-document-search.pdf',1,'Observation','Observation log','Report'],
  ['pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf',731,'0731','Parcel 0731','0732'],
];
const run=async invoke=>{
  current={};
  const value=await invoke();
  return {value,record:current};
};
test('PDF-K-172/211/212/215 a single page query and local edits do not compile, parse or draw the rest of the book',()=>
  observeEngine(probes,observe,async matched=>{
    const { out, sample, sha, save, engine, read, compile }=await import('./support/runtime.mjs');
    const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
    const {createPdfPreviewDocumentSourceFromAst:preview}=await engine('pdfEngine');
    const records=[];
    try {
      assert.deepEqual(matched,new Set(probes));
      for (const [name,page,token,needle,replacement] of samples) {
        const bytes=sample(name);
        const opened=await run(()=>open(name,bytes)),s=opened.value;
        const query=term=>read(s.ast(),{scope:'search',page,query:term});
        const entry={name,page,bytes:bytes.length,source:sha(bytes),pages:s.ast().pages.length,open:opened.record,iterations:[]};
        records.push(entry);
        const first=await run(()=>query(needle));
        entry.first=first.record;
        assert.equal(first.value.items.length,1);
        assert.deepEqual(first.record.interpretPdfPage,[page]);
        assert.equal(first.record.createDocumentSnapshot,undefined);
        const firstPage=s.ast().pages[page-1];
        const refs=s.ast().model.resolve(firstPage.dict.entries.Contents);
        const sources=(Array.isArray(refs)?refs:[firstPage.dict.entries.Contents]).map(o=>'pdf:content:'+o.objectNumber+':'+o.generationNumber+':');
        for (const [id] of first.record.decodeContentAst??[]) assert.ok(sources.some(key=>id.startsWith(key)),id);
        if (entry.pages===1000) {
          assert.equal((opened.record.decodeContentAst??[]).length,0);
          assert.equal(first.record.decodeContentAst.length,1);
        }
        let term=token;
        for(let i=0;i<10;i++) {
          const current=await run(()=>query(term));
          const part=current.value.items[0].parts[0];
          const next=replacement+i;
          const change=await run(()=>s.apply({operation:'replaceText',pageNumber:page,target:part.editTarget,
            replacements:[{start:part.start,end:part.end,text:next}]}));
          assert.equal(change.value.changed,true);
          const readback=await run(()=>query(next));
          assert.equal(readback.value.items.length,1);
          const active=s.ast();
          const view=await run(()=>preview(name,active).createPreviewSnapshot(String,{pageOffset:page-1,pageLimit:1,textGeometry:'layout'}));
          assert.ok(view.value.pages[0].textItems.some(t=>t.text.includes(next)));
          const evidence={lookup:current.record,edit:change.record,read:readback.record,render:view.record};
          for(const record of Object.values(evidence)) {
            assert.equal(record.compilePdfDocumentAst,undefined);
            assert.equal(record.parsePdfDocumentModel,undefined);
            assert.ok((record.interpretPdfPage??[]).every(n=>n===page));
            for (const [id] of record.decodeContentAst??[]) assert.ok(sources.some(key=>id.startsWith(key)),id);
          }
          entry.iterations.push(evidence);
          term=next;
        }

        const saved=await run(()=>compile(s.ast()));
        assert.deepEqual(saved.record.compilePdfDocumentAst,[s.ast().revision]);
        assert.deepEqual(saved.value.subarray(0,bytes.length),bytes);
        entry.output={revision:s.ast().revision,sha256:sha(saved.value),bytes:saved.value.length,...saved.record};
        const file=join(out,name);
        writeFileSync(file,saved.value);
        const restarted=open(name,readFileSync(file));
        assert.equal(read(restarted.ast(),{scope:'search',page,query:term}).items.length,1);
        assert.equal(sha(sample(name)),entry.source);
        restarted.close();s.close();

      }
    } finally {
      save('locality',records);
    }
  },true));
