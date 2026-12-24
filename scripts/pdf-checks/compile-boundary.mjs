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
import {copyFileSync, readFileSync, writeFileSync} from 'node:fs';
import {Session} from 'node:inspector/promises';
import {join} from 'node:path';
import {test} from 'node:test';
import {buildId} from '../document-check.mjs';
import {sessionFixtures} from '../check-pdf-session-desktop.mjs';
import {out, sample, save, setup, sha} from './support/runtime.mjs';

const counters=['parsePdfDocumentModel','parsePdfDocumentAst','compilePdfDocumentAst',
  'createPdfIncrementalUpdate','compilePdfFullCopy','rewritePdfDocument'];

// Observe the actual installed engine, including the shared incremental writer.
test('PDF edits and history do not reparse or compile until save', async () => {
  const [name] = sessionFixtures;
  const source = sample(name);
  const report = {build:buildId(), original:sha(source), steps:[]};
  await setup(async ({project, send, tool}) => {
    const file = join(project, name);
    writeFileSync(file, source);
    const profiler = new Session();
    async function checkpoint(phase, info) {
      const {result} = await profiler.post('Profiler.takePreciseCoverage');
      const calls = Object.fromEntries(counters.map(n => [n, 0]));
      for (const script of result) {
        if (!script.url.includes('/pdfRuntime/document/') && !script.url.includes('/pdf/document/')) continue;
        for (const method of script.functions) {
          if (counters.includes(method.functionName)) calls[method.functionName] += method.ranges[0].count;
        }
      }
      report.steps.push({phase, ...info, calls, file:sha(readFileSync(file))});
      save('coverage', report);
      return calls;
    }
    profiler.connect();
    try {
      await profiler.post('Profiler.enable');
      await profiler.post('Profiler.startPreciseCoverage', {callCount:true, detailed:false});
      const open = () => send('document.open', {path:file, editor:true});
      let {id} = await open();
      const call = (name, args={}) => send('document.'+name, {id,...args});
      const status=()=>call('status');
      const read=async expected=>{
        const {content, document} = await tool('document_read', {id, pdf:{scope:'text', page:1}});
        const [item,control]=content.items;
        assert.equal(item.text,expected);
        assert.match(control.text,/CONTROL.*Native page text/u);
        assert.equal(document.revision,(await status()).revision);
        return {text:item.text,target:item.editTarget,revision:document.revision};
      };
      await call('mode',{edit:true});
      let active=await read('ALPHA 417');
      const loaded=await checkpoint('open',active);
      assert.ok(loaded.parsePdfDocumentModel>0);
      for (const [op,expected] of [['input-1','ALPHA 4172'],['input-2','ALPHA 41723'],
          ['input-3','ALPHA 417234'],['undo','ALPHA 41723'],['redo','ALPHA 417234']]) {
        const body=op.startsWith('input')?{command:{kind:'pdf.replaceText',pageNumber:1,
          target:active.target,text:expected}}:{direction:op};
        await call('command',{...body,revision:active.revision});
        const before=await status();
        active=await read(expected);
        assert.deepEqual(await read(expected),active);
        assert.deepEqual(await status(),before);
        const calls=await checkpoint(op,{...active,historyNode:before.historyNode,cursor:before.cursor});
        assert.ok(Object.values(calls).every(v=>v===0),op);
        assert.equal(sha(readFileSync(file)),report.original);
      }
      await call('save');
      assert.equal((await status()).dirty,false);
      const compiled=await checkpoint('save',{version:(await status()).version});
      assert.ok(compiled.compilePdfDocumentAst>0 && compiled.createPdfIncrementalUpdate>0);
      assert.equal(compiled.rewritePdfDocument,0);
      assert.notEqual(sha(readFileSync(file)),report.original);
      assert.deepEqual(readFileSync(file).subarray(0,source.length),source);
      const startxref=bytes=>{
        const match=bytes.toString('latin1').match(/startxref\s+(\d+)\s+%%EOF\s*$/u);
        assert.ok(match);
        const offset=Number(match[1]);
        assert.equal(bytes.subarray(offset,offset+4).toString(),'xref');
        return offset;
      };
      let previous=source;
      const versions=['ALPHA 417234','ALPHA 417235','ALPHA 417236'];
      for (const [index,text] of versions.entries()) {
        if (index>0) {
          await call('mode',{edit:true});
          const base=await read(versions[index-1]);
          await call('command',{revision:base.revision,command:{kind:'pdf.replaceText',
            pageNumber:1,target:base.target,text}});
          await call('save');
        }
        const bytes=readFileSync(file);
        assert.deepEqual(bytes.subarray(0,previous.length),previous);
        const offset=startxref(bytes);
        const trailer=bytes.toString('latin1',offset);
        const prior=Number(trailer.match(/\/Prev\s+(\d+)/u)?.[1]);
        assert.equal(prior,startxref(previous));
        const xref=trailer.match(/^xref\s+0 1\s+0000000000 65535 f\s+8 1\s+(\d{10}) 00000 n\s+trailer/u);
        assert.ok(xref);
        const objectOffset=Number(xref[1]);
        assert.ok(objectOffset>=previous.length && objectOffset<offset);
        assert.equal(bytes.toString('latin1',objectOffset,objectOffset+7),'8 0 obj');
        const version='v'+(index+1)+'.pdf';
        copyFileSync(file,join(project,version));
        copyFileSync(file,join(out,version));
        await call('discard');
        ({id}=await open());
        const item=await read(text);
        assert.equal(item.target.streamObjectNumber,8);
        assert.equal(item.target.streamGenerationNumber,0);
        const reopened=await checkpoint('reopen',{...item,version,prior,offset,objectOffset});
        assert.ok(reopened.parsePdfDocumentModel>0);
        previous=bytes;
      }
      // Reopen historical copies after the newer object 8 has already been loaded.
      for (const index of [1,0,2]) {
        await call('discard');
        const version='v'+(index+1)+'.pdf';
        ({id}=await send('document.open',{path:join(project,version)}));
        const item=await read(versions[index]);
        await checkpoint('historical',{...item,version,sha:sha(readFileSync(join(project,version)))});
      }
      assert.equal(sha(sample(name)),report.original);
    } finally {
      profiler.disconnect();
    }
  });
});
