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
import { documentCheck, installed } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'history-window');
// The normal desktop adapter must retain the journal position even when a
// restored journal has more redo steps than the native history can hold.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
const { create } = await installed('growth.document.docx/dist/format.js');

const name='docx-58-cedar-well-keyboard-history.docx';
const path=join(checkFiles.fixtures,name);
const out=checkFiles.output;

const sha=b=>createHash('sha256').update(b).digest('hex');
const bytes=readFileSync(path),source=sha(bytes),adapter=create(),id='history-window';
const report={name,source,events:[]};
const read=async selector=>(await adapter.project(id,{view:'word-agent-ast',selector})).word;
const load=(history,cursor)=>adapter.open({id,name,path,bytes,history,cursor,cleanCursor:0,revision:history.length});
await load([],0);
const paragraphId=(await read({scope:'body',limit:4})).items.find(b=>b.type==='paragraph').id;
const text=async ()=>(await read({scope:'paragraph',id:paragraphId})).text;
const before=await text();
assert.ok(before.length>1);
const set=letter=>({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:1,text:letter});
const history=Array.from({length:105},(_,i)=>set(String.fromCharCode(97+i%26)));
assert.notEqual(before[0],history[0].text);
const verify=async(index,undo,redo,discarded,letter=history[index-1].text)=>{
  const position=adapter.historyInfo(id);
  assert.deepEqual(position,{undo,redo,discarded});
  const value=await text();
  assert.equal(value,letter+before.slice(1));
  report.events.push({index,position,value});
};
adapter.close(id);
await load(history,2);
await verify(2,2,103,0);
assert.ok(adapter.redo(id));await verify(3,3,102,0);
assert.ok(adapter.undo(id));await verify(2,2,103,0);
adapter.apply(id,set('Z'));
assert.equal(adapter.redo(id),false);await verify(3,3,0,0,'Z');
adapter.close(id);
await load(history,105);
await verify(105,100,0,5);
for(let i=0;i<100;i++)assert.ok(adapter.undo(id));
assert.equal(adapter.undo(id),false);
await verify(5,0,100,5);
assert.ok(adapter.redo(id));await verify(6,1,99,5);
const saved=await adapter.serialize(id,false);
adapter.close(id);
await adapter.open({id,name,path,bytes:saved,history:[],cursor:0,cleanCursor:0,revision:0});
assert.equal(await text(),history[5].text+before.slice(1));
assert.equal(sha(readFileSync(path)),source);
adapter.close(id);
writeFileSync(join(out,'retained.docx'),saved);
writeFileSync(join(out,'window.json'),JSON.stringify({...report,saved:sha(saved)},null,2)+'\n');
console.log('DOCX retained 100 snapshots, recovered the requested cursor and branched out of deferred redo.');
