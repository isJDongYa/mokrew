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
import { installed, treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {join,resolve} from 'node:path';
import {readFileSync as read,writeFileSync as write} from 'node:fs';
import {createHash} from 'node:crypto';
import {unzipSync,strFromU8} from 'fflate';
const { create } = await installed('growth.document.docx/dist/format.js');
const folder=resolve(process.argv[2]),receipt=JSON.parse(read(join(folder,'session.json')));
const sha=b=>createHash('sha256').update(b).digest('hex');
const {build,name,original,steps}=receipt;
assert.equal(sha(read(treeLock)),build);
const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx',name);
assert.equal(sha(read(source)),original);
const path=join(folder,name),bytes=read(path);
assert.equal(sha(bytes),steps.at(-1).output);
const parts=unzipSync(bytes),body=strFromU8(parts['word/document.xml']),notes=strFromU8(parts['word/footnotes.xml']);
assert.equal((body.match(/<w:footnoteReference\b[^>]*?w:id="1"/gu)??[]).length,1);
assert.equal((notes.match(/<w:footnote\b[^>]*?w:id="1"/gu)??[]).length,1);
const provider=create(),id='cold';
await provider.open({id,name,path,bytes,history:[],cursor:0,cleanCursor:0,isolatedRead:true});
try{
  const s=provider.get(id).native;
  const query=async query=>(await provider.project(id,{view:'word-agent-ast',selector:{scope:'search',query,storyId:'*'}})).word.items;
  const [hit]=await query('Part1019');
  assert.equal(hit.storyKind,'footnote');
  assert.equal((await query('Final'))[0].paragraphId,'word:para:71000007');
  const command={kind:'word.updateNote',noteType:'footnote',noteId:'1',text:'Part1020'};
  assert.ok(s.apply(command).changed);
  assert.equal((await query('Part1020')).length,1);
  assert.equal((await query('Part1019')).length,0);
  const next=s.serialize();
  assert.ok(s.undo());assert.equal((await query('Part1019')).length,1);
  assert.ok(s.redo());assert.equal(sha(s.serialize()),sha(next));
  write(join(folder,'next.docx'),next);
  write(join(folder,'cold.json'),JSON.stringify({build,original,output:sha(bytes),hit,command,next:sha(next)},null,2));
  console.log('verified',name);
}finally{provider.close(id)}
