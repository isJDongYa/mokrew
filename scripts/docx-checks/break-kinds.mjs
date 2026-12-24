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
import { installed, tree, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'break-kinds');
// Distinguish a hard page-break run from a paragraph's pageBreakBefore flag.
// Compare per-position ownership before and after a native paragraph insertion.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {createHash} from 'node:crypto';
import { join } from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const dir=checkFiles.output;
const fixtures=checkFiles.fixtures;
const sha=b=>createHash('sha256').update(b).digest('hex');
const build=sha(readFileSync(join(tree, 'tree-lock.json')));
mkdirSync(dir,{recursive:true});
function inspect(doc) {
  const blocks=doc.ast().word.blocks;
  const runs=[],paragraphs=[];
  for(const [i,block] of blocks.entries()){
    if (block.type!=='paragraph') continue;
    if (block.paragraphFormat?.pageBreakBefore) paragraphs.push({i,text:block.text});
    for(const [index,run] of block.runs.entries()) {
      if (run.break?.kind==='page') {
        assert.equal(run.break.source,'br');
        runs.push({i,index,text:block.text,next:blocks[i+1]?.text});
      }
    }
  }
  return {blocks:blocks.length,runs,paragraphs};
}
const shifted=x=>({...x,i:x.i+1});
function physical(bytes) {
  const xml=strFromU8(unzipSync(bytes)['word/document.xml']);
  return {runs:[...xml.matchAll(/<w:br\b[^>]*w:type="page"/gu)].length,
    paragraphs:[...xml.matchAll(/<w:pageBreakBefore\b[^>]*>/gu)].filter(([line])=>!/w:val="(?:0|false|off)"/u.test(line)).length};
}
for (const [name,hard,before] of [['arch07-round2-4276a040387b.docx',29,0],['arch07-flow-d0660ee7.docx',0,6]]) {
  const file=join(fixtures,name);
  const original=readFileSync(file);
  const doc=open(name,original);
  const baseline=inspect(doc);
  assert.deepEqual(physical(original),{runs:hard,paragraphs:before});
  assert.equal(baseline.runs.length,hard);
  assert.equal(baseline.paragraphs.length,before);
  const command={kind:'word.insertParagraph',position:'before',afterParagraphId:doc.ast().word.blocks[0].id,text:''};
  doc.apply(command);
  const updated=inspect(doc);
  assert.deepEqual(updated,{blocks:baseline.blocks+1,runs:baseline.runs.map(shifted),paragraphs:baseline.paragraphs.map(shifted)});
  assert.ok(doc.undo());
  assert.deepEqual(inspect(doc),baseline);
  assert.ok(doc.redo());
  assert.deepEqual(inspect(doc),updated);
  const target=join(dir,name);
  writeFileSync(target,doc.serialize());
  doc.close();
  const bytes=readFileSync(target);
  assert.deepEqual(physical(bytes),physical(original));
  const reopened=open(name,bytes);
  assert.deepEqual(inspect(reopened),updated);
  reopened.close();
  assert.equal(sha(readFileSync(file)),sha(original));
  const report={name,build,input:sha(original),output:sha(bytes),command,baseline,updated,physical:physical(bytes)};
  writeFileSync(target+'.json',JSON.stringify(report,null,2)+'\n');
  console.log(name,hard,before,updated.blocks);
}
