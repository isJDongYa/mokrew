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
import { buildId, installed } from '../document-check.mjs';
// X-059, X-238, X-298. Compare authored and defaulted XML separately.
// This checks the document model, not a proofing service or a rendered page.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {editionInputs,readSource,sha} from '../docx-edition-inputs.mjs';
const [dir,out]=process.argv.slice(2);
const donor=readSource(dir),rows=[];
const attrs={grid:['docGrid','charSpace'],spacing:['spacing','beforeAutospacing','afterAutospacing'],nlCheck:['activeWritingStyle','nlCheck']};
for(const row of editionInputs(donor)){
  const [type,value]=row.label.split('-');
  if(!attrs[type]||!['none','0','1','true','false'].includes(value))continue;
  const [name,...keys]=attrs[type];
  const inspect=ast=>{
    const find=n=>n.name?.localName===name?n:n.children?.map(find).find(Boolean);
    const node=find(ast.xmlParts.find(p=>p.path===row.target).tree);
    const stored=keys.map(key=>node.attributes.find(a=>a.name.localName===key)?.value??null);
    assert.deepEqual(stored,keys.map(()=>value==='none'?null:value));
    const defined=stored.map(v=>type==='grid'?Number(v??0):['1','true'].includes(v));
    if(type==='grid'){
      const grid=ast.word.sections[0].pageLayout.grid;
      assert.deepEqual(grid.characterSpace??0,defined[0]);
      assert.equal(grid.characterSpace===undefined,value==='none');
    }
    if(type==='spacing'){
      const paragraph=ast.word.blocks[0];
      assert.deepEqual([paragraph.paragraphFormat?.spaceBeforeAuto??false,paragraph.paragraphFormat?.spaceAfterAuto??false],defined);
    }
    return {stored,defined};
  };
  const s=open('default.docx',row.bytes);
  try{
    const before=inspect(s.ast());
    assert.ok(s.apply({kind:'word.insertParagraph',text:'Proof'}).changed);
    assert.ok(s.undo());assert.ok(s.redo());
    const bytes=s.serialize(),cold=open('after.docx',bytes);
    try{
      assert.deepEqual(inspect(cold.ast()),before);
      rows.push({family:row.family,label:row.label,part:row.target,before,package:sha(row.bytes),saved:sha(bytes)});
    }finally{cold.close()}
  }finally{s.close()}
}
assert.ok(rows.length>=12);
writeFileSync(join(out,'defaults.json'),JSON.stringify({build:buildId(),source:sha(donor),rows},null,2)+'\n');
