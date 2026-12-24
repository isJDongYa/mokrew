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
// AB-01. Follow the actual tool protocol on private, byte-identical copies.
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { withAgentWorkspace, readToolResult } from '../document-agent-fixture.mjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { nativeHandoffFixtures } from '../pptx-handoff-fixtures.mjs';
import { basicCases } from '../pptx-handoff-basic.mjs';
import { pageCases, designCases, importCases } from '../pptx-handoff-pages.mjs';
import { mediaCases, linkedCases } from '../pptx-handoff-media.mjs';
import { smartCases } from '../pptx-handoff-smart.mjs';
import { textCases } from '../pptx-handoff-text.mjs';
import { referenceCases } from '../pptx-handoff-references.mjs';
import { gridCases } from '../pptx-handoff-grid.mjs';
import { shapeCases, themeCases } from '../pptx-handoff-shapes.mjs';
import { decks } from './support/deck.mjs';

const { read, output, build }=decks('agent-unedited-saves');
// Several editing cases share the same original. Exercise each unedited
// package once, retaining every case name in its receipt.
const inputs=new Map();
for(const group of [nativeHandoffFixtures,basicCases,pageCases,designCases,importCases,mediaCases,linkedCases,
  smartCases,textCases,referenceCases,gridCases,shapeCases,themeCases]) {
  for(const [code,file] of Object.entries(group)) {
    if(!inputs.has(file)) inputs.set(file,[]);
    inputs.get(file).push(code);
  }
}
assert.ok(inputs.size>=97);

await withAgentWorkspace(output,async (project,engine)=>{
  for(const [file,codes] of inputs) await test('AB-01 '+codes.join(', ')+' reads the same slides after save as',async()=>{
    const original=read(file);
    const stages=[];
    const root=join(project,codes[0]);
    mkdirSync(root);
    const input=join(root,'input.pptx'),copy=join(root,'copy.pptx');
    writeFileSync(input,original,{flag:'wx'});
    const {id:workspace}=await engine.dispatch('workspace.add',{path:root});
    async function visit(path,saveAs=false) {
      const {id}=await engine.dispatch('document.open',{workspace,path});
      const invoke=(name,args)=>readToolResult(engine,workspace,name,{id,...args});
      let snapshot,revision,count;
      const pages=[];
      do {
        const pptx={scope:'slides',detail:true,offset:pages.length,limit:20};
        if(snapshot) pptx.snapshot=snapshot;
        const result=await invoke('document_read',{pptx});
        assert.equal(result.document.id,id);
        assert.equal(result.document.readSource,'live');
        snapshot??=result.content.snapshot;
        revision??=result.document.revision;
        const {slides}=result.content.pptx;
        count??=slides.total;
        assert.ok(snapshot&&Number.isSafeInteger(count)&&count>0);
        assert.equal(result.content.snapshot,snapshot);
        assert.equal(result.document.revision,revision);
        assert.equal(slides.total,count);
        assert.ok(slides.items.length>0&&slides.items.length<=20);
        for(const page of slides.items) {
          assert.ok(page.slideId);
          pages.push(page);
        }
      } while(pages.length<count);
      assert.equal(pages.length,count);
      assert.equal(new Set(pages.map(page=>page.slideId)).size,count);
      assert.equal(revision,0);
      if(saveAs) await invoke('document_save',{revision,path:copy});
      await engine.dispatch('document.discard',{id});
      assert.deepEqual(readFileSync(input),original);
      stages.push({revision,count,digest:sha256(JSON.stringify(pages)),file:sha256(readFileSync(path))});
      return pages;
    }
    const before=await visit(input);
    assert.deepEqual(await visit(input,true),before);
    assert.deepEqual(await visit(copy),before);
    assert.deepEqual(readFileSync(copy),original);
    assert.deepEqual(read(file),original);
    assert.deepEqual(stages[0],stages[1]);
    assert.deepEqual(stages[1],stages[2]);
    const receipt={build,file,codes,input:sha256(original),stages};
    writeFileSync(join(output,codes[0]+'.json'),JSON.stringify(receipt,null,2));
  });
});
