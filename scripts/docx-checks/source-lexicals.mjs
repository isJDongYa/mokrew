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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'source-lexicals');
import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const { RunningTree }=await installed('tree/dist/startup.js');
const filenames=['docx-95-strict-web-handover.docx','docx-95-transitional-print-handover.docx','docx-95-strict-invalid-lexicals.docx'];
const note='Review stamp applied without changing the source display options.';
const patterns=[/<w:rPr>[\s\S]*?<\/w:rPr>/gu,/<w:tblW\b[^>]*\/>/gu,/<w:pg(Sz|Mar)\b[^>]*\/>/gu];

test('DOCX-P181 DOCX-P239 honor the source view and constrained Strict and Transitional primitives after native save',async()=>{
  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-95-')));
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'default');
  const runtime=new RunningTree(join(root,'state'));
  try {
    const ws=await runtime.dispatch('workspace.add',{ path:root,name:'Source lexical choices' });
    const call=(action,args)=>runtime.dispatch(action,{ workspace:ws.id,homeWorkspace:ws.id,...args });
    const preview=async(id,view)=>(await call('document.preview',{id,view})).content;
    for (const [index,name] of filenames.entries()) {
      const invalid=index===2, transitional=index===1;
      const path=join(root,name);
      copyFileSync(join(fixtures,name),path);
      const source=unzipSync(readFileSync(path));
      const check=async id=>{
        const report=await preview(id,'word-schema-validation');
        assert.equal(report.family,transitional?'transitional':'strict');
        if (invalid) {
          assert.equal(report.invalidParts,2,JSON.stringify(report));
          for (const token of ['1e2','1e4','601%','2500','4166','3e0','000000']) {
            assert.ok(report.issues.some(issue=>JSON.stringify(issue).includes(token)),JSON.stringify(report));
          }
        } else assert.equal(report.invalidParts,0,JSON.stringify(report));
        const {word}=await preview(id);
        assert.equal(word.settings.view.mode,index===0?'web':'print');
        const specimen=word.blocks.find(block=>block.text==='Calibrated specimen').runs[0];
        assert.deepEqual([specimen.bold,specimen.italic,specimen.fontSize,specimen.scaling,specimen.color],
          invalid?[undefined,false,undefined,undefined,undefined]:[true,false,16,125,'#416693']);
        const visibility=word.blocks.find(block=>block.text.startsWith('Public log entry')).runs.map(run=>[run.hidden,run.webHidden]);
        assert.deepEqual(visibility,[[undefined,undefined],[true,undefined],[undefined,true],[false,false],[true,undefined],[false,undefined]]);
        const [proportional,absolute]=word.blocks.filter(block=>block.type==='table');
        assert.deepEqual(proportional.width,invalid?undefined:{type:'percent',value:62.5});
        assert.deepEqual(absolute.width,{type:'points',value:216});
        const {margins,width,columns}=word.pageLayout;
        assert.deepEqual([margins.top,margins.bottom,margins.left,width,columns.count,columns.separator],[72,-6,72,invalid?595.3:612,1,false]);
        assert.equal(word.blocks.find(block=>block.text.startsWith('Set during calibration')).paragraphFormat.lineSpacing,18);
        assert.equal(word.fonts[0].panose1,invalid?undefined:'020B0604020202020204');
      };
      const id=(await call('document.open',{path})).id;
      await check(id);
      if (invalid) {
        await call('document.discard',{id});
        continue;
      }
      await call('document.mode',{id,edit:true});
      await call('document.command',{id,command:{kind:'word.insertParagraph',text:note}});
      await call('document.save',{id});
      const packed=unzipSync(readFileSync(path));
      assert.deepEqual(Object.keys(source).filter(part=>!Buffer.from(source[part]).equals(Buffer.from(packed[part]))),['word/document.xml']);
      const before=Buffer.from(source['word/document.xml']).toString();
      const after=Buffer.from(packed['word/document.xml']).toString();
      for (const pattern of patterns) assert.deepEqual(after.match(pattern),before.match(pattern));
      await call('document.discard',{id});
      const reopened=(await call('document.open',{path})).id;
      await check(reopened);
      assert.ok((await preview(reopened)).word.blocks.some(block=>block.text===note));
      await call('document.discard',{id:reopened});
      mkdirSync(output,{recursive:true});
      copyFileSync(path,join(output,name.replace('.docx','-native-reopened.docx')));
    }
  } finally {
    await runtime.close();
    rmSync(root,{recursive:true,force:true});
  }
});
