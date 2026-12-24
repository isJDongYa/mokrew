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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {spawn} from 'node:child_process';
import {readFileSync,writeFileSync,mkdirSync,existsSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';
const { create: createPdf } = await installed('growth.document.pdf/dist/format.js');
const { create: createDocx } = await installed('growth.document.docx/dist/format.js');
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { convertPdfToDocx } = await installed('growth.documents/dist/pdfDocxConversion.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {verifyFlow,sha,pdfSample} from '../docx-pdf-fixtures.mjs';

const [, ,root,printed,folder]=process.argv;
assert.ok(root&&printed&&folder,'Provide the fixture root, D008 six-page print and a new output directory');
const out=resolve(folder);
mkdirSync(out);
const source=readFileSync(printed);
const pdf=createPdf({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const target=createDocx(),signal=new AbortController().signal;
const checks=[];
for(const [id,bytes] of [['handbook',source],...['tables','text','scan'].map(k=>[k,pdfSample(k,root)])]){
  const input=sha(bytes);
  await pdf.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
  try {
    const run=async(label,pages,mode='flow',transform)=>{
      const name=label+'.docx';
      const reader=transform?{
        project:async(...args)=>transform(structuredClone(await pdf.project(...args)),args[1]),
        asset:(...a)=>pdf.asset(...a),render:(...a)=>pdf.render(...a),
      }:pdf;
      const result=await convertPdfToDocx(reader,id,target,createBlankDocx(),name,pages,signal,mode);
      const {bytes,report,word}=result;
      const path=join(out,name);writeFileSync(path,bytes,{flag:'wx'});
      const copy=open(name,readFileSync(path));
      try {
        const cold=copy.ast().word;
        if(label==='body'){
          assert.deepEqual(report.inferredTables,[{page:3,rows:9,columns:4,empty:2}]);
          assert.deepEqual([report.tables,report.cells,report.pictures,report.missingText.length],[1,36,1,0]);
          const proof=verifyFlow(cold);assert.deepEqual(verifyFlow(word),proof);
          assert.equal(result.images.length,1);assert.ok(result.images[0].asset.bytes.length>100);
          const first=cold.blocks.find(p=>p.type==='paragraph' && p.text==='数据核对');
          copy.apply({kind:'word.setParagraph',paragraphId:first.id,runs:[{text:'校对 '+first.text}]});
          const fresh=open(name,copy.save());
          try {
            assert.ok(fresh.ast().word.blocks.some(p=>p.text==='校对 数据核对'));
            assert.equal(fresh.state().format,'docx');
          }finally{fresh.close()}
          assert.ok(copy.undo());assert.deepEqual(verifyFlow(copy.ast().word),proof);assert.ok(copy.redo());
        }
        assert.equal(copy.state().format,'docx');
      } finally {copy.close()}
      checks.push({label,pages,input,output:sha(bytes),report});
      return result;
    };
    if(id==='handbook'){
      const full=await pdf.project(id,{view:'pdf-output-input',pageLimit:0},signal);
      assert.equal(full.pageCount,6);
      await run('body',[3,4]);
      const fixed=await run('fixed',[3,4],'fixed');
      assert.deepEqual([fixed.report.tables,fixed.report.paragraphs,fixed.report.pictures],[0,0,2]);
      await assert.rejects(run('out-of-range',[7]),/页码/u);
      const plain=await run('outside',[2]);
      assert.equal(plain.report.tables,0);
      for(const label of ['incomplete','no-rules','warning','missing-column','transparent']){
        const result=await run(label,[3],'flow',(result,req)=>{
          if(req.view==='pdf-output-input'&&req.page===3){
            const page=result.pages[0];
            const rules=page.renderOps.filter(op=>op.type==='rectangle'&&op.width>10&&op.height===1);
            assert.equal(rules.length,12);
            if(label==='incomplete')rules[4].height=0;
            if(label==='no-rules')for(const op of rules)op.height=0;
            if(label==='transparent')for(const op of page.renderOps)if(op.type==='setGraphicsAlpha')op.fillAlpha=0;
          }
          if(req.view==='text'){
            const row=result.pages[0];
            if(label==='warning')row.tableWarnings=[{id:'ambiguous',code:'conflict'}];
            if(label==='missing-column')row.paragraphs=row.paragraphs.filter(b=>b.text!=='站点');
          }
          return result;
        });
        assert.equal(result.report.tables,0,label);
        assert.deepEqual(result.report.inferredTables,[]);
        assert.ok(result.word.blocks.some(b=>b.text==='NB-002'));
      }
    }else if(id==='tables'){
      const {report}=await run(id,[1]);
      assert.deepEqual([report.tables,report.cells,report.paragraphs,report.inferredTables],[2,18,3,[]]);
    }else if(id==='text'){
      const {report}=await run(id,[1,2]);
      assert.deepEqual([report.headings,report.paragraphs,report.inferred,report.tables],[2,7,[2],0]);
    }else{
      const {report}=await run(id,[1,2,3]);
      assert.deepEqual(report.rasterized.map(item=>item.page),[1,2]);
      assert.equal(report.pictures,3);assert.equal(report.missingText.length,2);
    }
    assert.equal(sha(bytes),input);
  }finally{pdf.close(id)}
}
assert.deepEqual(readFileSync(printed),source);
writeFileSync(join(out,'results.json'),JSON.stringify(checks,null,2),{flag:'wx'});
console.log(checks.map(c=>[c.label,c.report.paragraphs,c.report.tables,c.report.cells,c.report.pictures]));
