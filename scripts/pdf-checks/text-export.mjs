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
import { authorOcrSample, ocrSampleName } from './support/ocr-sample.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setup, out, sample, save, sha } from './support/runtime.mjs';

const samples=['pdf-core-mokrew-k102-fragments-20261214-a62c.pdf',ocrSampleName,
  'pdf-84-tagged-and-ruled-table-conversion.pdf','pdf-88-tagged-and-inferred-word-conversion.pdf',
  'pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf','pdf-20-scanned-registration-and-ocr.pdf'];
test('PDF-K-202 structured and plain output agree on line breaks, OCR, source glyphs, columns and coverage',()=>setup(async({open,send,query})=>{
  const records=[];
  for(const [index,name] of samples.entries()){
    const original = sample(name);
    const source = name === ocrSampleName ? authorOcrSample(original) : original;
    const {id,path}=await open(name,source);
    const get=async(textFormat,pageNumbers)=>send('document.preview',{id,view:'text',textFormat,pageNumbers});
    const {content,pdfOutput}=await get('structured');
    const dest=join(out,'page-'+index+'.json');
    writeFileSync(dest,JSON.stringify(content),{flag:'wx'});
    const bytes=readFileSync(dest);
    const report=JSON.parse(bytes);
    assert.equal(pdfOutput.origin.ast.documentId,report.documentId);
    assert.equal(pdfOutput.origin.ast.revision,report.revision);
    const plain=(await get('plain')).content;
    assert.deepEqual(plain.pages.map(p=>p.text),report.pages.map(p=>p.text));
    for(const page of report.pages)for(const span of page.spans){
      assert.equal(page.text.slice(span.start,span.end),span.text);
      assert.equal(span.selection?.revision??report.revision,report.revision);
      if(span.glyphs?.length){
        assert.equal(span.glyphs.at(-1).end,span.text.length);
        assert.ok(span.glyphs[0].origin?.length===2);
      }
    }
    if(index===0){
      assert.equal(report.complete,false);
      assert.deepEqual(report.skipped.map(p=>p.page),[5]);
      assert.match(report.skipped[0].reason,/UnregisteredLocalFilter/);
      assert.equal(report.pages.at(-1).empty,true);
      const page=report.pages.find(p=>p.page===6);
      assert.equal(page.text,'L1\nL2\nL3\nR1\nR2\nR3');
      assert.deepEqual(page.spans.map(r=>r.readingColumn),[1,1,1,2,2,2]);
      assert.equal(page.spans[3].separatorBefore,'\n');
      assert.deepEqual(report.pages.slice(0,4).map(p=>p.text),Array(4).fill('CANAL 42'));
      for(const part of report.pages[1].paragraphs[0].parts){
        const native=await query(id,'node',{nodeId:part.selection.nodeId});
        assert.equal(native.node.operands[0],part.text);
      }
      const selected=(await get('structured',[2,6])).content;
      assert.equal(selected.complete,true);
      assert.deepEqual(selected.selected,[2,6]);
      await assert.rejects(get('structured',[0]),/页码/);
    }
    if(index===1){
      assert.deepEqual(report.pages[1].spans.filter(r=>r.sourceType.startsWith('ocr')).map(r=>[r.text,r.sourceType]),
        [['HIDDEN OCR TOKEN-27','ocr-hidden'],['EDITABLE OCR TOKEN-27','ocr-editable'],['PUBLIC OCR LINE RETAINED-27','ocr-hidden']]);
    }
    if(index===2){
      const cells=report.pages[0].cells;
      assert.equal(cells.length,18);
      assert.deepEqual([...new Set(cells.map(cell=>cell.evidence))].sort(),['ruled','structure']);
      assert.equal(cells[0].columnSpan,3);
      assert.ok(cells[0].parts[0].selection.nodeId);
    }
    if(index===3){
      assert.equal(report.pages[0].paragraphs[0].role,'H1');
      assert.ok(report.unresolved[0].issues.some(r=>r.code==='no-direct-glyph-map'));
    }
    if(index===4)assert.ok(report.pages[3].cells.some(c=>c.text==='Lower deck\nKeep dry'));
    if(index===5)assert.deepEqual(report.unresolved.filter(p=>p.issues.some(r=>r.code==='image-without-text')).map(p=>p.page),[1,2]);
    assert.deepEqual(readFileSync(path),source);
    assert.deepEqual(sample(name),original);
    records.push({name,source:sha(source),output:sha(bytes),complete:report.complete,skipped:report.skipped,unresolved:report.unresolved});
  }
  save('report',{records});
}));
