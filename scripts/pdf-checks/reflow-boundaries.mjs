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
import { environmentBonds } from './support/raster.mjs';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { engine, out, read, sample, sha, save } from './support/runtime.mjs';

const name='pdf-core-mokrew-k099-text-clearance-20261214-ba49.pdf';
const {previewPdfDocumentAstCommand:preview,createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {planPdfTextStyle:plan}=await engine('editing/pdfTextStyleEditing');
const rows=ast=>read(ast,{scope:'text',page:1,order:'drawing',glyphDetails:true}).items;
const source=sample(name);
const report={name,source:sha(source),checks:[]};
for(const [key,obstacle]of Object.entries({AA:'相邻文字',BB:'矢量图形',CC:'矢量图形',DD:'图片',EE:'页面边界',FF:'批注或表单域'})){
  const doc=open(name,source),original=doc.ast();
  const before=rows(original);
  const anchor=before.find(r=>r.text===key),index=before.indexOf(anchor);
  const command=(text,overrides={})=>({kind:'pdf.reflowTextBlock',target:anchor.editTarget,
    pageNumber:1,start:0,end:anchor.text.length,layout:{text,width:120,height:65,lineHeight:26,indent:0,align:'left',...overrides}});
  const result={key,obstacle,rejections:[]};
  const crossing=command('WWWWW'),tooNarrow=command('WWWWW',{width:25});
  const width=plan(doc.model,tooNarrow,environmentBonds,'layout').layout;
  assert.ok(width.overflow);
  assert.equal(width.unfitted[0].reason,'width');
  assert.deepEqual([width.unfitted[0].start,width.unfitted[0].end],[0,5]);
  result.unfitted=width.unfitted;
  for(const perform of [c=>preview(original,c),c=>doc.apply(c)]){
    assert.throws(()=>perform(tooNarrow),/\[0, 5\)/u);
    assert.throws(()=>perform(crossing),e=>{
      assert.equal(e.code,'PDF_TEXT_COLLISION');
      assert.equal(e.conflict.obstacle.kind,obstacle);
      assert.equal(e.conflict.start,4);assert.equal(e.conflict.end,5);
      result.rejections.push(e.conflict);return true;
    });
    assert.equal(doc.ast(),original);assert.equal(doc.cursor,0);
    assert.equal(sha(doc.serialize()),report.source);
  }
  doc.apply(command('WWWW'));
  const next=doc.ast();
  assert.equal(rows(next)[index].text,'WWWW');
  assert.ok(doc.undo());assert.equal(doc.ast(),original);
  assert.ok(doc.redo());assert.equal(doc.ast(),next);
  const dest=join(out,key+'.pdf');
  writeFileSync(dest,doc.serialize(),{flag:'wx'});
  await doc.close();
  const data=readFileSync(dest),cold=open(name,data),ast=cold.ast();
  assert.equal(ast.pages.length,original.pages.length);
  const after=rows(ast);
  assert.equal(after[index].text,'WWWW');
  const neighbors=items=>items.filter((_,i)=>i!==index).map(x=>[x.text,x.x,x.y,x.width,x.height]);
  assert.deepEqual(neighbors(before),neighbors(after));
  report.checks.push({...result,originalPages:original.pages.length,reopenedPages:ast.pages.length,output:sha(data)});
  await cold.close();
}
save('reflow-guard',report);
