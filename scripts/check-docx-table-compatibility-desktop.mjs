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
import {open} from './check-docx-story-paper-desktop.mjs';
import {files,compatibilitySample} from './docx-table-compatibility.mjs';
export {files};
const paragraph=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
async function exercise(c,on){
  const key=on?'table-modern':'table-defaults';
  const t=await open(c,files[0],key,compatibilitySample({override:Number(on),headers:Number(on)}));
  const table=t.word.blocks.find(b=>b.type==='table');
  const id=table.rows[1].cells[0].blocks[0].id;
  const read=async(label,repeat,value)=>{
    const grid=await t.test.read({scope:'table',id:table.id,limit:3,explainFormat:true});
    assert.equal(grid.total,119);assert.deepEqual(grid.items.map(row=>row.repeatHeader),[true,repeat,false]);
    const row=grid.items[1];
    const fill=grid.items.map(r=>r.cells[0].shading.fill);
    const sources=grid.items.map(r=>r.cells[0].styleTrace.shadingSource);
    const expected=repeat&&on;
    assert.deepEqual(fill,['#B1DAED',expected?'#B1DAED':'#FFEDCF',expected?'#FFEDCF':'#CDE8C1']);
    assert.deepEqual(sources,['firstRow',expected?'firstRow':'band1Horz',expected?'band1Horz':'band2Horz']);
    const cells=[];
    for(const cell of row.cells){
      const p=await t.test.read({scope:'paragraph',id:cell.firstBlock.id,explainFormat:true});
      cells.push({text:p.text,align:p.paragraphFormat.alignment,size:p.runs[0].fontSize,
        alignmentSource:p.formatSources.alignment,sizeSource:p.runs[0].formatSources.fontSize});
    }
    const pages=await c.evaluate('('+function(){
      return Array.from(document.querySelectorAll('.document-body .office-page table[data-word-table]'),table=>{
        const head=Array.from(table.rows).slice(0,3);
        const cells=head.map(r=>{
          const cell=r.cells[0],p=cell.querySelector('p[data-paragraph]'),run=p.querySelector('.word-run');
          return {text:p.textContent,repeat:r.hasAttribute('data-word-repeated-header'),size:parseFloat(getComputedStyle(run).fontSize)*.75,
            align:getComputedStyle(p).textAlign,fill:getComputedStyle(cell).backgroundColor};
        });
        return {page:table.closest('[data-document-page]').dataset.documentPage,cells};
      });
    }.toString()+')()');
    t.log(label,{cells,fill,sources,pages});
    const base=on?[11,'left','paragraphStyle','paragraphStyle']:[15,'center','table','table'];
    assert.deepEqual(cells.map(p=>[p.size,p.align,p.sizeSource,p.alignmentSource]),
      [base,[12,'right','paragraphStyle','paragraphStyle'],[18,'right','direct','direct'],base]);
    assert.equal(cells[0].text,value);assert.ok(pages.length>=2);
    for(const [i,page] of pages.entries()){
      assert.equal(page.cells[0].repeat,i>0);
      assert.equal(page.cells[1].repeat,i>0&&repeat);
      if(!i||repeat){
        const second=page.cells[1];
        assert.equal(second.text,value);assert.equal(second.align,base[1]);
        assert.ok(Math.abs(second.size-base[0])<.03,JSON.stringify(second));
        assert.equal(second.fill,expected?'rgb(177, 218, 237)':'rgb(255, 237, 207)');
      }
    }
  };
  const original='NB-001',changed='A. '+original;
  await read('two headers',true,original);await c.shot(key+'-before');
  await t.d.clickGlyph(paragraph(id),0);
  await t.edit(()=>t.d.command('重复标题行'));
  await read('second row ordinary',false,original);
  await t.round((stage,n)=>read('repeat '+stage,!n,original));
  await t.d.history('撤销');await t.wait(0);
  await t.edit(async()=>{await t.d.clickGlyph(paragraph(id),0);await t.d.typing('A. ')});
  await read('modified',true,changed);
  await t.round((stage,n)=>read('text '+stage,true,n?changed:original));
  await c.evaluate('document.querySelectorAll(".document-body .office-page table[data-word-table]")[1].scrollIntoView({block:"start"});true');
  await t.idle();await c.shot(key+'-repeated');
  const saved=await t.save();assert.deepEqual(saved.changed,['word/document.xml']);
  await read('cold',true,changed);await c.shot(key+'-cold');
  c.passed('HX-19','HX-22');
}
export const tableModern=c=>exercise(c,true);
export const tableDefaults=c=>exercise(c,false);
