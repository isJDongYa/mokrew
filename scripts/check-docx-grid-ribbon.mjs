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
import {launch,ribbonFixtures,member,cell,formValues,pop,splitSubmit,action,appearance} from './check-docx-table-ribbon-desktop.mjs';
import {tables,texts,para,q,tab,buttons,item} from './check-docx-table-surface-desktop.mjs';
export {ribbonFixtures};
export async function gridRibbon(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  if(key.startsWith('ribbonGridText'))return gridText(c,key);
  const d=await launch(c,8),origin=await d.table();
  const original=texts(origin);
  const checkDisabled=async(label,step)=>{
    await d.observe(action(label)+':disabled');
    const reason=await c.evaluate(q(action(label))+'.getAttribute("aria-description")');
    d.note(step,{reason});assert.ok(reason);await c.shot(step);
  };
  const split=async(grid,stem)=>{
    await d.choose(grid.rows.length-1,0);await d.selectTable();await checkDisabled('按列拆表',stem+'-first');
    await d.choose(grid.rows.length-1,2);await d.selectTable();
    await d.run(stem,()=>d.tool('按列拆表'),async(left,result,w)=>{
      const right=tables(w)[1],values=texts(grid);
      d.note(stem+'-both',{left:texts(left),right:texts(right)});
      assert.deepEqual(texts(left),values.map(row=>row.slice(0,2)));
      assert.deepEqual(texts(right),values.map(row=>row.slice(2)));
      assert.deepEqual([...left.columnWidths,...right.columnWidths],grid.columnWidths);
      if(stem==='B058-merged'){
        assert.equal(values.at(-1)[2],'21.91');
        assert.equal(member(left,2,1).verticalMerge,'restart');assert.equal(member(right,4,0).colSpan,2);
      }
    });
    await d.save(stem,1,0);
  };
  if(key==='ribbonGridMixed'){
    await split(origin,'B058-merged');return c.passed('UI-B058');
  }
  const data=key==='ribbonGridPlain'?[['A','B','C','D'],['E','F','G','H']]:[['A','B','C'],['D','E','F']];
  const head=d.original.blocks[0];
  await d.clickGlyph(para(head),head.text.length);
  await d.clip.write({'text/plain':data.map(row=>row.join('\t')).join('\n')});await d.click(tab('home'));
  const seeded=await d.run('matrix',()=>d.tool('粘贴为表格'));
  assert.deepEqual(texts(seeded),data);
  await d.save('matrix',1,1);await d.edit();
  if(key==='ribbonGridPlain'){
    await split(await d.table(),'B058-plain');return c.passed('UI-B058');
  }
  if(key==='ribbonGridTranspose'){
    await d.choose(1,0);await d.selectTable();await d.tool('行列互换');await d.observe(d.modal);
    await c.shot('B062-preview');
    const next=await d.run('B062',()=>d.submit());
    assert.deepEqual(texts(next),[['A','D'],['B','E'],['C','F']]);
    await d.save('B062');await d.edit();
    const prior=tables(await d.word())[1];assert.deepEqual(texts(prior),original);
    await d.clickGlyph(cell(prior,8,2),2);await d.selectTable();
    await checkDisabled('行列互换','B062-merge-explanation');return c.passed('UI-B062');
  }
  if(key==='ribbonGridAuto'){
    const sizes=async(label)=>{
      const size=await c.evaluate('(()=>{const t=document.querySelector(".document-body table[data-word-table]");return {width:t.getBoundingClientRect().width,columns:[...t.rows[0].cells].map(c=>c.getBoundingClientRect().width)}})()');
      d.note(label,size);return size;
    };
    const initial=await sizes('B059-initial');
    for(const [mode,expect] of [['根据窗口调整','percent'],['根据内容调整','auto']]){
      await d.choose(1,1);await d.selectTable();await d.tool('选择');await d.click(item('表格'));
      assert.deepEqual(await d.selected(),data.flat());
      await d.selectTable();await d.tool('自动调整');
      await d.observe(item(mode)+':enabled');await c.shot('B059-'+expect);
      const t=await d.run('B059-'+expect,()=>d.click(item(mode)));
      assert.deepEqual(texts(t),data);assert.equal(t.width.type,expect);
      const after=await sizes('B059-'+expect+'-after');
      if(expect==='percent')assert.ok(after.width>initial.width+20);
      else assert.ok(after.width<initial.width);
      await d.save('B059-'+expect);await d.edit();
      assert.deepEqual(await sizes('B059-'+expect+'-saved'),after);
    }
    return c.passed('UI-B059');
  }
  assert.fail(key);
}
async function gridText(c,key){
  const d=await launch(c,31);
  const delimiter={ribbonGridTextTab:'tab',ribbonGridTextComma:'comma',ribbonGridTextParagraph:'paragraph'}[key];
  assert.ok(delimiter);
  const data=delimiter==='paragraph'?[['A 1'],['B 2']]:[['A','','C'],['D',' E ','F']];
  const content=data.map(row=>row.join(delimiter==='tab'?'\t':','));
  const points=d.original.blocks.slice(2,4).map(para);
  for(let i=0;i<2;i++){
    const p=points[i];await d.clickGlyph(p,1);await d.select(p,p,0,d.original.blocks[2+i].text.length);
    await d.run('source-'+i,()=>d.typing(content[i]));
  }
  const before=await d.word();
  await d.clickGlyph(points[0],1);await d.select(points[0],points[1],0,content[1].length);await d.idle();
  await d.click(tab('insert'));await d.tool('表格');await d.click('.word-table-picker '+buttons('文本转换成表格')+':enabled');
  await d.observe(splitSubmit);await formValues(c,{0:delimiter});
  const state=await c.evaluate('(()=>{const p=document.querySelector(".form-popover .word-table-conversion-preview");return {label:p.querySelector("strong").textContent,empty:p.querySelector("div")?.textContent,grid:Array.from(p.querySelector("table").rows,row=>Array.from(row.cells,cell=>cell.hasAttribute("aria-label")?"":cell.textContent))}})()');
  d.note('preview',{state,delimiter});assert.deepEqual(state.grid,data);
  assert.equal(state.label,'2 行 × '+data[0].length+' 列');
  if(delimiter!=='paragraph')assert.equal(state.empty,'保留 1 个空单元格');
  await c.shot('T127-'+delimiter);
  await d.run('T127',()=>d.click(splitSubmit),async(t,_result,w)=>{
    assert.deepEqual(texts(t),data);assert.equal(w.blocks[2],t);
    assert.deepEqual(tables(w).slice(1).map(appearance),tables(d.original).map(appearance));
    for(let i=0;i<2;i++){
      const first=member(t,i,0).blocks[0],old=before.blocks[2+i];
      d.note('first-'+i,{from:appearance(old),to:appearance(first)});
      assert.equal(first.runs[0].bold,old.runs[0].bold);
      assert.equal(first.runs[0].fontSize,old.runs[0].fontSize);
    }
  });
  await d.save('T127',1,0);c.passed('UI-T127');
}
