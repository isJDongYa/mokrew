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
import {files,borderSample} from './docx-border-exception-sample.mjs';
export {files};
const rgb=hex=>'rgb('+hex.match(/../gu).map(pair=>parseInt(pair,16)).join(', ')+')';
const line=(color,style='solid')=>[style,rgb(color)];
async function exercise(c,spaced){
  const key=spaced?'edges-separated':'edges-collapsed';
  const t=await open(c,files[0],key,borderSample(spaced));
  const table=t.word.blocks[1],cell=(r,j)=>table.rows[r].cells[j].id;
  const read=async(stage,step)=>{
    const sample=await t.test.read({scope:'table',id:table.id,explainFormat:true});
    const data=async(r,j)=>t.test.read({scope:'cell',id:cell(r,j),explainFormat:true});
    const title=await data(0,0),band=await data(1,1),last=await data(2,0);
    const snapshot=()=>c.evaluate('('+function(){
      return Array.from(document.querySelectorAll('.document-body .office-page table[data-word-table]'),table=>{
        const style=getComputedStyle(table);
        const rows=Array.from(table.rows,row=>Array.from(row.cells,cell=>{
          const css=getComputedStyle(cell);
          return Object.fromEntries(['Top','Left','Bottom','Right'].map(side=>
            [side.toLowerCase(),[css['border'+side+'Style'],css['border'+side+'Color']]]));
        }));
        return {collapse:style.borderCollapse,spacing:style.borderSpacing,frame:style.borderLeftColor,rows};
      });
    }.toString()+')()');
    const ready=shots=>shots[0]?.frame===rgb(step>=2?'64237B':'778899')&&
      shots[0].rows[2][0].right[0]===['solid','double','double','hidden'][step];
    const paint=await c.until(async()=>{const view=await snapshot();return ready(view)&&view},'table border repaint '+step);
    const [first,merged,separate]=paint;
    const edge=(r,j,k)=>first.rows[r][j][k];
    const direct=x=>x.directCellProperties.borders;
    t.log(stage,{step,paint,title:direct(title),band:direct(band),last:direct(last),row:sample.items[2].rowExceptionProperties.borders});
    assert.equal(direct(title).top.style,'none');assert.equal(title.tableStyleBorders.top.color,'#733480');
    assert.equal(direct(title).bottom.style,'nil');assert.equal(band.tableStyleBorders.left.color,'#137340');
    assert.equal(sample.items[2].rowExceptionProperties.borders.insideVertical.color,'#A34C0D');
    assert.equal(first.collapse,spaced?'separate':'collapse');
    assert.equal(first.frame,rgb(step>=2?'64237B':'778899'));
    assert.deepEqual(edge(0,0,'top'),line('733480'));
    assert.deepEqual(edge(0,2,'top'),line('025ECE'));
    assert.equal(edge(0,0,'bottom')[0],'hidden');
    if(spaced)assert.deepEqual(edge(1,0,'top'),line('BF4444'));
    else assert.equal(edge(1,0,'top')[0],'hidden');
    assert.deepEqual(edge(0,1,'bottom'),line('234ED1','double'));
    assert.deepEqual(edge(1,1,'left'),line('137340'));
    assert.equal(edge(1,1,'right')[0],'hidden');
    if(spaced)assert.deepEqual(edge(1,2,'left'),line('137340'));
    else assert.equal(edge(1,2,'left')[0],'hidden');
    assert.deepEqual(edge(2,0,'left'),line('D08F21'));
    assert.deepEqual(edge(2,1,'bottom'),line('843C1D'));
    assert.deepEqual(edge(2,2,'left'),line('CF2341'));
    if(step===3){
      assert.equal(edge(2,0,'right')[0],'hidden');assert.equal(edge(2,1,'left')[0],'hidden');
      assert.equal(direct(last).right.style,'nil');
    }else{
      const own=step?line('3C2856','double'):line('A34C0D');
      assert.deepEqual(edge(2,0,'right'),own);
      assert.deepEqual(edge(2,1,'left'),spaced?line('A34C0D'):own);
    }
    assert.equal(merged.rows[0][0].bottom[0],'none');
    assert.deepEqual(merged.rows[1][0].top,line('234ED1','double'));
    assert.deepEqual(merged.rows[1][1].top,line('D83A21'));
    assert.deepEqual(separate.rows[0][0].right,line('D83A21'));
    assert.deepEqual(separate.rows[0][1].left,line('234ED1','double'));
  };
  const patch=(j,side,border)=>({kind:'word.patchTableCellBorders',tableId:table.id,cellId:cell(2,j),borders:{[side]:border}});
  await read('before',0);await c.shot(key+'-before');
  const erase={style:'nil'};
  for(const [i,command]of [
    patch(0,'right',{style:'double',size:2.25,color:'#3C2856'}),
    {kind:'word.setTableOuterBorders',tableId:table.id,border:{style:'single',size:1.5,color:'#64237B'}},
    {kind:'document.batch',commands:[patch(0,'right',erase),patch(1,'left',erase)]},
  ].entries()){
    await t.edit(()=>t.test.edit(command));
    await read(command.kind,i+1);await t.round(read,i+1);await c.shot(key+'-'+i);
  }
  const saved=await t.save();assert.deepEqual(saved.changed,['word/document.xml']);
  await read('reopened',3);await c.shot(key+'-cold');c.passed('FL-28','TB-07');
}
export const edgesCollapsed=c=>exercise(c,false);
export const edgesSeparated=c=>exercise(c,true);
