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
import {zipSync,unzipSync} from 'fflate';
import {tableRoundTrip} from '../docx-table-roundtrip.mjs';

// D008 contains consecutive vertical and horizontal merges. The rows below
// those merges must remain editable without letting a shift split a merge.
const id='D008';
const {next,trial,denied,finish,table,word,cell}=await tableRoundTrip('table-surface-commands','UI-B051',[
  [id,'docx-01-operations-handbook.docx','07aca519153f'],
]);
const values=t=>t.rows.map(row=>row.cells.map(c=>c.blocks.map(p=>p.text).join('\n')));
const original=next(id),t=table(original);
const remove={kind:'word.deleteTable',tableId:t.id,rowId:t.rows[8].id,cellId:cell(t,8,2).id};
const grid=values(t);
const preserved=word(original).blocks.filter(b=>b.type!=='table').map(b=>[b.type,b.text]);
denied(original,id,'remove-stale-row',{...remove,rowId:t.rows[7].id},/表格结构/);
denied(original,id,'remove-without-cell',{...remove,cellId:undefined},/有效的表格行和单元格/);
// Derive each refusal case from a separate copy of the same sample, and
// resolve fresh AST identifiers after adding the authored constraint.
const run='<w:r><w:t>NB-008</w:t></w:r>';
const nested='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>';
for (const [label,part,pattern,replacement,error] of [
  ['tracking','settings','</w:settings>','<w:trackRevisions/></w:settings>',/tracking|修订/i],
  ['protected','settings','</w:settings>','<w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>',/protected|protection|保护/i],
  ['field','document',run,'<w:fldSimple w:instr=" PAGE ">'+run+'</w:fldSimple>',/嵌套对象、域或范围标记/],
  ['bookmark','document',run,'<w:bookmarkStart w:id="829" w:name="SelectedCell"/>'+run+'<w:bookmarkEnd w:id="829"/>',/范围标记/],
  ['nested','document','<w:p>'+run,nested+'<w:p>'+run,/嵌套对象/],
]){
  const entries=unzipSync(original.save());
  const key='word/'+part+'.xml';
  const xml=Buffer.from(entries[key]).toString();
  assert.ok(xml.includes(pattern),label);
  entries[key]=Buffer.from(xml.replace(pattern,replacement));
  const sample=next(id,zipSync(entries)),current=table(sample);
  try{
    denied(sample,id,'remove-'+label,{...remove,tableId:current.id,rowId:current.rows[8].id,cellId:cell(current,8,2).id},error);
  }finally{sample.close()}
}
denied(original,id,'wrong-last-row',{...remove,kind:'word.deleteLastTableBand',axis:'row'},/最后一行/);
denied(original,id,'wrong-last-column',{...remove,kind:'word.deleteLastTableBand',axis:'column'},/最后一行/);
for(const [r,c,action] of [[2,1,'insertRight'],[3,1,'deleteLeft'],[1,1,'insertDown'],[4,2,'deleteUp']]){
  denied(original,id,'merge-crossing-'+action,{kind:'word.reshapeTable',tableId:t.id,cellId:cell(t,r,c).id,action},/合并单元格/,['UI-B048','UI-B010','UI-B056']);
}
await trial(original,id,'remove-complete-body-table',remove,s=>{
  assert.equal(table(s),undefined);
  assert.deepEqual(word(s).blocks.map(b=>[b.type,b.text]),preserved);
  return {blocks:preserved.length};
});
original.close();
for(const [r,c,action,expected,ids] of [
  [8,1,'insertRight',['NB-008','','浮标','21.91','巡检路线'],['UI-B056']],
  [8,1,'deleteLeft',['NB-008','21.91','巡检路线',''],['UI-B010']],
  [7,2,'deleteUp',['NB-007','北岸','21.91','数据核对'],['UI-B048']],
]){
  const s=next(id);
  await trial(s,id,'local-'+action,{kind:'word.reshapeTable',tableId:t.id,cellId:cell(t,r,c).id,action},session=>{
    const rows=values(table(session));
    assert.deepEqual(rows[r],expected);
    assert.deepEqual(rows.slice(0,7).map((v,i)=>v.slice(0,grid[i].length)),grid.slice(0,7));
    if(action==='deleteUp')assert.deepEqual(rows[8],['NB-008','浮标','','巡检路线']);
    return {r,c,values:rows[r]};
  },ids);
  s.close();
}
// A solid cell fill can come from the Agent without a pattern. The
// serialized shading still needs an explicit pattern in both WML families.
{
  const s=next(id),target=cell(t,1,2);
  const set=shading=>({kind:'word.setTableCellProperties',tableId:t.id,cellId:target.id,properties:{shading}});
  for(const [label,shading,expected] of [
    ['fill',{fill:'#FFC000'},{pattern:'clear',fill:'#FFC000'}],
    ['pattern',{pattern:'pct20',color:'#120043',fill:'#FFC000'},{pattern:'pct20',color:'#120043',fill:'#FFC000'}],
    ['remove',null,undefined],
  ]){
    await trial(s,id,'cell-shading-'+label,set(shading),session=>{
      const now=table(session),current=cell(now,1,2);
      assert.equal(current.id,target.id);
      assert.deepEqual(current.directCellProperties.shading,expected);
      assert.deepEqual(current.shading,expected??target.shading);
      assert.deepEqual(cell(now,1,1).directCellProperties,cell(t,1,1).directCellProperties);
      assert.deepEqual(values(now),grid);
      return current.shading;
    },['UI-T356']);
  }
  s.close();
}
await finish();
