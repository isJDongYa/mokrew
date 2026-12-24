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
import {tableRoundTrip} from '../docx-table-roundtrip.mjs';

const {next,trial,denied,finish,apply,table,word,cell}=await tableRoundTrip('table-paste','TB-04',[
  ['D031','docx-20-reservoir-table-register.docx','95e667bf59c5'],
  ['D070','docx-46-cedar-well-clipboard-source.docx','d13eed1bd614'],
  ['D071','docx-46-cedar-well-input-clipboard.docx','fd5a3a1e6307'],
]);
const values=t=>t.rows.map(row=>row.cells.map(c=>c.blocks.map(p=>p.type==='table'?values(p):p.text).join('\n')));
const tables=s=>word(s).blocks.filter(b=>b.type==='table');
const paste=(t,text,r,c,y,x)=>({kind:'word.pasteTable',tableId:t.id,text,startCellId:cell(t,r,c).id,
  ...(y===undefined?{}:{endCellId:cell(t,y,x).id})});
const body=(s,text)=>({kind:'word.pasteTable',afterParagraphId:word(s).blocks[0].id,text});
const text='Bay\tLevel\t\r\nGate\t5\t\r\n';
const matrix=[['Bay','Level',''],['Gate','5','']];
const ensure=(t,expected)=>{
  const read=values(t);
  assert.deepEqual(read,expected);
  return read;
};
{
  const s=next('D031'),t=table(s),[other,target]=tables(s),initial=values(other),before=values(target);
  const test=paste(t,'left\tright',0,0);
  denied(s,'D031','partial row',{...test,text:'a\tb\nc'},/每行/u);
  denied(s,'D031','missing in next row',{...test,text:'a\tb\nc\td'},/缺少/u);
  denied(s,'D031','nested in second cell',paste(t,'a\tb',3,0),/嵌套/u);
  denied(s,'D031','right edge',paste(t,'a\tb',2,1),/右边界/u);
  denied(s,'D031','other table',paste({...target,id:t.id},text,0,0),/not found/u);
  denied(s,'D031','stale end',{...test,endCellId:'word:cell:stale'},/not found/u);
  denied(s,'D031','body and grid',{...test,afterParagraphId:word(s).blocks[0].id},/起始单元格/u);
  denied(s,'D031','no origin',{...test,startCellId:undefined},/起始单元格/u);
  denied(s,'D031','overflow selection',paste(target,text,1,0,2,1),/一致/u);
  denied(s,'D031','underfill selection',paste(target,'a\tb',2,2,1,0),/一致/u);
  const expected=structuredClone(initial);
  expected[1]=['West','North'];
  await trial(s,'D031','leading gap honors logical columns',paste(t,'West\tNorth',1,0),doc=>{
    ensure(tables(doc)[1],before);
    return ensure(table(doc),expected);
  });
  await trial(s,'D031','reverse rectangular selection',paste(tables(s)[1],text,2,2,1,0),doc=>{
    ensure(table(doc),expected);
    return ensure(tables(doc)[1],[before[0],...matrix,before[3]]);
  });
  s.close();
}
{
  const s=next('D071');
  await trial(s,'D071','body preserves empty last column',body(s,text),doc=>ensure(table(doc),matrix));
  const p=cell(table(s),1,1).blocks[0];
  apply(s,{kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:1,format:{bold:true}});
  const t=table(s),ids=t.rows.map(r=>r.cells.map(c=>c.id));
  assert.equal(cell(t,1,1).blocks[0].runs[0].bold,true);
  await trial(s,'D071','grow below with formatting',paste(t,'West\t8\rEast\t9\r',1,1),doc=>{
    const changed=table(doc);
    assert.deepEqual(changed.rows.slice(0,2).map(r=>r.cells.map(c=>c.id)),ids);
    const rich=cell(changed,1,1).blocks[0];
    assert.equal(rich.id,p.id);assert.equal(rich.runs[0].bold,true);
    return ensure(changed,[matrix[0],['Gate','West','8'],['','East','9']]);
  });
  const grown=table(s);
  await trial(s,'D071','split at new row',{kind:'word.splitTable',tableId:grown.id,rowId:grown.rows[2].id},doc=>{
    assert.equal(tables(doc).length,2);
    return [ensure(table(doc),[matrix[0],['Gate','West','8']]),ensure(tables(doc)[1],[['','East','9']])];
  });
  s.close();
}
{
  const s=next('D070');apply(s,body(s,text));
  const t=table(s);
  apply(s,{kind:'word.mergeTableCells',tableId:t.id,startCellId:cell(t,1,1).id,endCellId:cell(t,1,2).id});
  denied(s,'D070','partial merge',paste(table(s),'a\tb\nc\td',0,0),/合并/u);
  s.close();
}
await finish();
