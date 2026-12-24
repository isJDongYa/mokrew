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
import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {out,save,setup,sha} from './support/runtime.mjs';
import {ready,png} from './support/views.mjs';

const merged='pdf-core-design2-20261218-b1fe91-merged-harbor.pdf';
const harbor='pdf-51-harbor-tag-table-controls.pdf';
const two='pdf-84-tagged-and-ruled-table-conversion.pdf';
const compact=entries=>entries.map(({table,id,rowIndex,columnIndex,rowSpan,columnSpan,text,role,attributes,widgets})=>
  ({table,id,rowIndex,columnIndex,rowSpan,columnSpan,text,role,attributes,widgets}));
const geometry=items=>items.map(({type,rect,item})=>({type,rect,points:item.points,matrix:item.matrix,fill:item.fill,stroke:item.stroke}));

for(const [file,from,to,row,column,span] of [[harbor,'940 kg','960 kg',2,2,0],[merged,'940 kg','960 kg',3,2,1],
  [two,'24','28',3,2,2]])test('PDF-K-LOCAL-018 review column edges keeps structure, strokes and adjacent amounts in '+file,()=>setup(async ctx=>{
  await ready(ctx,file,async({q,view,apply,status,restored,saveAs,name,path,source})=>{
    const original=await status();
    const query=()=>q('tables',{page:1,tableBoundaries:true,limit:100});
    const shapes=async()=>geometry((await q('objects',{page:1,limit:100})).items);
    const before=await query();
    const objects=await shapes();
    const review=await view('table-boundary-review',{page:1});
    const {image,width,height,...candidate}=review;
    assert.ok(width>0&&height>0);
    const digest=png('review-'+row+'-'+span,image);
    assert.deepEqual(JSON.parse(JSON.stringify(candidate)),before.boundaries);
    assert.deepEqual(candidate.warnings,[]);
    assert.equal(candidate.tables.length,file===two?2:1);
    const table=candidate.tables[0];
    assert.equal(table.cells.filter(c=>c.rowSpan>1||c.columnSpan>1).length,span);
    const target=table.cells.find(c=>c.row===row&&c.column===column);
    assert.equal(target.text,from);
    assert.equal(target.editable,true);
    const edges=table.xs.slice();
    edges[1]-=3;
    const request={operation:'replaceTableCellText',documentId:before.documentId,revision:before.revision,
      pageNumber:1,tableId:table.id,cellId:target.id,tableRow:row,tableColumn:column,text:to,
      columnEdges:edges,confirmInferred:true,confirmBoundaries:true};
    const crossed=edges.slice();crossed[1]=target.parts[0][0]+1;
    const rejected=[];
    for(const change of [{confirmInferred:false},{confirmBoundaries:false},{columnEdges:crossed},{cellId:'other'},
      {tableColumn:1},{tableRow:1},{revision:before.revision+1},{text:'9999999999999999999999999999 kg'}]){
      await assert.rejects(apply({...request,...change}),e=>{
        rejected.push(e.message);
        return /确认|列线|边界|stale|超出|冲突|遮|文字|相邻/u.test(e.message);
      });
      assert.deepEqual(await status(),original);
      assert.deepEqual(await query(),before);
      assert.equal(sha(readFileSync(path)),source);
    }
    const originalRows=compact(before.items);
    const expected=originalRows.map(item=>item.id===target.id?{...item,text:to}:item);
    const verify=async wanted=>{
      assert.deepEqual(compact((await query()).items),wanted);
      assert.deepEqual(await shapes(),objects);
    };
    await apply(request);
    await verify(expected);
    await restored(()=>verify(originalRows),()=>verify(expected));
    const saved=await saveAs('amount-'+row+'-'+span);
    await verify(expected);
    save('cell-'+row+'-'+span,{name,source,saved,before:originalRows,expected,shapeCount:objects.length,
      rejected,table,request,digest,width,height});
  });
}));
