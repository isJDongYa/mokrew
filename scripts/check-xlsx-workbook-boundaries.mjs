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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { zipSync, unzipSync } from 'fflate';
import { documentCheck } from './document-check.mjs';
import { blank, open, sheet as sid, read as cell, set } from './xlsx-function-roundtrip.mjs';

const {output}=documentCheck('xlsx','workbook-boundaries');
const write=(name,data)=>writeFileSync(join(output,name),JSON.stringify(data,null,2)+'\n');
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const val=(s,address)=>cell(s,address).value;
const options={preview:false};
const makeGrid=N=>{
 const seed=blank(),parts=unzipSync(seed.serialize());seed.close();
 const body=Array.from({length:N},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'"><v>'+(i+1)+'</v></c></row>').join('');
 parts['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+body+'</sheetData></worksheet>');
 return Buffer.from(zipSync(parts,{level:1}));
};
const histories=[];
for(const [name,config] of [['default',{}],['limited',{historyLimit:25,historyByteLimit:4096}],['oversize',{historyByteLimit:512}]]){
 const s=blank('book.xlsx',{...config,preview:false});
 const samples=[];
 for(let i=1;i<=10000;i++){
   s.apply(set('A1',name==='oversize'&&i%100===0?'x'.repeat(2048)+i:i));
   if(i%2000===0)samples.push({i,info:s.historyInfo({breakdown:true})});
 }
 const h=s.historyInfo();assert.equal(h.discarded+h.undo,10000);
 assert.equal(h.undo,name==='default'?1024:name==='limited'?25:0);
 const last=val(s,'A1');
 if(h.undo){s.undo();assert.equal(val(s,'A1'),9999);s.redo();assert.equal(val(s,'A1'),last);}
 assert.equal(read(s,{scope:'changeLog',since:4096}).requiresSnapshot,true);
 const saved=s.compile();s.acceptSaved(saved.revision);assert.equal(s.state().dirty,false);
 const t=open('book.xlsx',saved.bytes,options);assert.equal(val(t,'A1'),last);
 t.close();s.close();
 histories.push({name,samples});console.log(name,h);
 write('history-10000.json',histories);
}
const tests=[];
for(const N of [249999,250000,250001,1000000]){
 const opts={paged:true,preview:false},s=open('grid.xlsx',makeGrid(N),opts);
 const availability=read(s,{scope:'availability',sheetId:sid,commandKind:'sheet.setRangeStyle'});
 assert.equal(availability.pagedCells,N);
 assert.equal(availability.status,N>250000?'limited':'may-expand');
 const before=s.state(),history=s.historyInfo(),initial=s.ast();
 if(N>250000){
   assert.throws(()=>s.prepare({kind:'sheet.setRangeStyle',sheetId:sid,range:'A1',style:{font:{bold:true}}}),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
 }
 const proposal=s.prepare(set('A3',55));assert.ok(s.cancel(proposal.token));assert.deepEqual(s.state(),before);
 assert.equal(s.ast(),initial);assert.deepEqual(s.historyInfo(),history);
 s.apply(set('A3',-44444));
 const scans=[];
 if(N===1000000)for(const query of ['-44444','not-found']){
    let offset=0,scanned=0,pages=0,found=[];
    do{
     const view=read(s,{scope:'search',sheetId:sid,query,scanLimit:16384,limit:25,offset});
     pages++;scanned+=view.scanned;found.push(...view.items.map(x=>x.reference));offset=view.nextOffset;
     assert.ok(view.scanned<=16384&&pages<100);
    }while(offset!==undefined);
    assert.equal(scanned,N);assert.deepEqual(found,query==='-44444'?['A3']:[]);
    scans.push({query,scanned,pages,found});
 }
 const t=open('reopened.xlsx',s.compile({mode:'incremental'}).bytes,opts);
 assert.equal(val(t,'A3'),-44444);assert.equal(val(t,'A'+N),N);
 t.close();s.close();tests.push({N,availability,scans});write('grid-budget.json',tests);console.log('grid',N);
}
