// Run each scenario in a fresh process on a previously generated, checked input.
// No collection or explicit cache purge between stages. The first and second
// sessions overlap, matching benchmark-xlsx-engine.mjs. Other than initial file
// generation and out-of-band ZIP verification, both sides use the same workload.
import {subscribe} from 'node:diagnostics_channel';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,unlinkSync} from 'node:fs';
import {join} from 'node:path';
import {cpus,release} from 'node:os';
import {createXlsxDocumentSession} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
const [scenario,dir,iteration='1',mode='incremental']=process.argv.slice(2);
const cases={
 S7:[100,4,'06b6655d3867f40912961c81f020f34a079b292233d7983074bcf43ce7654e73'],
 S7text:[42500,4,'ae4a962f536d13e79d4f1e8ac7ec6c22a1727bd18dfeda65d6cac6027df0fe87'],
 S7grid:[400000,9,'9ddfa6fb7b5f498f0ecdb38cf6e0547adec8a5df114dc73e9acd63fdcf43b483'],
};
assert.ok(Object.hasOwn(cases,scenario)&&/^\w+$/u.test(iteration));
assert.ok(['incremental','full'].includes(mode));
const [rows,columns,expected]=cases[scenario];
const source=join(dir,'generated-'+scenario+'-input.xlsx');
const dest=join(dir,'output-'+scenario+'-'+iteration+'-'+mode+'.xlsx');
const sum=b=>createHash('sha256').update(b).digest('hex');
const stages=[];
let last=performance.now();
function mark(step){
 const now=performance.now(),memory=process.memoryUsage();
 stages.push({step,ms:now-last,peakKiB:process.resourceUsage().maxRSS,...memory});
 last=performance.now();
}
const host={node:process.version,platform:process.platform,arch:process.arch,cpu:cpus()[0].model,release:release()};
const sheet='workbook:sheet:1';
const page=(b,rowStart,rowCount=1)=>b.readWorkbookPage({sheetId:sheet,rowStart,rowCount,columnStart:1,columnCount:columns});
const cell=(b,row,col)=>page(b,row).rows[0].cells.find(c=>c.column===col).value;
const timings=[];
subscribe('mokrew.xlsx.archive',m=>timings.push(m));
const opts={paged:true};
const data=readFileSync(source);
assert.equal(sum(data),expected);
mark('read');
const book=createXlsxDocumentSession(source,data,opts);
mark('open');
assert.equal(page(book,1,100).returnedCells,100*columns);
assert.equal(book.ast().worksheets.get(sheet).cells.length,rows*columns);
if(rows>100){
 assert.equal(book.readWorkbookView({view:'workbench'}).workbook.sheets[0].maxRow,rows);
 const window=book.readWorkbookView({view:'grid',sheet,rowStart:rows-9,rowCount:10,columnStart:1,columnCount:columns});
 assert.equal(window.rows.length,10);
}
const tail=cell(book,rows,1);
if(scenario==='S7text')assert.equal(tail.length,3072);
else for(const n of [1,Math.ceil(rows/2),rows])assert.equal(cell(book,n,1),n);
mark('display');
const edit=book.apply({kind:'sheet.setCell',sheet,cell:'B1',value:9});
mark('edit');
assert.equal(cell(book,1,2),9);
const compiled=book.compile({mode});
mark('compile');
if(mode==='incremental')assert.equal(compiled.report.unplanned.length,0);
let written=false,reopened;
try{
 writeFileSync(dest,compiled.bytes,{flag:'wx'});written=true;
 mark('write');
 const saved=readFileSync(dest);
 assert.equal(sum(saved),sum(compiled.bytes));
 mark('readback');
 reopened=createXlsxDocumentSession(dest,saved,opts);
 mark('reopen');
 assert.equal(cell(reopened,1,2),9);
 assert.equal(cell(reopened,rows,1),tail);
 assert.equal(reopened.ast().worksheets.get(sheet).cells.length,rows*columns);
 for(const id of book.ast().worksheets.keys())assert.ok(reopened.ast().worksheets.has(id));
 mark('verify');
 const result={scenario,host,iteration,mode,sha256:expected,output:sum(saved),bytes:compiled.bytes.length,
   peakKiB:process.resourceUsage().maxRSS,stages,compression:timings,changed:compiled.report.changed,
   unplanned:compiled.report.unplanned,reused:compiled.report.reusedBytes,calculations:edit.calculations??[]};
 console.log(JSON.stringify(result));
}finally{
 reopened?.close();book.close();
 if(written&&!process.argv.includes('--retain-output'))unlinkSync(dest);
}
