// Recheck the actual serialized results produced by check-xlsx-graph-architecture
// and an independently saved copy of the same Graph with shared followers.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,strFromU8} from 'fflate';
import {calculateXlsxWorkbook} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCalculation.js';

const [out,shared]=process.argv.slice(2);
const snapshot=JSON.parse(readFileSync(join(out,'graph.json')));
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const sheet='workbook:sheet:1',key=cell=>sheet+'!'+cell;
const count=8192;
function checkGraph(calc,root) {
  let checked=0,edges=0;
  function check(cell,...expected) {
    const actual=calc.dependencies(sheet,cell);
    assert.deepEqual([...actual].sort(),expected.map(key).sort(),cell);
    checked++;
    edges+=actual.length;
  }
  check('C1',root);check('D1','A8194');check('E1','B3');
  for (const [cell,col] of [['F1','E'],['G1','K'],['H1','L']])
    check(cell,...Array.from({length:count},(_,i)=>col+(i+3)));
  check('I1','F1','G1','H1');
  for (let n=3;n<=count+2;n++) {
    check('A'+n,n===3?'C1':'A'+(n-1));
    check('B'+n,n===count+2?'C1':'B'+(n+1));
    check('C'+n,'A'+n);
    check('D'+n,'B'+n);
    check('E'+n,'C'+n,'D'+n);
    for (const col of 'FGHI') check(col+n,'B1');
    check('J'+n,...[...'FGHI'].map(col=>col+n));
    check('K'+n,'J'+n);
    check('L'+n,'A1');
  }
  assert.equal(checked,98311);
  assert.equal(checked,calc.graph.size);
  return {checked,edges};
}
for (const [name,source,ref] of [
  ['initial',join(out,'initial.xlsx')],['shared',shared],
  ['old',join(out,'old.xlsx'),'A1'],['new',join(out,'new.xlsx'),'B1'],
  ['post',join(out,'post.xlsx'),'B1']]) {
  const bytes=readFileSync(source);
  const row=snapshot.rows.find(row=>row.step===(name==='shared'?'calc':name));
  if (name!=='shared') assert.equal(hash(bytes),row.sha256);
  const calc=calculateXlsxWorkbook(bytes,ref?{references:[[sheet,ref]],preserveUnavailable:true}:{});
  const graph=checkGraph(calc,row.root);
  const XML=strFromU8(unzipSync(bytes,{filter:entry=>entry.name==='xl/worksheets/sheet1.xml'})['xl/worksheets/sheet1.xml']);
  const sharedCells=(XML.match(/<f [^>]*t="shared"/gu)??[]).length;
  if (name==='shared') assert.ok(sharedCells>50000);
  assert.equal(calc.unavailable.length,0);
  assert.equal(calc.results.get(key('I1')).value,row.I1);
  const order=calc.order.map(x=>x.slice(sheet.length+1));
  const targets=calc.targets.map(x=>x.slice(sheet.length+1));
  assert.equal(new Set(order).size,order.length);
  if (ref) assert.equal(targets.length,row.diff);
  for (const source of ['F1','G1','H1']) assert.ok(order.indexOf(source)>=0 && order.indexOf(source)<order.indexOf('I1'));
  const evidence={name,ref,hash:hash(bytes),sharedCells,...graph,valuesChanged:row.diff,
    counts:calc.metrics,joins:Object.fromEntries(['C1','F1','G1','H1','I1'].map(cell=>[cell,order.indexOf(cell)]))};
  console.log(JSON.stringify(evidence));
  writeFileSync(join(out,'schedule-'+name+'.json'),JSON.stringify({...evidence,targets,order}));
}
