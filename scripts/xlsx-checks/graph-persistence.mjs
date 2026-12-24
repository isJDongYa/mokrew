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
import { test } from 'node:test';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { documentCheck } from '../document-check.mjs';
import { createXlsxDocumentSession, xlsxPart } from '../xlsx-session.mjs';

const { calculateXlsxWorkbook } = await xlsxPart('spreadsheet/formulaCalculation.js');

test('Compare on-disk caches and every scheduled dependency across rewrites, history and independent shared formulas', () => {
  const { fixtures, output:out } = documentCheck('xlsx','graph-persistence');
  const name='arch07-input-e6df50ec409d.xlsx',sheet='workbook:sheet:1';
  const path=join(fixtures,name),shared=join(fixtures,'arch07-resaved-0fafcfcc5efc.xlsx');
  const sha = bytes=>createHash('sha256').update(bytes).digest('hex');
  const bytes = readFileSync(path);
  const x = createXlsxDocumentSession(name,bytes,{preview:false});
  assert.equal(x.ast().workbook.sheets[0].id,sheet);
  const formula = text=>({kind:'sheet.setCell',sheet,cell:'C1',value:null,formula:{kind:'normal',text}});
  const number = (cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
  let previous;
  const rows = [];
  const cases = [
    ['initial',{kind:'workbook.recalculate'},'A1',8],
    ['rewire',formula('B1+1'),'B1',72,40965],
    ['old',number('A1',17),'B1',72,8194],
    ['new',number('B1',121),'B1',122,90118],
    ['calc',{kind:'workbook.recalculate'},'B1',122,0],
    ['equal',number('A1',121),'B1',122,8194],
    ['samevalue',formula('A1+1'),'A1',122,0],
    ['post',number('B1',151),'A1',122,49154],
    ['undo','undo','A1',122,49154],
    ['undoEdge','undo','B1',122,0],
    ['branch',number('B1',199),'B1',200,90118],
  ];
  try {
    for (const [step,operation,root,c1,count] of cases) {
      if (operation==='undo') assert(x.undo());
      else x.apply(operation);
      const file = join(out,step+'.xlsx');
      const raw = x.serialize();
      writeFileSync(file,raw);
      // An independent oracle on the serialized cache catches stale values
      // that would be hidden by recalculating the saved workbook.
      const part = 'xl/worksheets/sheet1.xml';
      const disk = readFileSync(file);
      const xml = strFromU8(unzipSync(disk,{filter:entry=>entry.name===part})[part]);
      const first = xml.slice(0,xml.indexOf('</row>'));
      const cached = address=>{
        const cell = first.split('r="'+address+'"')[1]?.split('</c>')[0];
        const value = Number(cell?.match(/<v>([^<]+)<\/v>/u)?.[1]);
        assert.ok(Number.isFinite(value),step+' missing cached '+address);
        return value;
      };
      const a = cached('A1'), b = cached('B1'), n = 8192;
      assert.equal(cached('C1'),c1);
      assert.equal(cached('I1'),5*n*c1+5*n*(n-1)/2+14*n*b+a*n+n*(n+1)/2,step+' cached I1');
      const calc = calculateXlsxWorkbook(disk);
      const cell = address=>calc.results.get(sheet+'!'+address).value;
      assert.equal(calc.metrics.parsedFormulas,98311);
      assert.equal(cell('C1'),c1);
      assert.deepEqual(calc.dependencies(sheet,'C1'),[sheet+'!'+root]);
      assert.ok(calc.dependents(sheet,root).includes(sheet+'!C1'));
      assert.ok(!calc.dependents(sheet,root==='A1'?'B1':'A1').includes(sheet+'!C1'));
      const values = new Map([...calc.graph.keys()].map(key=>[key,calc.results.get(key)?.value]));
      assert.equal(values.size,98311);
      const diff = previous ? [...values].filter(([key,value])=>previous.get(key)!==value).length : undefined;
      assert.equal(diff,count);
      const row = {step,root,sha256:sha(raw),formulas:values.size,C1:cell('C1'),F1:cell('F1'),I1:cell('I1'),diff,
        descendants:['A1','B1'].map(ref=>calc.affectedBy([[sheet,ref]]).length-1)};
      rows.push(row);
      console.log(JSON.stringify(row));
      previous=values;
    }
    assert.equal(x.redo(),false);
    assert.equal(sha(readFileSync(path)),sha(bytes));
    writeFileSync(join(out,'graph.json'),JSON.stringify({source:sha(bytes),rows},null,2));
  } finally {x.close()}

  // Check the emitted files as well as the independently shared formula groups.
  const snapshot=JSON.parse(readFileSync(join(out,'graph.json')));
  const key=cell=>sheet+'!'+cell;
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
    if (name!=='shared') assert.equal(sha(bytes),row.sha256);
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
    const evidence={name,ref,hash:sha(bytes),sharedCells,...graph,valuesChanged:row.diff,
      counts:calc.metrics,joins:Object.fromEntries(['C1','F1','G1','H1','I1'].map(cell=>[cell,order.indexOf(cell)]))};
    console.log(JSON.stringify(evidence));
    writeFileSync(join(out,'schedule-'+name+'.json'),JSON.stringify({...evidence,targets,order}));
  }
});
