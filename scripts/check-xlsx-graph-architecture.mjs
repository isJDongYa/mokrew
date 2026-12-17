// Accept the third-round Graph sample and an isolated output folder.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {strFromU8,unzipSync} from 'fflate';
import {join,resolve} from 'node:path';
import {createXlsxDocumentSession} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import {calculateXlsxWorkbook} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCalculation.js';
const path = resolve(process.argv[2]), out = resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const sha = bytes=>createHash('sha256').update(bytes).digest('hex');
const bytes = readFileSync(path);
const x = createXlsxDocumentSession(path,bytes,{preview:false});
const sheet = x.ast().workbook.sheets[0].id;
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
