import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {unzipSync} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-formula-workbench');
const module=relative=>import(pathToFileURL(join(tree,'node_modules/@mokrew',relative)).href);
const {createXlsxDocumentSession}=await module('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const {readR1C1Address,readR1C1Formula,showR1C1Formula}=await module('growth.web/dist/ui/sheet-reference-notation.js');
const {xlsxFormulaReferences}=await module('document/dist/xlsx/formula-entry.js');
const file=join(fixtures,'xlsx-79-native-formula-workbench.xlsx');
const original=readFileSync(file);
const sheet='workbook:sheet:1';
const origin={row:3,column:3};

test('XLSX-E149 colors the operands of actual parsed references without treating literals, table columns or calls as references',()=>{
  const formula='=IF(A2>0,ROUND((A2+B2)/3,3),LEN("B9")+SUM(Table1[B2])+\'Lab 2\'!$C$9)';
  assert.deepEqual(xlsxFormulaReferences(formula).map(hit=>[hit.reference,hit.scope?.sheet]),
    [['A2',undefined],['A2',undefined],['B2',undefined],['C9','Lab 2']]);
});

test('XLSX-E152 R1C1 notation maps absolute and relative references while native SpreadsheetML remains valid',()=>{
  const source='=ROUND((A3+B3)/4,2)+$A$2';
  const shown='=ROUND((RC[-2]+RC[-1])/4,2)+R2C1';
  assert.equal(showR1C1Formula(source,origin),shown);
  assert.equal(readR1C1Formula(shown,origin),source);
  assert.equal(readR1C1Address("'West Lab'!R[1]C[-2]:R8C4",origin),"'West Lab'!A4:D8");
  assert.equal(readR1C1Formula('=COUNT(\'West Gate\'!R2C1,[3]Lab!R3C3,"RC[-1]",Table1[R2C3])',origin),
    '=COUNT(\'West Gate\'!$A$2,[3]Lab!$C$3,"RC[-1]",Table1[R2C3])');
  assert.equal(showR1C1Formula('=SUM($A:$C,2:4)',origin),'=SUM(C1:C3,R[-1]:R[1])');
  assert.equal(readR1C1Formula('=SUM(C1:C3,R[-1]:R[1])',origin),'=SUM($A:$C,2:4)');
  const session=createXlsxDocumentSession(file,original);
  session.apply({kind:'workbook.setCalculation',referenceMode:'R1C1'});
  session.apply({kind:'sheet.setCell',sheet,cell:'C3',value:null,formula:{kind:'normal',text:readR1C1Formula(shown,origin).slice(1)}});
  assert.equal(session.state().legacyFallbackCount,0);
  const saved=session.save();
  assert.match(Buffer.from(unzipSync(saved)['xl/workbook.xml']).toString(),/refMode="R1C1"/u);
  const reopened=createXlsxDocumentSession(file,saved);
  assert.equal(reopened.ast().workbook.calculation.referenceMode,'R1C1');
  const cell=reopened.readWorkbookView({view:'grid',sheet,rowStart:3,columnStart:3,rowCount:1,columnCount:1}).rows[0].cells[0];
  assert.equal(cell.formula,source.slice(1));
  assert.equal(cell.value,'11.25');
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx-79-native-r1c1-notation-reopened.xlsx'),saved);
});
