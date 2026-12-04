import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-find-replace');
const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const name='xlsx-72-native-scoped-find-replace.xlsx';
const file=join(fixtures,name);
const bytes=readFileSync(file);
const source='workbook:sheet:1';
const other='workbook:sheet:2';
const search=(session,criteria)=>session.readWorkbookView({view:'search',...criteria}).matches;
const address=matches=>matches.map(match=>[match.sheet,match.ref]);
const find=(session,sheet,ref)=>session.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:8,columnStart:1,columnCount:4})
  .rows.flatMap(row=>row.cells).find(cell=>cell.ref===ref);

test('XLSX-E101–E106 exact cell formatting, scope, preview and grammar guard through native save/reopen',()=>{
  const session=createXlsxDocumentSession(file,bytes);
  assert.deepEqual(address(search(session,{query:'Valve Cedar',wholeCell:true,matchCase:true})),
    [[source,'A2'],[source,'A4'],[other,'A2'],[other,'A860']]);
  assert.deepEqual(address(search(session,{query:'',formatSample:{sheet:source,cell:'A2'}})),
    [[source,'A2'],[source,'A3'],[other,'A2']]);
  const text=search(session,{query:'Valve Cedar',replacement:'Yard Cedar',sheet:source,ranges:['A2:A3'],wholeCell:true});
  assert.deepEqual(address(text),[[source,'A2']]);
  assert.equal(text[0].text,'Valve Cedar');
  assert.equal(text[0].replacement,'Yard Cedar');
  assert.deepEqual(session.serialize(),bytes);
  session.apply(text[0].command);
  assert.equal(find(session,source,'A4').value,'Valve Cedar');
  const invalid=search(session,{query:'SUM(',queryMode:'formula',sheet:source,ranges:['C2:C3'],replacement:'SUM))'});
  assert.deepEqual(address(invalid),[[source,'C2'],[source,'C3']]);
  assert.ok(invalid.every(hit=>hit.issue==='formula-syntax' && !hit.command));
  const valid=search(session,{query:',2',queryMode:'formula',sheet:source,ranges:['C2:C3'],replacement:',4'});
  assert.deepEqual(address(valid),[[source,'C2'],[source,'C3']]);
  assert.deepEqual(valid.map(hit=>[hit.text,hit.replacement]),[['=SUM(B2,2)','=SUM(B2,4)'],['=SUM(B3,2)','=SUM(B3,4)']]);
  assert.equal(find(session,source,'C2').rawValue,'5');
  session.apply({kind:'document.batch',commands:valid.map(hit=>hit.command)});
  assert.equal(find(session,source,'C2').rawValue,'7');
  assert.equal(find(session,source,'C3').rawValue,'9');
  assert.equal(session.state().nativeAst,true);
  assert.equal(session.state().legacyFallbackCount,0);
  const final=session.save();
  const reopened=createXlsxDocumentSession(file,final);
  assert.equal(find(reopened,source,'A2').value,'Yard Cedar');
  assert.equal(find(reopened,source,'A2').style.backgroundColor.toLowerCase(),'#ddeffc');
  assert.equal(find(reopened,source,'C2').formula,'SUM(B2,4)');
  assert.equal(find(reopened,source,'C4').formula,'SUM(B4,2)');
  assert.equal(find(reopened,other,'A2').value,'Valve Cedar');
  assert.equal(find(reopened,other,'C2').formula,'SUM(B2,2)');
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx-72-find-formulas-and-values-reopened.xlsx'),final);
});
