import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {test} from 'node:test';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'paste-all');

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const file=join(fixtures,'xlsx-78-native-paste-all.xlsx');
const bytes=readFileSync(file);
const origin='workbook:sheet:1';
const other='workbook:sheet:2';
const copy=(destinationSheetId,range='A2:F3',destinationCell='A9')=>({
  kind:'sheet.copyRange',sourceSheetId:origin,destinationSheetId,range,destinationCell,
});
const model=(session,id)=>session.ast().worksheets.get(id);
function grid(session,sheet) {
  return Object.fromEntries(session.readWorkbookView({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:12,columnCount:6}).rows.flatMap(
    row=>row.cells.map(cell=>[cell.ref,cell])));
}

test('XLSX-E065 paste all retains the native cell and associated range content after save/reopen',()=>{
  const source=createXlsxDocumentSession(file,bytes);
  const first=model(source,origin).reviewConversations[0];
  assert.throws(()=>source.apply(copy(other,'F3')),/完整的合并区域/u);
  assert.deepEqual(source.serialize(),bytes);
  for(const target of [origin,other]) source.apply(copy(target));
  assert.equal(source.state().revision,2);
  const saved=source.save();
  const reopen=createXlsxDocumentSession(file,saved);
  for (const target of [origin,other]) {
    const after=model(reopen,target);
    const pasted=grid(reopen,target);
    assert.equal(pasted.A9.value,'4.0 L/s');
    assert.equal(pasted.B9.formula,'A9*2');
    assert.equal(pasted.B10.rawValue,'16');
    assert.equal(pasted.B9.style.backgroundColor.toLowerCase(),'#ddeffc');
    assert.equal(pasted.E9.hyperlink.target,'https://example.com/valves/cedar');
    assert.deepEqual(pasted.D9.richText.runs.map(run=>run.text),['Valve ','Cedar']);
    assert.equal(pasted.A9.conditionalFormatting.visuals[0].percentage,10);
    assert.equal(pasted.A10.conditionalFormatting.visuals[0].percentage,90);
    assert.ok(after.conditionalFormattingRules.some(rule=>rule.ranges.join(' ')==='A9:A10' && rule.visual.kind==='dataBar'));
    assert.ok(after.mergedRanges.some(merge=>merge.reference==='E10:F10'));
    assert.equal(after.comments.find(item=>item.reference==='C9').text.text,'Gasket was checked before the second flow reading.');
    for(const cell of ['C9','C10']) assert.ok(after.dataValidations.some(item=>item.ranges.includes(cell)
      && item.formula1==='"Reviewed,Pending"'));
    const thread=after.reviewConversations.find(item=>item.reference==='D10');
    assert.equal(thread.done,true);
    assert.deepEqual(thread.messages.map(item=>[item.text,item.author.displayName,item.createdAt]),
      first.messages.map(item=>[item.text,item.author.displayName,item.createdAt]));
    assert.notEqual(thread.messages[0].id,first.messages[0].id);
    assert.equal(thread.messages[1].parentId,thread.messages[0].id);
    assert.equal(after.sparklines.find(item=>item.targetCell==='F9').dataFormula,'A9:A10');
  }
  assert.equal(grid(reopen,origin).B2.formula,'A2*2');
  assert.equal(model(reopen,origin).reviewConversations.find(item=>item.reference==='D3').messages[0].id,first.messages[0].id);

  writeFileSync(join(output,'xlsx-78-complete-native-paste-reopened.xlsx'),saved);
});
