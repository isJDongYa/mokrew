import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-sheet-ops');
const {createXlsxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const file=join(fixtures,'xlsx-85-native-sheet-operations.xlsx');
const original=readFileSync(file);
const source='workbook:sheet:1';
const summary='workbook:sheet:2';
const retired='workbook:sheet:3';
const renamed="Station gate's values";
const open=(bytes=original)=>createXlsxDocumentSession(file,bytes);
const cell=(session,sheet,ref)=>session.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:12,columnStart:1,columnCount:10})
  .rows.flatMap(row=>row.cells).find(cell=>cell.ref===ref);
const details=(session,sheet=source)=>session.ast().worksheets.get(sheet);
const outline=session=>session.readWorkbookView({view:'workbench'}).workbook.sheets.find(sheet=>sheet.id===source).outlineGroups;

test('native worksheet operations preserve source content, copied table identity, reference errors and drawing anchors',()=>{
  const session=open();
  const ws=(kind,fields)=>session.apply({kind:'sheet.'+kind,sheetId:source,...fields});
  session.apply({kind:'workbook.addSheet',name:'Daily notes'});
  session.apply({kind:'workbook.renameSheet',sheetId:source,name:renamed});
  assert.equal(cell(session,summary,'A2').formula,"'Station gate''s values'!B5");
  session.apply({kind:'workbook.copySheet',sheetId:source,name:'Intake snapshot'});
  const copy=session.ast().workbook.sheets.find(sheet=>sheet.name==='Intake snapshot');
  assert.equal(cell(session,copy.id,'A5').value,'Pine');
  assert.equal(cell(session,copy.id,'H2').formula,'SUM(ValveReadings_2[Flow])');
  assert.equal(details(session,copy.id).tables[0].displayName,'ValveReadings_2');
  assert.notEqual(details(session,copy.id).tables[0].numericId,details(session).tables[0].numericId);
  assert.notEqual(details(session,copy.id).drawings[0].drawingPartPath,details(session).drawings[0].drawingPartPath);
  session.apply({kind:'workbook.moveSheet',sheetId:source,position:1});
  session.apply({kind:'workbook.deleteSheet',sheetId:retired});
  assert.equal(cell(session,summary,'B2').formula,'#REF!');
  assert.equal(cell(session,summary,'B2').value,'#REF!');
  ws('setTabColor',{rgb:'FF087F77'});
  ws('insertRows',{beforeRow:3,count:1});
  assert.equal(details(session).tables[0].range,'A2:C8');
  assert.equal(details(session).drawings[0].anchor.from.row,4);
  assert.equal(cell(session,summary,'A2').formula,"'Station gate''s values'!B6");
  ws('insertColumns',{beforeColumn:2,count:1});
  assert.equal(details(session).tables[0].range,'A2:D8');
  assert.deepEqual(details(session).tables[0].columns.map(column=>column.name),['Valve','Column2','Flow','Stage']);
  assert.equal(cell(session,source,'B2').value,'Column2');
  assert.equal(details(session).drawings[0].anchor.from.column,7);
  assert.equal(cell(session,summary,'A2').formula,"'Station gate''s values'!C6");
  ws('deleteRows',{startRow:6,count:1});
  assert.equal(cell(session,summary,'A2').value,'#REF!');
  assert.equal(cell(session,source,'A6').value,'Maple');
  ws('deleteColumns',{startColumn:2,count:1});
  assert.equal(details(session).tables[0].range,'A2:C7');
  assert.deepEqual(details(session).tables[0].columns.map(column=>column.name),['Valve','Flow','Stage']);
  assert.equal(cell(session,source,'B2').value,'Flow');
  assert.equal(details(session).drawings[0].anchor.from.column,6);
  for(const axis of ['row','column']) {
    const bounds={axis,first:3,last:4};
    ws('setOutline',{...bounds,action:'group'});
    ws('setOutline',{...bounds,action:'collapse',level:1});
  }
  assert.equal(session.state().legacyFallbackCount,0);
  const bytes=session.save();
  const reopened=open(bytes);
  assert.deepEqual(reopened.ast().workbook.sheets.map(sheet=>sheet.name),['Linked summary',renamed,'Daily notes','Intake snapshot']);
  assert.equal(details(reopened).properties.tabColor.rgb,'FF087F77');
  assert.deepEqual(outline(reopened).map(group=>[group.axis,group.collapsed]),[['row',true],['column',true]]);
  assert.equal(details(reopened).rows.find(row=>row.index===3).hidden,true);
  assert.equal(details(reopened).rows.find(row=>row.index===5).collapsed,true);
  assert.ok(details(reopened).columnRanges.some(column=>column.min===3&&column.max===4&&column.hidden&&column.outlineLevel===1));
  for(const axis of ['row','column']) reopened.apply({kind:'sheet.setOutline',sheetId:source,axis,first:3,last:4,action:'expand',level:1});
  assert.deepEqual(outline(reopened).map(group=>group.collapsed),[false,false]);
  assert.equal(cell(reopened,source,'A4').value,'Oak');
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'xlsx-85-native-sheet-operations-reopened.xlsx'),bytes);
});

for (const [family, filename] of [
  ['transitional', 'xlsx-85-native-sheet-operations.xlsx'],
  ['strict', 'xlsx-36-strict-gate-ledger.xlsx'],
]) {
  test('XLSX-A008 ' + family + ' retains sheet identities through deletion, undo, branching and package reopens', async () => {
    const path = join(fixtures, filename);
    const bytes = readFileSync(path);
    const openWorkbook = (input = bytes) => createXlsxDocumentSession(path, input);
    const sheets = session => session.ast().workbook.sheets;
    const deleteSheet = (session, sheetId) => session.apply({ kind: 'workbook.deleteSheet', sheetId });
    const add = name => ({ kind: 'workbook.addSheet', name });
    const rejectSelection = (session, id) => {
      const unchanged = session.ast();
      assert.throws(() => cell(session, id, 'A1'), /找不到工作表|worksheet was not found/u);
      assert.throws(() => session.apply({ kind: 'sheet.setCell', sheet: id, cell: 'A1', value: 'stale target' }),
        /找不到工作表|worksheet was not found/u);
      assert.equal(session.ast(), unchanged);
    };
    const native = openWorkbook();
    assert.deepEqual(native.serialize(), bytes);
    const highest = sheets(native).reduce((maximum, sheet) => sheet.sheetId > maximum.sheetId ? sheet : maximum);
    const deletion = { kind: 'workbook.deleteSheet', sheetId: highest.id };
    native.apply(deletion);
    rejectSelection(native, highest.id);
    assert.equal(native.undo(), true);
    assert.deepEqual(sheets(native).find(sheet => sheet.id === highest.id), highest);
    assert.deepEqual(native.serialize(), bytes);
    assert.equal(native.redo(), true);
    rejectSelection(native, highest.id);
    const removed = native.save();
    const workbookPart = native.ast().source.workbookPart;
    const reopened = openWorkbook(removed);
    assert.equal(reopened.ast().source.family, family);
    const schema = await reopened.validateSchema({ part: workbookPart });
    assert.equal(schema.checkedParts, 1);
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));

    reopened.apply(add(highest.name));
    const abandoned = sheets(reopened).find(sheet => sheet.name === highest.name);
    assert.ok(abandoned.sheetId > highest.sheetId);
    assert.equal(reopened.undo(), true);
    assert.deepEqual(reopened.serialize(), removed);
    assert.equal(reopened.redo(), true);
    assert.deepEqual(sheets(reopened).find(sheet => sheet.id === abandoned.id), abandoned);
    assert.equal(reopened.undo(), true);

    const replacementReceipt = reopened.apply(add(highest.name));
    const replacement = sheets(reopened).find(sheet => sheet.name === highest.name);
    assert.ok(replacement.sheetId > abandoned.sheetId);
    assert.notEqual(replacement.relationshipId, abandoned.relationshipId);
    assert.notEqual(replacement.partPath, highest.partPath);
    assert.notEqual(replacement.partPath, abandoned.partPath);
    assert.equal(reopened.state().canRedo, false);
    for (const stale of [highest, abandoned]) rejectSelection(reopened, stale.id);
    assert.ok(replacementReceipt.replayCommand);
    const replayed = openWorkbook(removed);
    assert.throws(() => replayed.apply(replacementReceipt.replayCommand), /does not support edit command/u);
    replayed.replay(replacementReceipt.replayCommand);
    assert.deepEqual(sheets(replayed).find(sheet => sheet.id === replacement.id), replacement);
    const set = { kind: 'sheet.setCell', sheet: replacement.id, cell: 'A1', value: 'Verified replacement' };
    reopened.apply(set);
    replayed.replay(set);
    const saved = reopened.save();
    assert.deepEqual(replayed.save(), saved);
    const loaded = openWorkbook(saved);
    for (const stale of [highest, abandoned]) rejectSelection(loaded, stale.id);
    assert.equal(cell(loaded, replacement.id, 'A1').value, 'Verified replacement');
    assert.equal((await loaded.validateSchema({ part: workbookPart })).invalidParts, 0);

    // Once the sheet had been saved, saving its undo must retire the published identity too.
    const published = openWorkbook(removed);
    published.apply(add(highest.name));
    published.save();
    assert.equal(published.undo(), true);
    const undoBytes = published.save();
    assert.notDeepEqual(undoBytes, removed);
    assert.deepEqual(published.serialize(), undoBytes);
    const afterUndo = openWorkbook(undoBytes);
    afterUndo.apply(add(highest.name));
    assert.ok(sheets(afterUndo).find(sheet => sheet.name === highest.name).sheetId > abandoned.sheetId);
    if (family === 'transitional') {
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, 'xlsx-85-worksheet-identities-reopened.xlsx'), saved);
    } else {
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, 'xlsx-36-worksheet-identities-reopened.xlsx'), saved);
    }
  });
}
