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
import test from 'node:test';
import { WorkbookPresence } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/sheet-presence.js';
import { relocateSheetSelection } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-presence.js';

const sheet='workbook:sheet:1';
const at=(row,column)=>({row,column});
const cell=(row,column)=>({sheet,active:at(row,column),origin:at(row,column),extent:at(row,column),additional:[]});
const local={client:'client-a',revision:5,name:'Ada',selection:cell(5,3)};
const other={client:'client-b',revision:5,name:'Lin',selection:{...cell(8,7),extent:at(4,2)}};

test('XLSX presence stays scoped to the live document, expires and never republishes a stale selection',()=>{
  const rooms=new WorkbookPresence();
  assert.deepEqual(rooms.sync('doc1',5,local,50).peers,[]);
  const [ada]=rooms.sync('doc1',5,other,100).peers;
  assert.equal(ada.name,'Ada');
  const [lin]=rooms.sync('doc1',5,local,125).peers;
  assert.deepEqual([lin.start,lin.end],[at(4,2),at(8,7)]);
  assert.notEqual(lin.color,ada.color);
  assert.deepEqual(rooms.sync('doc2',5,local,150).peers,[]);
  assert.deepEqual(rooms.sync('doc1',6,other,155).peers,[]);
  assert.throws(()=>rooms.sync('doc1',5,{...other,selection:cell(0,3)},200));
  assert.deepEqual(rooms.sync('doc1',5,local,12101).peers,[]);
  rooms.sync('doc1',5,other,12105);
  rooms.sync('doc1',5,{client:other.client,leave:true},12106);
  assert.deepEqual(rooms.sync('doc1',5,local,12110).peers,[]);
});

function revision(command) {
  const rooms=new WorkbookPresence();
  rooms.sync('main',5,local,0);
  rooms.record('main',6,command,false);
  rooms.record('main',7,command,true);
  const steps=(since,until)=>rooms.sync('main',7,{client:local.client,since,until},100).changes;
  const forward=steps(5,6),backward=steps(6,7);
  return {forward,backward,move:anchor=>relocateSheetSelection(anchor,forward),
    undo:anchor=>relocateSheetSelection(anchor,backward)};
}

test('XLSX remote batched edits relocate all endpoints in order and undo in reverse, without sending cell contents',()=>{
  const result=revision({kind:'document.batch',commands:[
    {kind:'sheet.setCell',sheet,cell:'A1',value:'private note'},
    {kind:'sheet.insertRows',sheetId:sheet,beforeRow:5,count:3},
    {kind:'sheet.insertCells',sheetId:sheet,range:'B8:C8',direction:'right'},
    {kind:'sheet.deleteColumns',sheetId:sheet,startColumn:2,count:1},
  ]});
  assert.equal(result.forward.length,3);
  assert.doesNotMatch(JSON.stringify(result.forward),/private note|setCell/u);
  const initial={...cell(5,3),extent:at(8,6),additional:[{start:at(10,3),end:at(12,5)}]};
  const projected=result.move(initial);
  assert.deepEqual(projected.active,at(8,4));
  assert.deepEqual(projected.extent,at(11,5));
  assert.deepEqual(projected.additional,[{start:at(13,2),end:at(15,4)}]);
  assert.deepEqual(result.undo(projected),initial);
});

test('XLSX remote axis moves, cross-sheet cuts, deletions and bounds keep a valid logical cell',()=>{
  for(const before of [2,12]) {
    const result=revision({kind:'sheet.moveRows',sheetId:sheet,startRow:5,count:3,before});
    for (let row=1;row<18;row++) assert.deepEqual(result.undo(result.move(cell(row,2))),cell(row,2));
  }
  const cut=revision({kind:'sheet.moveRange',sourceSheetId:sheet,destinationSheetId:'other',range:'B4:D6',destinationCell:'F3'});
  assert.deepEqual(cut.move(cell(5,3)),{...cell(4,7),sheet:'other'});
  assert.deepEqual(cut.undo(cut.move(cell(5,3))),cell(5,3));
  assert.deepEqual(cut.move(cell(2,3)),cell(2,3));
  const remove=revision({kind:'sheet.deleteRows',sheetId:sheet,startRow:5,count:5});
  assert.deepEqual(remove.move(cell(7,4)),cell(5,4));
  const insert=revision({kind:'sheet.insertColumns',sheetId:sheet,beforeColumn:4,count:3});
  assert.deepEqual(insert.move(cell(7,16384)),cell(7,16384));
});
