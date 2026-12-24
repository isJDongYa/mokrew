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
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as session } from '../xlsx-session.mjs';

const first='workbook:sheet:1', rates='workbook:sheet:2';
const open=bytes=>session('records.xlsx',bytes,{preview:false});
const sheet=doc=>doc.ast().worksheets.get(first);
const cell=(doc,ref)=>sheet(doc).cells.find(c=>c.reference===ref);
const view=(doc,address,sheetId=first)=>doc.readWorkbookView({view:'xlsx-agent-ast',
  selector:{scope:'cell',sheetId,cell:address}}).xlsx.cell;
const edit=(name,fields)=>({kind:'sheet.'+name,sheetId:first,...fields});
const formula=(cell,text,sheet=first)=>({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text}});
const key=(column,order='ascending')=>({column,order});
const raw=[
  ['blank',null,1],['a',2,1],['text','Zulu',2],['bool',true,4],['b',2,3],
  ['date',null,4],['err1',null,1],['false',false,5],['num',10000,2],
  ['literal','FALSE',1],['c',2,3],['err2',null,2],['numText','2',1],['blank2',null,5],
];
const range='A1:F'+(raw.length+1);
const command=keys=>edit('sortRange',{range,hasHeader:true,keys});
const target='https://example.invalid/blank';
const primary=row=>'IF(Rates!$A$1=2,B'+row+',0)';
const secondary=row=>'D'+row+'+Rates!A'+row;

function seed(system) {
  const original=blank('seed.xlsx',{preview:false});
  const parts=unzipSync(original.serialize());
  original.close();
  if(system==='1904') parts['xl/workbook.xml']=strToU8(strFromU8(parts['xl/workbook.xml'])
    .replace('<bookViews>','<workbookPr date1904="1"/><bookViews>'));
  const doc=open(zipSync(parts));
  assert.equal(doc.ast().workbook.properties.dateSystem,system);
  doc.apply({kind:'workbook.addSheet',name:'Rates'});
  doc.apply({kind:'document.batch',commands:[
    {kind:'sheet.setRange',sheet:rates,startCell:'A1',values:[[2],...raw.map((_,i)=>[(i+2)*10])]},
    {kind:'sheet.setRange',sheet:first,startCell:'A1',
      values:[['ID','Raw','Formula','Rank','Offset','Thread','Fixed'],
        ...raw.map(([id,value,n],i)=>[id,value,null,n,null,id+'-msg',i+2])]},
    edit('setTypedCell',{cell:'B7',content:{kind:'date',iso:'1904-01-02'}}),
    edit('setTypedCell',{cell:'B8',content:{kind:'error',code:'#VALUE!'}}),
    edit('setTypedCell',{cell:'B13',content:{kind:'error',code:'#DIV/0!'}}),
    ...raw.flatMap(([id],i)=>[formula('E'+(i+2),secondary(i+2)),
      ...id.startsWith('blank')?[]:[formula('C'+(i+2),primary(i+2))]]),
    formula('B1','Sheet1!D2',rates),
  ]});
  doc.apply(edit('setRangeStyle',{range:'D2',style:{font:{bold:true},numberFormat:'0.0'}}));
  doc.apply(edit('setHyperlink',{range:'A2',target,tooltip:'Blank key'}));
  doc.apply(edit('setComment',{cell:'E2',author:'Editor',text:{kind:'plain',text:'Record note'}}));
  const thread={cell:'F2',text:'Discussion',createdAt:'2026-12-02T12:15:00.000Z',
    author:{displayName:'Local',userId:'Local',providerId:'None'}};
  doc.apply(edit('addThreadedComment',thread));
  const parentId=sheet(doc).reviewConversations[0].messages[0].id;
  doc.apply(edit('addThreadedComment',{...thread,text:'Reply',parentId,createdAt:'2026-12-02T12:17:00.000Z'}));
  const bytes=doc.serialize();
  doc.close();
  return bytes;
}

const data=new Map();
function source(system='1900'){
  if(!data.has(system)) data.set(system,seed(system));
  return data.get(system);
}
const ids=doc=>raw.map((_,i)=>cell(doc,'A'+(i+2)).content.value.text);
const mixed=[
  ['1900',[key(2)],'a b c date num numText literal text false bool err1 err2 blank blank2'],
  ['1904',[key(3)],'date a b c num numText literal text false bool err1 err2 blank blank2'],
  ['1900',[key(3),key(4,'descending')],'b c a date num numText literal text false bool err2 err1 blank2 blank'],
  ['1904',[key(2,'descending'),key(4)],'err1 err2 bool false text literal numText num a b c date blank blank2'],
];
for (const [system,keys,expected] of mixed) test('C-082 '+system+' mixed typed records '+JSON.stringify(keys),()=>{
  const doc=open(source(system));
  const before=doc.ast(), style=cell(doc,'D2').styleIndex;
  const messages=sheet(doc).reviewConversations[0].messages;
  assert.ok(style>0);
  const original=new Map(raw.map(([id],i)=>[id,cell(doc,'B'+(i+2))?.content]));
  const check=book=>{
    const order=expected.split(' ');
    assert.deepEqual(ids(book),order);
    assert.equal(view(book,'A1').value,'ID');
    assert.equal(view(book,'B1',rates).value,raw.find(([id])=>id===order[0])[2]);
    for(const [i,id] of order.entries()) {
      const row=i+2;
      const rank=raw.find(([k])=>k===id)[2];
      assert.deepEqual(cell(book,'B'+row)?.content,original.get(id));
      assert.equal(cell(book,'C'+row)?.formula?.text,id.startsWith('blank')?undefined:primary(row));
      assert.equal(view(book,'D'+row).value,rank);
      assert.equal(cell(book,'E'+row).formula.text,secondary(row));
      assert.equal(view(book,'E'+row).value,rank+row*10);
      assert.equal(view(book,'F'+row).value,id+'-msg');
      assert.equal(view(book,'G'+row).value,row);
    }
    const row=order.indexOf('blank')+2;
    assert.equal(cell(book,'D'+row).styleIndex,style);
    const model=sheet(book);
    assert.deepEqual(model.hyperlinks.map(h=>[h.reference,h.target,h.tooltip]),[['A'+row,target,'Blank key']]);
    const note=model.comments.find(c=>c.author.name==='Editor');
    assert.deepEqual([note.reference,note.text.text,note.presentation.anchor.from.row],['E'+row,'Record note',row-1]);
    assert.deepEqual(model.threadedComments.map(c=>c.reference),['F'+row,'F'+row]);
    const conversation=model.reviewConversations[0];
    assert.equal(conversation.reference,'F'+row);
    assert.deepEqual(conversation.messages,messages.map(m=>({...m,reference:'F'+row})));
    assert.deepEqual(model.sortState.conditions.map(c=>[c.reference,c.descending]),keys.map(k=>{
      const letter=String.fromCharCode(64+k.column);
      return [letter+'2:'+letter+(raw.length+1),k.order==='descending'];
    }));
  };
  doc.apply(command(keys));
  check(doc);
  assert.ok(doc.undo());
  assert.equal(doc.ast(),before);
  assert.deepEqual(ids(doc),raw.map(r=>r[0]));
  assert.ok(doc.redo());
  check(doc);
  for(const mode of ['incremental','full']) {
    const reopened=open(doc.compile({mode}).bytes);
    check(reopened);
    reopened.close();
  }
  doc.close();
});

test('C-082 hidden record remains in place and split hyperlinks reject without changes',()=>{
  const doc=open(source());
  doc.apply(edit('setRowProperties',{row:3,hidden:true}));
  doc.apply(command([key(2)]));
  const reopened=open(doc.serialize());
  assert.deepEqual(ids(reopened),'b a c date num numText literal text false bool err1 err2 blank blank2'.split(' '));
  assert.deepEqual(sheet(reopened).rows.filter(r=>r.hidden).map(r=>r.index),[3]);
  assert.ok(doc.undo());
  doc.apply(edit('setHyperlink',{range:'D4:D5',location:'Rates!A2'}));
  const before=doc.ast();
  assert.throws(()=>doc.apply(command([key(2)])),{code:'XLSX_SPLIT_HYPERLINK',range:'D4:D5'});
  assert.equal(doc.ast(),before);
  reopened.close();
  doc.close();
});

for(const reason of ['missing-result','stale-cache']) test('C-082 rejects invalid formula keys before sorting '+reason,()=>{
  const parts=unzipSync(source());
  const path='xl/worksheets/sheet1.xml', xml=strFromU8(parts[path]);
  const expected='<f>'+primary(3)+'</f>';
  assert.ok(xml.includes(expected+'<v>2</v>'));
  parts[path]=strToU8(xml.replace(expected+'<v>2</v>',expected+(reason==='missing-result'?'':'<v>99</v>')));
  const doc=open(zipSync(parts)), before=doc.ast();
  assert.throws(()=>doc.apply(command([key(3)])),{code:'XLSX_VALUE_UNAVAILABLE',cell:'C3',reason});
  assert.equal(doc.ast(),before);
  doc.close();
});
