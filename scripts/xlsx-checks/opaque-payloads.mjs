import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {strToU8,strFromU8,zipSync,unzipSync} from 'fflate';
import {documentCheck} from '../document-check.mjs';
import {createXlsxDocumentSession as open,xlsxPart} from '../xlsx-session.mjs';

import {make,replacements,sheet,id,cell,linked,resource,rels} from '../xlsx-opaque-fixtures.mjs';

const {output}=documentCheck('xlsx','opaque-payloads');
const change=(cell,value)=>({kind:'sheet.setCell',sheet:id,cell,value});
const query=(book,cell)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:id,cell}}).xlsx.cell;
const rejected={code:'XLSX_OPAQUE_CELL_CONTENT'};
for(const [type,replacement] of Object.entries(replacements)) {
  test('preserves unknown cell '+type+' content across adjacent changes and rejects destructive edits',t=>{
    const bytes=make(replacement);
    const path=join(output,type+'.xlsx');
    writeFileSync(path,bytes);
    const book=open(path,bytes,{preview:false});
    t.after(()=>book.close());
    const initial=book.ast();
    assert.equal(String(query(book,'A1').value),'417');
    assert.equal(query(book,'A1').valueEditBlocked,'opaque-content');
    assert.deepEqual(Buffer.from(book.serialize()),bytes);
    assert.throws(()=>book.apply(change('A1',1209)),rejected);
    assert.throws(()=>book.apply({kind:'document.batch',commands:[change('D4',8),change('A1',null)]}),rejected);
    assert.equal(book.ast(),initial);
    assert.equal(book.undo(),false);
    book.apply(change('D4',1209));
    assert.equal(book.undo(),true);
    assert.equal(book.redo(),true);
    const saved=book.serialize();
    const parts=unzipSync(saved);
    assert.equal(strFromU8(parts[sheet]).split('unique-payload').length,2);
    for(const key of [resource,rels])if(parts[key] || unzipSync(bytes)[key])assert.deepEqual(parts[key],unzipSync(bytes)[key]);
    assert.deepEqual(readFileSync(path),bytes);
    writeFileSync(path,saved);
    const reopened=open(path,readFileSync(path),{preview:false});
    t.after(()=>reopened.close());
    assert.equal(query(reopened,'D4').value,1209);
    assert.throws(()=>reopened.apply(change('A1',9)),rejected);
    reopened.apply(change('E4',1210));
    assert.equal(query(reopened,'E4').value,1210);
  });
}

test('an extension beside the replaced value stays editable and keeps the original relationship',t=>{
  const input=make(cell.replace('</c>','<extLst><ext uri="{5ABAB842-4430-42EE-911E-5329460B650C}">'+linked+'</ext></extLst></c>'));
  const book=open('extension.xlsx',input,{preview:false});
  t.after(()=>book.close());
  book.apply(change('A1',18));
  const result=unzipSync(book.serialize());
  assert.equal(strFromU8(result[sheet]).split('unique-payload').length,2);
  assert.deepEqual(result[resource],unzipSync(input)[resource]);
  assert.deepEqual(result[rels],unzipSync(input)[rels]);
});

test('the compiler refuses dropped, duplicated, reassigned and detached opaque payloads',async t=>{
  const {checkOpaqueValues}=await xlsxPart('compiler/saveChecks.js');
  const input=make(replacements.rich);
  const book=open('payload.xlsx',input,{preview:false});
  t.after(()=>book.close());
  const before=new Map(Object.entries(unzipSync(input)));
  const xml=strFromU8(before.get(sheet));
  for(const altered of [xml.replace(linked,''),xml.replace(linked,linked+linked),xml.replace('uData','other')]){
    const output=new Map(before).set(sheet,strToU8(altered));
    assert.throws(()=>checkOpaqueValues(book.ast(),before,output,[sheet]),rejected);
  }
  const output=new Map(before);
  output.delete(resource);
  assert.throws(()=>checkOpaqueValues(book.ast(),before,output,[resource]),rejected);
  output.delete(rels);
  assert.throws(()=>checkOpaqueValues(book.ast(),before,output,[rels]),rejected);
});
