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
import { setup, out, sample, save, parse, read, sha, engine, compile, fixtures, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const ledger='pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf';
const tagged='pdf-84-tagged-and-ruled-table-conversion.pdf';
const controls='pdf-51-harbor-tag-table-controls.pdf';
const columns='pdf-core-mokrew-k102-fragments-20261214-a62c.pdf';
const cells=(tree,params={})=>read(tree,{scope:'tables',limit:100,...params});
const expected=[
  [['Account','Qty','Amount','Due'],['00123','2','(42.50)','01/02/03'],['1234567890123456789','12','-13.25','2026-12-01']],
  [['Account','Qty','Amount','Due'],['00561','3','19.00','2026-12-11'],['00910','45','147.75','2026-12-12']],
  [['Shelf','Qty','Weight','Counted'],['Bay 4','5','3.75','2026-12-12'],['Bay 9','7','9.70','2026-12-13']],
  ...Array.from({length:2},()=>[['Item','Qty','Notes'],['Crates','','Lower deck\nKeep dry'],['Boxes','17','Ready']]),
];
test('PDF-K-026/111/112/113/114/115/116/117/118/120 authored, ruled, borderless, ambiguous and continuing cells',async()=>{
  const a=parse(sample(tagged));
  const all=cells(a,{lastPage:2});
  const authored=all.items.filter(c=>c.evidence==='structure');
  const ruled=all.items.filter(c=>c.evidence==='ruled');
  assert.equal(authored.length,9);
  assert.equal(ruled.length,9);
  assert.equal(authored[0].columnSpan,3);
  assert.equal(authored[0].section,'THead');
  assert.equal(authored[4].rowSpan,2);
  assert.equal(authored[4].section,'TBody');
  assert.equal(authored[6].dataType.kind,'identifier');
  assert.deepEqual(cells(a,{tableRow:4,tableColumn:1,tableId:authored[0].table}).items.map(c=>c.text),['Gannet']);
  assert.deepEqual(cells(a,{tableColumn:2,tableId:ruled[0].table}).items.map(c=>c.text),['Depth','5.25','-3']);
  assert.deepEqual(all.tableWarnings.map(w=>[w.page,w.code]),[[2,'no-reliable-grid']]);
  const negative=cells(parse(sample(columns)),{page:6});
  assert.equal(negative.items.length,0);
  assert.equal(negative.tableWarnings[0].code,'no-reliable-grid');
  const batch=cells(parse(sample(controls))).items;
  assert.equal(batch.length,4);
  assert.equal(batch[3].dataType.unit,'kg');
  assert.deepEqual(batch[3].headers,[batch[0].id]);
  assert.deepEqual(batch[3].attributes.Headers,['batch-key']);
  assert.equal(batch[3].headerSource,'Headers');
  const source=parse(sample(ledger));
  const physical=cells(source,{lastPage:5});
  assert.deepEqual(physical.tableWarnings,[]);
  const annotated=[];
  for(const [i,rows] of expected.entries()){
    const observed=physical.items.filter(c=>c.page===i+1);
    assert.deepEqual(observed.map(c=>c.text),rows.flat());
    for(const [r,row] of rows.entries()) for(const [c,value] of row.entries()){
      const result=observed.filter(x=>x.rowIndex===r+1&&x.columnIndex===c+1);
      assert.equal(result.length,1);
      const [hit]=result;
      assert.equal(hit.role,r===0?'TH':'TD');
      assert.equal(hit.text,value);
      assert.ok(hit.readOnly && !hit.editTarget);
      assert.equal(hit.evidence,i<3?'alignment':'ruled');
      assert.ok(hit.parts.every(part=>part.selection?.nodeId&&part.origin?.streamReference&&part.style));
      assert.equal(hit.widgets.length,i===3&&r===1&&c===1?1:0);
      if(hit.widgets.length) assert.equal(hit.widgets[0].name,'QtyInput');
      if(i>=3) assert.deepEqual(hit.rect,[[40,200,280][c],[570,530,490][r],[200,280,440][c],[610,570,530][r]]);
      annotated.push([hit.page,r+1,c+1,value,hit.role,hit.rect,hit.parts.map(part=>part.selection.nodeId)]);
    }
  }
  assert.equal(physical.items.length,54);
  const {items}=cells(source,{lastPage:3,combineContinuations:true,tableColumn:3});
  assert.deepEqual(items.map(c=>[c.page,c.logicalRowIndex,c.text]),[[1,1,'Amount'],[1,2,'(42.50)'],[1,3,'-13.25'],
    [2,4,'19.00'],[2,5,'147.75'],[3,1,'Weight'],[3,2,'3.75'],[3,3,'9.70']]);
  assert.equal(items[4].continuedFrom.table,items[0].table);
  assert.equal(items[5].continuedFrom,undefined);
  assert.equal(items[1].dataType.decimal,'-42.50');
  for(const index of [4,8]) assert.equal(physical.items[index].dataType.kind,'identifier');
  assert.equal(physical.items[7].dataType.kind,'date-candidate');
  assert.equal(physical.items[7].dataType.decimal,undefined);
  const ids=cells(source,{nodeId:items[1].parts[0].selection.nodeId});
  assert.deepEqual(ids.items.map(c=>c.text),['(42.50)']);
  save('tables',{sources:[ledger,tagged,columns,controls].map(f=>[f,sha(sample(f))]),annotated,authored:authored.map(c=>[c.text,c.rowIndex,c.columnIndex,c.rowSpan,c.columnSpan,c.headers]),
    linked:items.map(c=>[c.page,c.text,c.logicalTable,c.logicalRowIndex]),rejected:[all.tableWarnings,negative.tableWarnings],
    truth:{cells:annotated.length,correctText:annotated.length,correctRowColumn:annotated.length,missed:0,extra:0,correctContinuations:1,falseContinuations:0,unstructuredPages:2}});
});

test('PDF-K-118/154 field identity is distinct from a printed blank in a visually identical grid',async()=>{
  const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
  const doc=open(ledger,sample(ledger)),original=doc.ast();
  const apply=value=>doc.apply({operation:'setFormFieldValue',fieldName:'QtyInput',value});
  const field=ast=>read(ast,{scope:'fields'}).items[0];
  const page=ast=>read(ast,{scope:'text',page:5}).items.map(i=>[i.text,i.rect]);
  const originalText=page(original);
  assert.equal(field(original).value,'');
  const changed=apply('16');
  assert.deepEqual(changed.affectedPages.map(p=>p.after),[4]);
  assert.equal(field(doc.ast()).value,'16');
  doc.undo();
  assert.equal(field(doc.ast()).value,'');
  doc.redo();
  const bytes=compile(doc.ast()),actual=parse(bytes);
  assert.equal(field(actual).value,'16');
  assert.deepEqual(page(actual),originalText);
  const target=join(out,'filled.pdf');
  writeFileSync(target,bytes);
  const checked=execFileSync(verifier,['-c',String.raw`import pikepdf,sys,pymupdf
with pikepdf.open(sys.argv[1],attempt_recovery=False) as doc:
    assert not doc.check_pdf_syntax()
    assert doc.pages[3].Annots[0].V=='16' and '/Annots' not in doc.pages[4]
    assert len(doc.Root.AcroForm.Fields)==1
with pymupdf.open(sys.argv[1]) as a,pymupdf.open(sys.argv[2]) as b:
    assert [i+1 for i in range(5) if a[i].get_pixmap().samples!=b[i].get_pixmap().samples]==[4]
print('isolated')`,target,join(fixtures,ledger)],{encoding:'utf8'});
  assert.equal(checked.trim(),'isolated');
  doc.close();
});

test('PDF-K-114/117/202 export AST cells to real worksheets and reopen independently',()=>setup(async({runtime,open,send})=>{
  const report={};
  for (const name of [ledger,tagged]) {
    const {id,path}=await open(name);
    const pages=name===ledger?[1,2,3,4,5]:[1];
    const {content,pdfOutput}=await send('document.preview',{id,view:'pdf-xlsx-conversion',pages,pdfSource:'active'});
    const target=join(out,name+'.xlsx');
    const book=runtime.resources.bytes(content.resource);
    writeFileSync(target,book);
    assert.equal(sha(readFileSync(path)),sha(sample(name)));
    const reopened=JSON.parse(execFileSync(verifier,['-c',String.raw`from openpyxl import load_workbook
import sys,json
book=load_workbook(sys.argv[1])
print(json.dumps([dict(name=w.title,values=list(w.values),merges=sorted(map(str,w.merged_cells.ranges)),
    formulas=[c.coordinate for row in w.rows for c in row if c.data_type=='f']) for w in book]))`,target],{encoding:'utf8'}));
    assert.ok(reopened.every(sheet=>sheet.formulas.length===0));
    if(name===ledger) {
      assert.equal(reopened.length,5);
      for(const [i,sheet] of reopened.entries()) {
        assert.deepEqual(sheet.values.map(row=>row.map(v=>String(v??''))),expected[i]);
      }
      assert.equal(reopened[0].values[1][0],'00123');
      assert.equal(reopened[0].values[2][0],'1234567890123456789');
      assert.equal(reopened[4].values[1][1],null);
    } else {
      assert.equal(reopened.length,2);
      assert.deepEqual(reopened[0].merges,['A1:C1','A3:A4']);
      assert.equal(reopened[0].values[2][0],'Gannet');
      assert.equal(reopened[0].values[3][0],null);
    }
    report[name]={digest:sha(book),origin:pdfOutput.origin,reopened};
  }
  save('workbooks',report);
}));

test('PDF-K-029/119 re-resolve and confirm one inferred amount. Reject one extra digit before writing',()=>setup(async({open,query,send,tool})=>{
  const {id,path}=await open(ledger);
  const revision=async()=>(await send('document.status',{id})).revision;
  const request={page:1,tableRow:2,tableColumn:3};
  const cell=async id=>(await query(id,'tables',request)).items[0];
  const original=await cell(id);
  const text='123456789012';
  const change={operation:'replaceTableCellText',pageNumber:1,tableId:original.table,
    documentId:original.parts[0].selection.documentId,revision:original.parts[0].selection.revision,
    tableRow:2,tableColumn:3,confirmInferred:true,text};
  const make=edit=>({id,revision:version,edit});
  const version=await revision();
  for(const [details,reason] of [[{confirmInferred:false},/确认/],[{tableRow:1},/表头/],
    [{text:text+'3'},/边界|冲突/],[{tableId:'foreign-table'},/原生单行/]]) {
    await assert.rejects(tool('document_edit',{...make({...change,...details}),previewOnly:true,previewPage:1}),reason);
    await assert.rejects(send('document.pdfEdit',make({...change,...details})),reason);
    assert.equal(await revision(),version);
    assert.equal((await cell(id)).text,'(42.50)');
  }
  await assert.rejects(send('document.pdfEdit',make({operation:'batch',edits:[change]})),/逐格/);
  const preview=await tool('document_edit',{...make(change),previewOnly:true,previewPage:1});
  assert.equal(preview.content.canCompile,true);
  assert.equal((await cell(id)).text,'(42.50)');
  assert.equal(sha(readFileSync(path)),sha(sample(ledger)));
  await tool('document_edit',make(change));
  assert.equal((await cell(id)).text,text);
  await assert.rejects(send('document.pdfEdit',{...make(change),revision:await revision()}),/stale|修订/);
  for(const [direction,value] of [['undo','(42.50)'],['redo',text]]) {
    await send('document.command',{id,direction});
    assert.equal((await cell(id)).text,value);
  }
  await send('document.save',{id});
  await send('document.discard',{id});
  const reopened=await send('document.open',{path,editor:true});
  assert.equal((await cell(reopened.id)).text,text);
  const result=join(out,'replaced.pdf');
  writeFileSync(result,readFileSync(path));
  const oracle=JSON.parse(execFileSync(verifier,['-c',String.raw`import pymupdf,pikepdf,sys,json
with pikepdf.open(sys.argv[2],attempt_recovery=False) as d:
    assert not d.check_pdf_syntax()
with pymupdf.open(sys.argv[1]) as a,pymupdf.open(sys.argv[2]) as b:
    assert len(a)==len(b)==5
    assert a[0].get_drawings()==b[0].get_drawings()
    words=lambda p:[v[:5] for v in p.get_text('words')]
    before,after=words(a[0]),words(b[0])
    assert len(before)==len(after)
    changed=[(x,y) for x,y in zip(before,after) if x!=y]
    (x,y),=changed
    assert x[-1]=='(42.50)' and y[-1]==sys.argv[3] and x[:2]==y[:2]
    assert all(a[i].get_pixmap().samples==b[i].get_pixmap().samples for i in range(1,5))
    print(json.dumps(dict(changed=changed,otherWords=len(before)-1,unchangedPages=4)))`,join(fixtures,ledger),result,text],{encoding:'utf8'}));
  save('inferred-edit',{cellId:original.id,rect:original.rect,before:sha(sample(ledger)),after:sha(readFileSync(path)),
    overflowRejected:text+'3',changed:preview.content.changes,oracle});
}));
