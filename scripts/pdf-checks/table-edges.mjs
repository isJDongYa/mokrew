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
import { compile, engine, fixtures, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const name='pdf-core-mokrew-k115-table-boundaries-20261214-63a9.pdf';
const controls='pdf-51-harbor-tag-table-controls.pdf';
const cells=(tree,page=1)=>read(tree,{scope:'tables',page,limit:100});
const python=(command,...args)=>JSON.parse(execFileSync(verifier,
  ['-c',command,...args],{encoding:'utf8'}));
test('PDF-K-111/114 keep malformed header sources, incorrect parents, holes and nested tables visible',()=>{
  const cases=python(`import pikepdf as p,sys,json,pathlib
out=pathlib.Path(sys.argv[2])
cases=['duplicate','parent','missing','target','repeat','absent','role','span','repeatedChild','nested']
for case in cases:
 with p.open(sys.argv[1]) as d:
  table,row1,row2,header,second,a,b=[d.get_object((n,0)) for n in range(11,18)]
  if case=='duplicate':second.ID=header.ID
  if case=='parent':b.P=row1
  if case=='missing':b.A.Headers=p.Array(['nonexistent'])
  if case=='repeat':b.A.Headers=p.Array(['batch-key','batch-key'])
  if case=='target':
   a.ID=p.String('body')
   b.A.Headers=p.Array(['body'])
  if case=='absent':row2.K=p.Array([b])
  if case=='role':a.S=p.Name.P
  if case=='span':b.A.RowSpan=2
  if case=='repeatedChild':row2.K=p.Array([a,b,b])
  if case=='nested':
   def kid(parent,tag):
    return d.make_indirect(p.Dictionary(Type=p.Name.StructElem,P=parent,S=p.Name('/'+tag),Pg=d.pages[0].obj))
   grid=kid(b,'Table')
   row=kid(grid,'TR')
   left,right=[kid(row,'TD') for i in range(2)]
   left.ActualText=p.String('nested detail')
   row.K=p.Array([left,right])
   grid.K=p.Array([row])
   b.K=p.Array([4,grid])
  d.save(out/(case+'.pdf'))
print(json.dumps(cases))`,join(fixtures,controls),out);
  const expected={duplicate:['duplicate-id','ambiguous-header'],parent:['wrong-parent'],missing:['missing-header'],
    repeat:['repeated-header'],target:['invalid-header-target'],absent:['missing-cell'],role:['invalid-cell-role','missing-cell'],
    span:['row-span-overflow'],repeatedChild:['repeated-child'],nested:[]};
  const report={};
  for(const tag of cases) {
    const bytes=readFileSync(join(out,tag+'.pdf'));
    const {items,tableWarnings}=cells(parse(bytes));
    const warnings=tableWarnings.map(w=>w.code);
    const data=items.find(c=>c.text==='940 kg');
    report[tag]={digest:sha(bytes),tableWarnings,cells:items.map(c=>[c.id,c.text,c.table,c.parentCell,c.headers,c.attributes])};
    save('defects',report);
    for(const code of expected[tag])assert.ok(warnings.includes(code),tag+' '+JSON.stringify(warnings));
    assert.ok(data,tag);
    if(['duplicate','target','missing'].includes(tag)){
      assert.equal(data.headers.length,0);
      assert.equal(data.attributes.Headers.length,1);
    }
    if(tag==='nested'){
      assert.deepEqual(warnings,[]);
      assert.equal(items.length,6);
      const inner=items.filter(c=>c.parentCell===data.id);
      assert.deepEqual(inner.map(c=>c.text),['nested detail','']);
      assert.ok(inner.every(c=>c.table!==data.table&&c.parentTable===data.table));
    }
  }
});

test('PDF-K-112/113/114/115 independent fills, exact glyphs, leader dots and incomplete rows',()=>{
  const tree=parse(sample(name));
  const pages=Array.from({length:8},(_,i)=>cells(tree,i+1));
  const [fill,clean,risk,prices,toc,weak,widgets]=pages;
  assert.equal(fill.items.length,9);
  assert.ok(fill.items.every(c=>c.evidence==='filled'));
  assert.deepEqual(fill.items.map(c=>c.text),['Item','Qty','Note','Crates','  ','Hold','Boxes','','Ready']);
  assert.deepEqual([4,7].map(i=>fill.items[i].dataType.kind),['whitespace','missing']);
  for(const [i,cell] of fill.items.entries())assert.deepEqual(cell.rect,clean.items[i].rect);
  const parts=clean.items.slice(3,5).map(c=>c.parts[0]);
  assert.ok(parts.every(p=>p.readOnly&&!p.editTarget&&p.split.basis==='glyph-and-grapheme'));
  assert.deepEqual(parts.map(p=>[p.text,p.start,p.end,p.selection.start,p.selection.end,p.rect]),[
    ['ABC',0,3,0,3,[182,567,200,577]],['123',3,6,3,6,[200,567,218,577]]]);
  assert.equal(parts[0].selection.nodeId,parts[1].selection.nodeId);
  const original=read(tree,{scope:'text',page:2}).items.find(i=>i.text==='ABC123');
  assert.deepEqual(parts[0].split.operand,original.astSelection);
  assert.deepEqual(parts[1].origin,original.contentSource);
  assert.deepEqual(read(tree,{scope:'tables',page:2,nodeId:parts[1].selection.nodeId}).items.map(i=>i.text),['ABC','123']);
  const [warning]=risk.tableWarnings;
  assert.equal(warning.code,'crosses-cell-boundary');
  assert.equal(warning.text,'ABC123');
  assert.deepEqual(warning.parts[0].rect,[185,567,221,577]);
  assert.ok(risk.items.every(c=>c.confidence==='review'));
  assert.deepEqual(prices.items.map(i=>i.text),['Product','Price','Ticket','$9.90','Guide','$14.95']);
  assert.ok(prices.items.every(i=>i.evidence==='price-list'));
  for(const [page,reason] of [[toc,'directory-leaders'],[weak,'too-few-rows']]){
    assert.equal(page.items.length,0);
    assert.equal(page.tableWarnings[0].reason,reason);
    assert.equal(page.tableWarnings[0].candidateRect.length,4);
    assert.ok(page.fragments.length&&page.fragments.every(f=>f.selection.nodeId));
  }
  assert.deepEqual(widgets.items.flatMap(c=>c.widgets.map(w=>[w.role,w.action,w.name])),
    [['form-field','setFormFieldValue','QtyField'],['signature','sign','SignHere']]);
  assert.deepEqual(widgets.items.slice(7).map(c=>[c.paperRole,c.widgets.length]),[['blank',0],['placeholder',0]]);
  save('boundaries',{source:name,sha:sha(sample(name)),pages});
});

test('PDF-K-118 only change the intended field, preserve the native signature and printed blanks',async()=>{
  const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
  const doc=open(name,sample(name));
  const values=ast=>read(ast,{scope:'fields'}).items.map(f=>[f.name,f.value??null]);
  const before=values(doc.ast()),printed=cells(doc.ast(),7).items.map(c=>c.text);
  const record={before,printed};
  try{
    assert.deepEqual(before,[['QtyField',''],['SignHere',null]]);
    const effect=doc.apply({operation:'setFormFieldValue',fieldName:'QtyField',value:'16'});
    assert.deepEqual(effect.affectedPages.map(p=>p.after),[7]);
    record.after=values(doc.ast());
    assert.deepEqual(record.after,[['QtyField','16'],['SignHere',null]]);
    doc.undo();
    assert.deepEqual(values(doc.ast()),before);
    doc.redo();
    assert.deepEqual(values(doc.ast()),record.after);
    const target=join(out,'filled.pdf');
    writeFileSync(target,compile(doc.ast()));
    doc.close();
    const saved=parse(readFileSync(target));
    assert.deepEqual(values(saved),record.after);
    assert.deepEqual(cells(saved,7).items.map(c=>c.text),printed);
    record.inspection=python(`import pikepdf,sys,json
with pikepdf.open(sys.argv[1],attempt_recovery=False) as d,pikepdf.open(sys.argv[2]) as src:
 assert not d.check_pdf_syntax()
 tx,sig=d.Root.AcroForm.Fields
 assert str(tx.V)=='16' and sig.FT=='/Sig' and '/V' not in sig
 assert len(d.pages[6].Annots)==2
 assert all(p.Contents.read_bytes()==q.Contents.read_bytes() for p,q in zip(d.pages,src.pages))
 print(json.dumps(dict(field=str(tx.T),signature=str(sig.T),unchangedStreams=len(d.pages))))`,target,join(fixtures,name));
    save('filled',record);
  } finally {doc.close()}
});

test('PDF-K-115/204 forbid conflicting grid exports and operand-wide edits, reopen amounts, dates and inert text',()=>setup(async({runtime,open,send,query})=>{
  const {id,path}=await open(name);
  const preview=(pages,pdfCellMode)=>send('document.preview',{id,pages,view:'pdf-xlsx-conversion',pdfSource:'active',pdfCellMode});
  const cell=(await query(id,'tables',{page:2,tableRow:2,tableColumn:1})).items[0];
  const {documentId,revision}=cell.parts[0].selection;
  const status=await send('document.status',{id});
  await assert.rejects(send('document.pdfEdit',{id,revision:status.revision,edit:{operation:'replaceTableCellText',
    documentId,revision,pageNumber:2,tableRow:2,tableColumn:1,tableId:cell.table,confirmInferred:true,text:'XYZ'}}),/原生|来源|编辑/);
  assert.deepEqual(await send('document.status',{id}),status);
  await assert.rejects(preview([2,3]),/冲突/);
  await assert.rejects(preview([2],'bogus'),/未知/);
  const report={};
  for(const mode of ['display','calculate','source']) {
    const {content}=await preview([1,2,4,8],mode);
    const bytes=runtime.resources.bytes(content.resource),target=join(out,mode+'.xlsx');
    writeFileSync(target,bytes);
    const sheets=python(`from openpyxl import load_workbook
import json,sys,zipfile
from xml.etree import ElementTree as ET
with zipfile.ZipFile(sys.argv[1]) as z:
 for part in z.namelist():
  if part.startswith('xl/worksheets/sheet') and part.endswith('.xml'):
   assert not ET.fromstring(z.read(part)).findall('.//{*}f')
b=load_workbook(sys.argv[1],data_only=False)
print(json.dumps([dict(name=s.title,values=list(s.values),types=[[c.data_type for c in row] for row in s.rows]) for s in b]))`,target);
    report[mode]={sha:sha(bytes),sheets};
    save('workbooks',report);
    assert.equal(sheets.length,mode==='calculate'?8:4);
    const at=i=>sheets[mode==='calculate'?i*2:i];
    assert.equal(at(0).values[1][1],'  ');
    assert.equal(at(0).values[2][1],null);
    assert.equal(at(1).values[1][0],'ABC');
    assert.equal(String(at(1).values[1][1]),'123');
    const s=at(3);
    assert.deepEqual(s.values.map(row=>row[0]),['ID','000001','123456789012345678']);
    assert.deepEqual(s.values.slice(1).map(row=>row[2]),['=2+3','+SUM(1,2)\n2026-12-14']);
    assert.deepEqual(s.types.slice(1).map(row=>row[2]),['s','s']);
    if(mode==='calculate'){
      assert.deepEqual(s.values.slice(1).map(row=>row[1]),[-27.50,18.25]);
      assert.equal(s.values[1][1]+s.values[2][1],-9.25);
      assert.equal(at(2).values[1][1],9.9);
      assert.equal(sheets[5].values[1][1],'$9.90');
      assert.equal(sheets[7].values[1][1],'-27.50');
      assert.equal(sheets[7].values[2][1],'18.25');
    } else {
      assert.equal(s.values[1][1],'-27.50');
      if(mode==='source')assert.equal(s.values[2][1],'18.25');
    }
  }
  assert.equal(sha(readFileSync(path)),sha(sample(name)));
}));

test('PDF-K-120 score individual text, roles, boundaries, omissions, extras, rejections and page links',()=>{
  const truth=JSON.parse(readFileSync(new URL('./support/table-truth.json',import.meta.url)));
  const normalized=text=>text.normalize('NFC').replace(/\s+/gu,' ').trim();
  const report=[];
  function compare(family,file,page,result,expected,box,prior,abstain){
    const remaining=new Set(result.items),details=[];
    for(const [r,row] of expected.entries())for(const [c,text] of row.entries()){
      const rect=box?.(r,c);
      const hit=[...remaining].find(cell=>cell.rowIndex===r+1&&cell.columnIndex===c+1);
      const header=result.items.find(cell=>cell.columnIndex===c+1&&cell.rowIndex===1);
      const reference={row:r+1,column:c+1,text,rect,role:r?'TD':'TH'};
      if(!hit) {details.push({reference,miss:true});continue}
      remaining.delete(hit);
      const delta=rect&&hit.rect?Math.max(...rect.map((n,i)=>Math.abs(n-hit.rect[i]))):undefined;
      const structure=hit.role===reference.role&&hit.rowSpan===1&&hit.columnSpan===1&&(!rect||delta<=1)&&
        (!r||!!header&&hit.headers.includes(header.id));
      details.push({reference,id:hit.id,actual:hit.text,rect:hit.rect,delta,structure,exact:text===hit.text,
        matched:normalized(text)===normalized(hit.text),link:hit.continuedFrom?.page??null,
        sources:hit.parts.map(p=>p.selection?.nodeId)});
    }
    const linkErrors=result.items.filter(c=>(c.continuedFrom?.page??null)!==(prior??null)).map(c=>c.id);
    const count=key=>details.filter(row=>row[key]).length;
    report.push({family,file,sha:sha(sample(file)),page,truth:details.length,missed:count('miss'),extra:remaining.size,
      matched:count('matched'),exact:count('exact'),structure:count('structure'),linkErrors,
      extraCells:[...remaining].map(c=>c.id),expectedRejection:abstain??null,rejected:result.tableWarnings.map(w=>w.code),details});
  }
  const p=truth.positive;
  compare('published',p.file,p.page,cells(parse(sample(p.file)),p.page),p.rows,
    (r,c)=>[p.x[c],p.height-p.y[r+1],p.x[c+1],p.height-p.y[r]]);
  for(const file of truth.negative)compare('published',file,1,cells(parse(sample(file))),[],null,null,'no-reliable-grid');
  const ledger='pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf';
  const rows=[
    [['Account','Qty','Amount','Due'],['00123','2','(42.50)','01/02/03'],['1234567890123456789','12','-13.25','2026-12-01']],
    [['Account','Qty','Amount','Due'],['00561','3','19.00','2026-12-11'],['00910','45','147.75','2026-12-12']],
    [['Shelf','Qty','Weight','Counted'],['Bay 4','5','3.75','2026-12-12'],['Bay 9','7','9.70','2026-12-13']],
    ...Array.from({length:2},()=>[['Item','Qty','Notes'],['Crates','','Lower deck\nKeep dry'],['Boxes','17','Ready']]),
  ];
  const pages=read(parse(sample(ledger)),{scope:'tables',lastPage:5,limit:100});
  for(const [i,expected] of rows.entries())compare('constructed',ledger,i+1,
    {items:pages.items.filter(c=>c.page===i+1),tableWarnings:pages.tableWarnings.filter(w=>w.page===i+1)},expected,
    i<3?null:(r,c)=>[[40,200,280][c],570-40*r,[200,280,440][c],610-40*r],i===1?1:null);
  const tree=parse(sample(name));
  for(const page of [5,6])compare('constructed',name,page,cells(tree,page),[],null,null,'no-reliable-grid');
  const summaries=['constructed','published'].map(family=>{
    const records=report.filter(i=>i.family===family);
    const total=key=>records.reduce((sum,r)=>sum+r[key],0);
    return {family,truth:total('truth'),omissions:total('missed'),extras:total('extra'),exact:total('exact'),
      textAccuracy:total('matched')/total('truth'),structureAccuracy:total('structure')/total('truth'),
      refusals:records.filter(i=>i.rejected.length).length,linkErrors:records.flatMap(r=>r.linkErrors).length};
  });
  save('cell-scores',{summaries,report});
  for(const record of report){
    assert.deepEqual(record.rejected,record.expectedRejection?[record.expectedRejection]:[]);
    assert.equal(record.missed+record.extra+record.linkErrors.length,0);
    assert.equal(record.matched,record.truth);
    assert.equal(record.structure,record.truth);
  }
});
