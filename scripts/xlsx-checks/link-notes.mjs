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
import { installed, documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { resolve } from 'node:path';
import { readFileSync, readdirSync } from 'node:fs';
import { unzipSync,zipSync } from 'fflate';
import { createXlsxDocumentSession, createEmptyXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'link-notes');

const fixtures = checkFiles.fixtures;
const {inspectOoxmlRelationshipGraph} = await installed('document/dist/opc/ooxml/relationships.js');
const opts = {preview:false};
const blank = () => createEmptyXlsxDocumentSession('notes.xlsx',opts);
const open = bytes => createXlsxDocumentSession('notes.xlsx',bytes,opts);
const sid = 'workbook:sheet:1', page = 'xl/worksheets/sheet1.xml', rels = 'xl/worksheets/_rels/sheet1.xml.rels';
const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const grid = doc => doc.ast().worksheets.get(sid);
const text = bytes => Buffer.from(bytes).toString();
const zip = data => Buffer.from(zipSync(data));
const link = (range,options) => ({kind:'sheet.setHyperlink',sheetId:sid,range,...options});
const rich = {kind:'rich',runs:[{text:'Text '},{text:'中文',properties:{bold:true}}]};
const note = (cell,author='Author',body=rich) => ({kind:'sheet.setComment',sheetId:sid,cell,author,text:body});
const target = 'https://example.invalid/a?q=2&x=1#view';
const compiled = doc => doc.compile({mode:'full'}).bytes;
const again = doc => open(compiled(doc));
const mutate = (parts,part,from,to) => {
  const body = text(parts[part]);
  assert.ok(body.includes(from),from);
  return {...parts,[part]:Buffer.from(body.replace(from,to))};
};
const change = (kind,range,destinationCell) => ({kind,sourceSheetId:sid,destinationSheetId:sid,range,destinationCell});
const set = (cell,value) => ({kind:'sheet.setCell',sheet:sid,cell,value});
test('S-33 C-052 separate internal locations, link IDs, display and tooltip, no dangling links on replacement or removal',()=>{
  const book=blank();
  book.apply(link('A1',{location:'Sheet1!B3',display:'Jump',tooltip:'Internal'}));
  const external = {target,display:'Label',tooltip:'To file',location:'Other!A1'};
  book.apply(link('B2:C2',external));
  book.apply(link('D2',external));
  const second=again(book);
  const [a,b,c]=grid(second).hyperlinks;
  assert.deepEqual([a.reference,a.location,a.display,a.tooltip,a.kind,a.relationshipId],['A1','Sheet1!B3','Jump','Internal','internal',undefined]);
  assert.deepEqual([b.reference,b.location,b.display,b.tooltip,b.kind,b.target],['B2:C2','Other!A1','Label','To file','external',target]);
  assert.ok(b.relationshipId);
  assert.equal(b.relationshipId,c.relationshipId);
  second.apply(link('B2:C2',{location:'Sheet1!E4'}));
  second.apply(link('D2',{target:'https://example.invalid/new'}));
  const third=again(second);
  assert.deepEqual(grid(third).hyperlinks.map(x=>x.kind),['internal','internal','external']);
  assert.equal(third.ast().source.relationships.filter(r=>r.type===office+'/hyperlink').length,1);
  for(const range of ['A1','B2:C2','D2']) third.apply({kind:'sheet.deleteHyperlink',sheetId:sid,range});
  const clean=again(third);
  assert.equal(grid(clean).hyperlinks.length,0);
  assert.equal(clean.ast().source.relationships.filter(r=>r.type===office+'/hyperlink').length,0);
});

test('S-33 §15.3 internal part hyperlink survives write and reopen, missing targets and invalid refs are diagnosed',()=>{
  const doc=blank();
  doc.apply(link('A1',{target:'https://example.invalid/'}));
  const data=unzipSync(compiled(doc));
  const inner = mutate(mutate(data,rels,'https://example.invalid/','#A2'),rels,'TargetMode="External"','TargetMode="Internal"');
  const book=open(zip(inner));
  book.apply(set('C1',3));
  for(const current of [book,again(book)]) {
    const h=grid(current).hyperlinks[0];
    assert.deepEqual([h.kind,h.target,h.internalPart],['internal',undefined,page+'#A2']);
  }
  for (const [part,from,to,reason] of [
    [rels,'#A2','absent.xml#A2',/missing/],
    [rels,office+'/hyperlink','urn:wrong',/type/],
    [page,'ref="A1"','ref="XFE1"',/outside/],
    [page,'ref="A1"','',/ref is required/],
  ]) {
    const broken=open(zip(mutate(inner,part,from,to)));
    assert.ok(broken.ast().parseDiagnostics.some(d=>reason.test(d.message)),JSON.stringify(broken.ast().parseDiagnostics));
  }
});

test('C-052 rich notes, VML boxes and links follow copy, cut and sort, remove the last author and parts cleanly',()=>{
  const doc=blank();
  const check=(book, refs)=>{
    const model=grid(book);
    assert.deepEqual(model.comments.map(c=>c.reference),refs);
    assert.deepEqual(model.hyperlinks.map(c=>c.reference),refs);
    for (const c of model.comments) {
      assert.equal(c.author.name,'Author');
      assert.equal(c.text.text,'Text 中文');
      assert.equal(c.text.runs.length,2);
      assert.equal(c.text.runs[1].properties.bold,true);
      assert.equal(c.presentation.kind,'vml-note');
      assert.ok(c.presentation.anchor.to.column>c.presentation.anchor.from.column);
    }
    for(const h of model.hyperlinks) assert.deepEqual([h.target,h.display,h.tooltip],[target,'Caption','tip']);
  };
  for(const cmd of [set('A1',2),set('A2',1),set('B1','Title'),link('B1',{target,tooltip:'tip',display:'Caption'}),note('B1')]) doc.apply(cmd);
  for(const [cmd,refs] of [
    [change('sheet.copyRange','A1:B1','A4'),['B1','B4']],
    [change('sheet.moveRange','A4:B4','A6'),['B1','B6']],
    [{kind:'sheet.sortRange',sheetId:sid,range:'A1:B2',keys:[{column:1,order:'ascending'}]},['B2','B6']],
  ]) {
    doc.apply(cmd);
    check(again(doc),refs);
  }
  const before=grid(doc).comments[0];
  doc.apply({kind:'sheet.setCommentLayout',sheetId:sid,cell:'B2',visible:true});
  assert.deepEqual(grid(doc).comments[0].text,before.text);
  doc.apply(note('B2','Editor',{kind:'plain',text:'Updated'}));
  const after=grid(again(doc)).comments[0];
  assert.deepEqual([after.author.name,after.text.text,after.presentation.visible],['Editor','Updated',true]);
  doc.apply({kind:'sheet.deleteComment',sheetId:sid,cell:'B6'});
  assert.equal(grid(again(doc)).comments[0].authorId,0);
  doc.apply({kind:'sheet.deleteComment',sheetId:sid,cell:'B2'});
  const parts=unzipSync(compiled(doc));
  assert.deepEqual(inspectOoxmlRelationshipGraph(new Map(Object.entries(parts))).issues,[]);
  assert.ok(!Object.keys(parts).some(p=>p.includes('comments/') || p.endsWith('.vml')));
});

const marker=(name,col,row)=>`<xdr:${name}><xdr:col>${col}</xdr:col><xdr:colOff>1200</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>3500</xdr:rowOff></xdr:${name}>`;
function anchored(strict,modern) {
  let parts=unzipSync(blank().serialize());
  if(strict) for(const [path,bytes] of Object.entries(parts)) {
    parts[path]=Buffer.from(text(bytes).replaceAll(ns,'http://purl.oclc.org/ooxml/spreadsheetml/main')
      .replaceAll(office,'http://purl.oclc.org/ooxml/officeDocument/relationships'));
  }
  const doc=open(zip(parts));
  doc.apply(note('B2'));
  const part=grid(doc).commentsPartPath;
  parts=unzipSync(compiled(doc));
  const xdr=strict ? 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing' : 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const pr=`<commentPr xmlns:xdr="${xdr}" ${modern?'colHidden="true" rowHidden="1" uiObject="true"':''}><anchor moveWithCells="1" ${modern?'z-order="3"':''}>${marker('from',1,1)}${marker('to',4,5)}</anchor></commentPr>`;
  parts=mutate(parts,part,'</comment>',pr+'</comment>');
  parts=mutate(parts,page,'<sheetData/>','<cols><col min="2" max="2" hidden="1"/></cols><sheetData><row r="2" hidden="1"/></sheetData>');
  return {part,parts};
}
for(const strict of [false,true]) for(const modern of [false,true]) test('S-33 S-P03 hidden anchor and note text '+(strict?'Strict':'Transitional')+(modern?' 2026':' defaults'),async()=>{
  const {part,parts}=anchored(strict,modern);
  const doc=open(zip(parts));
  const original=grid(doc).comments[0];
  const {anchor,colHidden,rowHidden,uiObject}=original.properties;
  assert.deepEqual([colHidden,rowHidden,uiObject],[modern,modern,modern]);
  assert.deepEqual([anchor.moveWithCells,anchor.sizeWithCells,anchor.zOrder],[true,false,modern?3:0]);
  assert.deepEqual(anchor.from,{column:1,columnOffset:1200,row:1,rowOffset:3500});
  doc.apply(note('B2','New',{kind:'plain',text:'Revised'}));
  const saved=compiled(doc);
  const reopened=open(saved);
  const current=grid(reopened).comments[0];
  assert.deepEqual(current.properties,original.properties);
  assert.deepEqual(current.presentation,original.presentation);
  assert.equal(current.text.text,'Revised');
  assert.equal(current.author.name,'New');
  if(strict) assert.ok(!Object.keys(unzipSync(saved)).some(name=>name.endsWith('.vml')));
  if(!modern) {
    const report=await reopened.validateSchema({part});
    assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
    assert.equal(report.checkedParts,1);
  }
});

test('S-P03 every comments part and every note in the seven original workbooks survives full compilation',()=>{
  let parts=0, notes=0, vml=0;
  const originals = readdirSync(fixtures).filter(name=>/^xlsx-(?:04|56|78|104|107|120|135)-.*\.xlsx$/u.test(name));
  const collect = doc => [...doc.ast().worksheets.values()].filter(s=>s.commentsPartPath)
    .map(s=>({part:s.commentsPartPath,items:s.comments.map(note=>({
      ref:note.reference,authorId:note.authorId,name:note.author.name,text:note.text.text,runs:note.text.runs,box:note.presentation,
    }))}));
  for(const name of originals){
    const doc=open(readFileSync(resolve(fixtures,name)));
    const expected=collect(doc);
    assert.deepEqual(collect(again(doc)),expected,name);
    for(const group of expected) {
      parts++;
      for(const row of group.items){
        notes++;
        assert.match(row.ref,/^[A-Z]+[1-9]\d*$/u);
        assert.equal(typeof row.name,'string');
        assert.ok(Number.isInteger(row.authorId));
        assert.equal(typeof row.text,'string');
        if(row.box.kind==='vml-note'){
          vml++;
          assert.ok(row.box.anchor.from && row.box.anchor.to);
        } else assert.equal(row.box.kind,'missing');
      }
    }
  }
  assert.equal(parts,8);
  console.log({parts,notes,vml});
});

test('S-P03 corrupt author, grammar, markers, flags and cell bindings are diagnosed',()=>{
  const {part,parts}=anchored(false,true);
  const measured=open(zip(mutate(parts,part,'>1200<','>1pt<')));
  assert.equal(grid(measured).comments[0].properties.anchor.from.columnOffset,12700);
  for (const [from,to,reason] of [
    ['authorId="0"','authorId="5"',/authorId/],
    ['authorId="0"','authorId="-1"',/authorId/],
    ['authorId="0"','',/authorId/],
    ['</authors>','<author>Author</author></authors>',/unique/],
    ['ref="B2"','ref="A2:B2"',/single cell/],
    ['ref="B2"','ref="G2"',/no corresponding comment/],
    ['rowHidden="1"','rowHidden="wrong"',/rowHidden/],
    ['uiObject="true"','textHAlign="unknown"',/alignment/],
    ['z-order="3"','z-order="-1"',/z-order/],
    ['<xdr:row>1</xdr:row>','<xdr:row>1048576</xdr:row>',/anchor/],
    ['</text>','</text><text/>',/exactly one/],
    ['</comment>','<commentPr/></comment>',/child order/],
  ]) {
    const bad=open(zip(mutate(parts,part,from,to)));
    assert.ok(bad.ast().parseDiagnostics.some(d=>reason.test(d.message)),JSON.stringify(bad.ast().parseDiagnostics));
  }
});
