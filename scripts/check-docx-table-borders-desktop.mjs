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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { clickWordRibbon } from './docx-ribbon-controls.mjs';

const name = 'docx-73-south-reach-cell-border-priorities.docx';
const strictName = 'docx-37-canal-service-notice-strict.docx';
export const tableBorderFixtures = [name,strictName];
const paper = '.document-body .office-page[data-document-page="1"]';
const table = label => paper+' table[aria-label='+JSON.stringify(label)+']';
const collapsed = table('Collapsing border priorities');
const merged = table('Merged edge segments');
const spaced = table('Separated border cells');
const target = collapsed+' p[data-paragraph="word:para:00007310"]';
const q = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';

function computedBorders(table) {
  return Array.from(table.rows,row=>Array.from(row.cells,cell=>{
    const css=getComputedStyle(cell);
    return ['top','right','bottom','left'].map(side=>[css.getPropertyValue('border-'+side+'-style'),
      css.getPropertyValue('border-'+side+'-color')]);
  }));
}

export async function checkDocxTableBorders(context) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,passed,mouseClick,
    toggleMax,resize,project,savedChecklistSamples}=context;
  const {select,typing,roundtrip,expect}=localDocxDriver(context);
  const paint = selector => evaluate('('+computedBorders.toString()+')('+q(selector)+')');
  async function checkPaint() {
    const side = (row,cell,index) => matrix[row][cell][index];
    const matrix = await paint(collapsed);
    const blue = ['double','rgb(35, 78, 209)'];
    const green = ['solid','rgb(19, 115, 64)'];
    const red = ['solid','rgb(216, 58, 33)'];
    const violet = ['solid','rgb(161, 60, 131)'];
    assert.deepEqual(side(0,0,1),blue);
    assert.deepEqual(side(0,1,3),blue);
    assert.deepEqual(side(0,0,2),blue);
    assert.deepEqual(side(1,0,0),blue);
    assert.deepEqual(side(0,1,1),green);
    assert.deepEqual(side(0,2,3),green);
    assert.equal(side(1,0,1)[0],'hidden');
    assert.equal(side(1,1,3)[0],'hidden');
    assert.deepEqual(side(1,1,1),['solid','rgb(34, 68, 102)']);
    assert.deepEqual(side(1,1,1),side(1,2,3));
    assert.deepEqual(side(2,0,1),violet);
    assert.deepEqual(side(2,1,1),['solid','rgb(16, 16, 48)']);

    const segments=await paint(merged);
    assert.equal(segments[0][0][2][0],'none','the longer merged side defers the two different segments to their shorter opposing edges');
    assert.deepEqual(segments[1][0][0],blue);
    assert.deepEqual(segments[1][1][0],red);
    const separated=await paint(spaced);
    assert.equal(await evaluate('getComputedStyle('+q(spaced)+').borderCollapse'),'separate');
    assert.deepEqual(separated[0][0][1],red);
    assert.deepEqual(separated[0][1][3],blue);
  }
  const fixture = join(project,name);
  const xml = () => Buffer.from(unzipSync(readFileSync(fixture))['word/document.xml']).toString();
  const cssCellEdges = documentXml => [...documentXml.matchAll(/<w:tcBorders>[\s\S]*?<\/w:tcBorders>/gu)].map(result=>result[0]);
  const edited = 'Valve inspection verified';

  await resize(1560,960);
  await openOffice(name,paper);
  await until(() => evaluate('Boolean('+q(collapsed)+'&&'+q(merged)+'&&'+q(spaced)+')'),'all native shared border cases render');
  await checkPaint();
  const before = xml();
  await shot('docx-73-cell-border-priorities');

  await hit('open editable native Word table','button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean('+q('.document-ribbon:not([hidden])')+')'),'the native Word editor is ready');
  const original='Valve section';
  assert.equal(await select(target,target,0,original.length),original);
  await typing(edited);
  await expect(target,edited);
  const firstCell=w=>w.blocks.find(b=>b.type==='table').rows[0].cells[0].blocks[0].text;
  await roundtrip(w=>firstCell(w)===original,w=>firstCell(w)===edited);
  await expect(target,edited);
  await mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="视图"]');
  const grid=()=>clickWordRibbon(context,'button[aria-label="表格网格线"]');
  await grid();
  await until(()=>evaluate('!document.querySelector("[data-word-table-gridlines]")'),'edit gridlines disabled');
  await grid();
  await until(()=>evaluate('!!document.querySelector("[data-word-table-gridlines]")'),'edit gridlines enabled');
  const mergedGuide=await evaluate('getComputedStyle('+q(merged)+'.rows[0].cells[0],"::after").borderBottomWidth');
  assert.equal(mergedGuide,'0px','the editorial grid must not draw through two painted shorter edges');
  await checkPaint();
  await shot('docx-73-merged-gridlines');
  await grid();
  await checkPaint();
  await saveDocument();
  assert.deepEqual(cssCellEdges(xml()),cssCellEdges(before));
  await reopenSavedOffice(name,paper);
  await until(() => evaluate(q(target)+'?.textContent==='+JSON.stringify(edited)),'the native cell edit reopens with all neighboring borders');
  await checkPaint();
  await shot('docx-73-native-table-borders-reopened');
  if (savedChecklistSamples) copyFileSync(fixture,join(savedChecklistSamples,'docx-table-borders-saved.docx'));
  passed('DOCX-R052');
  await toggleMax(false);
  await checkStrictCell(context);
  await toggleMax(false);
  await resize(1280,900);
}

async function checkStrictCell(context) {
  const {evaluate,mouseClick,resize,project,saveDocument,reopenSavedOffice,shot,passed,until}=context;
  const {scenario,word,clickGlyph,fill,submit,modal,roundtrip,observe,record}=localDocxDriver(context);
  const {createDocxDocumentSession:open}=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
  const path=join(project,strictName);
  const grid=w=>w.blocks.find(b=>b.type==='table');
  const cell=w=>grid(w).rows[0].cells[0];
  // Add table content only to the isolated file-tree copy, through the session.
  const seed=open(strictName,readFileSync(path));
  const p=seed.ast().word.blocks.find(b=>b.type==='paragraph');
  seed.apply({kind:'word.insertTable',afterParagraphId:p.id,rows:2,columns:3,tableSizing:'fixed',columnWidth:62});
  const start=[['记录编号','状态','备注'],['NB-01','通过','复核']];
  for (const [y,row] of grid(seed.ast().word).rows.entries()) for (const [x,c] of row.cells.entries()) {
    seed.apply({kind:'word.setParagraph',paragraphId:c.blocks[0].id,runs:[{text:start[y][x]}]});
  }
  // Construct a sparse wrapper case on the copy. No edits after opening use raw XML.
  const parts=unzipSync(seed.save());
  const wrap=(key,body)=>'<w:customXml w:element="'+key+'">'+body+'</w:customXml>';
  parts['brief.xml']=strToU8(strFromU8(parts['brief.xml'])
    .replace(/<w:tc\b.*?<\/w:tc>/su,node=>wrap('HeaderCell',node))
    .replace(/<w:tr\b.*?<\/w:tr>/su,node=>wrap('HeaderRow',node)));
  writeFileSync(path,zipSync(parts));
  seed.close();
  await resize(1760,1002);
  await scenario(strictName);
  const ribbon='.document-ribbon:not([hidden])';
  const selector='.document-body table[data-word-table] [data-word-cell] p[data-paragraph]';
  const enter=async()=>{
    await observe(selector);
    await clickGlyph(selector,2);
    await mouseClick(ribbon+' [data-office-tab=table]');
    await observe(ribbon+' .word-table-alignments');
  };
  await enter();
  await clickWordRibbon(context,'button[aria-label="表格属性"]');
  await fill('alignment','right');
  await mouseClick(modal+' [role=tab][aria-label=单元格]');
  await fill('direction','tbRlV');
  await submit();
  const aligned=w=>grid(w).alignment==='right' && cell(w).textDirection==='rlV';
  await roundtrip(w=>!grid(w).alignment&&!cell(w).textDirection,aligned);
  const layout=()=>evaluate(`(()=>{
    const p=${q(selector)}, style=getComputedStyle(p), table=p.closest('table');
    return {mode:style.writingMode, orientation:style.textOrientation, margin:table.style.marginInlineStart,text:p.textContent};
  })()`);
  const expected={mode:'vertical-rl',orientation:'upright',margin:'auto',text:'记录编号'};
  await until(async()=>JSON.stringify(await layout())===JSON.stringify(expected),'Strict cell paints upright on the right');
  await enter();
  const selected=await evaluate(q(ribbon+' select[aria-label="单元格文字方向"]')+'.value');
  assert.equal(selected,'tbRlV');
  await shot('docx-strict-cell-edit');
  await saveDocument();
  await reopenSavedOffice(strictName,'.office-page');
  await observe(selector);
  assert.ok(aligned(await word()));
  assert.deepEqual(await layout(),expected);
  const bytes=readFileSync(path);
  const validation=await open(strictName,bytes).validateSchema(undefined,'brief.xml');
  assert.equal(validation.family,'strict');
  assert.equal(validation.checkedParts,1);
  assert.deepEqual(validation.issues,[]);
  const xml=Buffer.from(unzipSync(bytes)['brief.xml']).toString();
  assert.match(xml,/<w:jc w:val="end"/u);
  assert.match(xml,/<w:textDirection w:val="rlV"/u);
  await shot('docx-strict-cell-reopened');
  record('docx-strict-cell',strictName,{selected,layout:await layout(),validation});
  passed('DOCX-Strict-table-alignment-and-vertical-cell');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  const matrix=w=>grid(w).rows.map(r=>r.cells.map(c=>c.blocks[0].text));
  const expectedRows=rows=>w=>JSON.stringify(matrix(w))===JSON.stringify(rows);
  const paperGrid=()=>evaluate(`Array.from(${q(selector)}.closest('table').rows,r=>Array.from(r.cells,c=>c.textContent.trim()))`);
  const middle=[['记录编号','备注'],['NB-01','复核']], end=[['NB-01','复核']];
  const remove=async(label,before,after)=>{
    const id=grid(await word()).rows[0].cells[1].blocks[0].id;
    const para='.document-body table[data-word-table] p[data-paragraph="'+id+'"]';
    await observe(para);
    await clickGlyph(para,1);
    await mouseClick(ribbon+' [data-office-tab=table]');
    await clickWordRibbon(context,'button[aria-label="'+label+'"]');
    await until(async()=>expectedRows(after)(await word()),label+' preserves neighbouring columns');
    await roundtrip(expectedRows(before),expectedRows(after));
    await until(async()=>JSON.stringify(await paperGrid())===JSON.stringify(after),label+' paints all remaining cells');
    return paperGrid();
  };
  const afterColumn=await remove('删除列',start,middle);
  await shot('docx-strict-after-delete-column');
  const afterRow=await remove('删除行',middle,end);
  await saveDocument();
  await reopenSavedOffice(strictName,'.office-page');
  await observe(selector);
  assert.deepEqual(matrix(await word()),end);
  assert.deepEqual(await paperGrid(),end);
  const reopened=open(strictName,readFileSync(path));
  const finalValidation=await reopened.validateSchema(undefined,'brief.xml');
  assert.equal(finalValidation.checkedParts,1);
  assert.deepEqual(finalValidation.issues,[]);
  reopened.close();
  await shot('docx-strict-deletion-reopened');
  record('docx-strict-deletion',strictName,{start,afterColumn,afterRow,reopened:await paperGrid(),validation:finalValidation});
  passed('DOCX-Strict-wrapped-row-and-cell-deletion');
}
