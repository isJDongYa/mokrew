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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { strFromU8, unzipSync, zipSync } from 'fflate';

export const worksheetImageFixture = 'xlsx-97-native-worksheet-images.xlsx';
export const worksheetImageFiles = ['xlsx-97-new-cell.png','xlsx-97-new-floating.png','xlsx-97-replacement.png'];
export const targetName = 'Survey photo to replace';
export const siblingName = 'Shared source control';
export const shapeName = 'Inspection panel';
export const targetAlt = 'Updated amber and rose location marker';
export const shapeAlt = 'Inspection status indicator shows calibrated';
export const drawingPart = 'xl/drawings/survey-images.xml';
const coordinate = { row:9, column:4, rowOffset:4, columnOffset:3 };

export const worksheetDrawing = (snapshot, name) => {
  const item = snapshot.sheet.drawings.find(drawing => drawing.name === name);
  assert.ok(item, name);
  return item;
};
export const xmlOf = (archive, name) => strFromU8(archive[name]);
function verifyCell(archive) {
  const worksheet = xmlOf(archive,'xl/worksheets/sheet1.xml');
  assert.match(worksheet,/<(?:\w+:)?c\b(?=[^>]*\br="B3")(?=[^>]*\bt="e")(?=[^>]*\bvm="2")[^>]*>\s*<(?:\w+:)?v>#VALUE!<\/(?:\w+:)?v>\s*<\/(?:\w+:)?c>/u);
  const values = xmlOf(archive,'xl/richData/station-values.xml');
  assert.match(values,/<rv s="1">\s*<v>1<\/v>\s*<v>5<\/v>\s*<v>xlsx-97-new-cell<\/v>\s*<\/rv>/u);
  assert.match(xmlOf(archive,'xl/richData/station-images.xml'),/<rel im:id="rOriginal"\s*\/>\s*<rel im:id="rIdImage"\s*\/>/u);
  assert.match(xmlOf(archive,'xl/richData/_rels/station-images.xml.rels'),/Target="\.\.\/media\/image1\.png"/u);
}
export function verifyWorksheetImagePackage(source, bytes, assets) {
  const before = unzipSync(source), after = unzipSync(bytes);
  for (const name of ['xl/worksheets/sheet2.xml','xl/media/station-reference-cell.png','xl/media/station-reference-floating.png',
    'xl/richData/_rels/station-values.xml.rels','xl/worksheets/_rels/sheet1.xml.rels']) {
    assert.deepEqual(after[name],before[name],name);
  }
  verifyCell(after);
  for (const [index, asset] of assets.entries()) {
    const part = 'xl/media/image' + (index + 1) + '.png';
    assert.deepEqual(Buffer.from(after[part]),asset,part);
    assert.match(xmlOf(after,'[Content_Types].xml'),new RegExp('PartName="/'+part+'" ContentType="image/png"','u'));
  }
  const drawing = xmlOf(after,drawingPart);
  for (const value of [shapeAlt,targetAlt,'Original survey title','rShared','rIdImage','rIdImage1','fLocksWithSheet="0"','fPrintsWithSheet="0"'])
    assert.ok(drawing.includes(value),value);
  assert.match(xmlOf(after,'xl/drawings/_rels/survey-images.xml.rels'),/Id="rShared"[^>]+Target="\.\.\/media\/station-reference-floating\.png"/u);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-worksheet-images');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const file = join(fixtures,worksheetImageFixture);
  const original = readFileSync(file);
  const assets = worksheetImageFiles.map(name => readFileSync(join(fixtures,name)));
  const initial = open(file,original);
  const inspect = session => {
    const sheet = session.readWorkbookView({view:'workbench'}).workbook.sheets[0];
    const cells = session.readWorkbookView({view:'grid',sheet:sheet.id,rowStart:2,rowCount:2,columnStart:2,columnCount:1}).rows.flatMap(row => row.cells);
    return {sheet,cells:Object.fromEntries(cells.map(item=>[item.ref,item]))};
  };
  const snapshot = inspect(initial), {id:sheetId} = snapshot.sheet;
  const photo = worksheetDrawing(snapshot,targetName), panel = worksheetDrawing(snapshot,shapeName);
  const media = index => ({mimeType:'image/png',dataBase64:assets[index].toString('base64')});
  const edit = (kind, fields, payload) => {
    const result = initial.apply({kind:'sheet.'+kind,sheetId,...fields});
    assert.ok(result.changed && result.changedParts.length && result.changedNodeIds.length);
    assert.equal(result.structuralChanges[0].property,payload);
  };
  assert.throws(()=>initial.apply({kind:'sheet.insertCellImage',sheetId,cell:'B3',mimeType:'image/png',dataBase64:'YWJj'}),/content does not match/u);
  assert.deepEqual(initial.save(),original,'a failed image write leaves the workbook unchanged');
  edit('insertCellImage',{cell:'B3',alt:'xlsx-97-new-cell',...media(0)},'cellImage');
  edit('addImage',{name:worksheetImageFiles[1],anchor:{kind:'oneCell',from:{row:11,column:5},width:300,height:180},...media(1)},'drawings');
  edit('replaceDrawingImage',{drawingId:photo.id,...media(2)},'media');
  edit('setDrawingAnchor',{drawingId:photo.id,anchor:{kind:'oneCell',from:coordinate,width:120,height:64}},'anchor');
  edit('setDrawingAlternativeText',{drawingId:photo.id,alt:targetAlt},'alternativeText');
  edit('setDrawingAlternativeText',{drawingId:panel.id,alt:shapeAlt},'alternativeText');
  const saved = initial.save();
  verifyWorksheetImagePackage(original,saved,assets);
  const reopened = inspect(open(file,saved));

  test('XLSX-E233 stores the selected local picture as a native worksheet rich value and removes the old formula', () => {
    assert.equal(snapshot.cells.B3.formula,'1+2');
    assert.equal(reopened.cells.B3.formula,undefined);
    assert.deepEqual(reopened.cells.B3.cellImage,{resourceId:'xl/media/image1.png',alt:'xlsx-97-new-cell',partPath:'xl/media/image1.png',relationshipId:'rIdImage'});
  });
  test('XLSX-E234 inserts a separate floating picture in the selected drawing anchor', () => {
    const photo = worksheetDrawing(reopened,worksheetImageFiles[1]);
    assert.equal(photo.kind,'image');
    assert.deepEqual(photo.anchor,{kind:'oneCell',from:{row:11,column:5,rowOffset:0,columnOffset:0},width:300,height:180});
  });
  test('XLSX-E235 changes only the selected drawing media relationship and preserves a second user of the original image', () => {
    const edited = worksheetDrawing(reopened,targetName);
    assert.equal(edited.id,photo.id);
    assert.equal(edited.resourceId,'xl/media/image3.png');
    assert.equal(edited.name,photo.name);
    assert.equal(edited.title,photo.title);
    assert.deepEqual(worksheetDrawing(reopened,siblingName),worksheetDrawing(snapshot,siblingName));
  });
  test('XLSX-E236 moves the selected native drawing anchor with offsets and client flags intact', () => {
    const edited = worksheetDrawing(reopened,targetName);
    assert.deepEqual(edited.anchor,{...photo.anchor,from:coordinate});
    assert.equal(edited.anchorSource.locksWithSheet,false);
    assert.equal(edited.anchorSource.printsWithSheet,false);
    assert.equal(edited.anchorSource.from.rowOffsetEmu,4*9525);
  });
  test('XLSX-E237 writes different non-visual descriptions for a selected picture and a selected shape', () => {
    assert.equal(worksheetDrawing(reopened,targetName).alt,targetAlt);
    assert.equal(worksheetDrawing(reopened,shapeName).alt,shapeAlt);
    assert.equal(worksheetDrawing(reopened,shapeName).tree.alt,shapeAlt);
    assert.equal(worksheetDrawing(reopened,targetName).title,photo.title);
  });
  test('XLSX-R062 keeps an externally authored native local image paired with the exact source cell through a second image insertion', () => {
    assert.deepEqual(reopened.cells.B2.cellImage,snapshot.cells.B2.cellImage);
    assert.equal(reopened.cells.B2.cellImage.partPath,'xl/media/station-reference-cell.png');
    assert.notEqual(reopened.cells.B2.cellImage.relationshipId,reopened.cells.B3.cellImage.relationshipId);
  });
  for (const storage of ['richValue','displayImage']) test(storage+' pictures release only the replaced shared string reference', () => {
    const seed=open(file,original), part='xl/sharedStrings.xml', text='Repeated station';
    let parts;
    try {
      for (const cell of ['B3','B4']) seed.apply({kind:'sheet.setSharedString',sheetId,cell,item:{kind:'plain',text}});
      parts=unzipSync(seed.serialize());
    } finally {seed.close()}
    const table=xmlOf(parts,part);
    assert.match(table,/ count="2"/u);
    assert.match(table,/ uniqueCount="1"/u);
    const check=(book,count)=>{
      const ast=book.ast();
      assert.deepEqual(ast.parseDiagnostics,[]);
      assert.deepEqual(ast.sharedStrings.map(s=>[s.text,s.referenceCount]),[[text,count]]);
      assert.deepEqual(ast.worksheets.get(sheetId).cells.find(c=>c.reference==='B4').content,{kind:'sharedString',index:0});
      const {cells}=inspect(book);
      if (count===2) assert.equal(cells.B3.value,text);
      else assert.equal(cells.B3.cellImage.alt,'New station');
      assert.deepEqual(cells.B2.cellImage,snapshot.cells.B2.cellImage);
    };
    for (const declared of [true,false]) {
      const xml=declared?table:table.replace(' count="2"','').replace(' uniqueCount="1"','');
      parts[part]=Buffer.from(xml);
      const book=open(file,zipSync(parts));
      try {
        check(book,2);
        const command={kind:'sheet.insertCellImage',storage,sheetId,cell:'B3',alt:'New station',...media(0)};
        const result=book.apply(command);
        assert.equal(result.changedParts.includes(part),declared);
        check(book,1);
        assert.ok(book.undo());check(book,2);
        assert.ok(book.redo());check(book,1);
        for (const mode of ['incremental','full']) {
          const {bytes}=book.compile({mode});
          assert.equal(xmlOf(unzipSync(bytes),part),xml.replace(' count="2"',' count="1"'));
          const again=open(file,bytes);
          try {
            check(again,1);
            const next=again.apply({...command,...media(1)});
            assert.ok(!next.changedParts.includes(part));
            check(again,1);
          } finally {again.close()}
        }
      } finally {book.close()}
    }
  });
  const imageLinks=['rdRichValue','rdRichValueStructure','richValueRel'];
  test('cell pictures link the same rich parts from the workbook without changing current identifiers or resources', () => {
    const parts=unzipSync(original), rel='xl/_rels/workbook.xml.rels';
    const existing='<Relationship Id="rSite" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure" Target="richData/station-structures.xml"/>';
    parts[rel]=Buffer.from(xmlOf(parts,rel).replace('Id="rMeta"','Id="rRichValues"').replace('</Relationships>',existing+'</Relationships>'));
    const book=open(file,zipSync(parts)), command={kind:'sheet.insertCellImage',sheetId,cell:'B3',...media(0)};
    try {
      const full=unzipSync(book.compile({mode:'full'}).bytes);
      assert.deepEqual(book.ast().metadataCatalog.richValues.workbookOwned,['rdRichValueStructure']);
      assert.ok(book.apply(command).changedParts.includes(rel));
      assert.deepEqual(book.ast().metadataCatalog.richValues.workbookOwned,imageLinks);
      assert.ok(book.undo());
      assert.deepEqual(book.ast().metadataCatalog.richValues.workbookOwned,['rdRichValueStructure']);
      assert.ok(book.redo());
      for (const mode of ['incremental','full']) {
        const {bytes}=book.compile({mode}), out=unzipSync(bytes);
        for (const part of ['xl/_rels/metadata.xml.rels','xl/richData/_rels/station-values.xml.rels'])
          assert.deepEqual(out[part],mode==='full'?full[part]:parts[part],part);
        assert.ok(xmlOf(out,rel).includes(existing));
        assert.match(xmlOf(out,rel),/<Relationship\b(?=[^>]* Id="rRichValues")(?=[^>]* Target="metadata\.xml")/u);
        const again=open(file,bytes);
        try {
          assert.deepEqual(again.ast().metadataCatalog.richValues.workbookOwned,imageLinks);
          assert.equal(inspect(again).cells.B3.cellImage.partPath,'xl/media/image1.png');
          assert.ok(!again.apply({...command,...media(2)}).changedParts.includes(rel));
          assert.deepEqual(unzipSync(again.serialize())[rel],out[rel]);
          assert.deepEqual(inspect(again).cells.B2.cellImage,snapshot.cells.B2.cellImage);
        } finally {again.close()}
      }
    } finally {book.close()}
  });
  test('a workbook with no rich-value parts bootstraps native local pictures', () => {
    const clean = unzipSync(original);
    for (const name of Object.keys(clean).filter(name => name.startsWith('xl/richData/') || /^xl\/(?:_rels\/)?metadata\.xml(?:\.rels)?$/u.test(name))) delete clean[name];
    const replace = (part, pattern, replacement='') => { clean[part] = Buffer.from(xmlOf(clean,part).replace(pattern,replacement)); };
    replace('[Content_Types].xml',/<(?:\w+:)?Override\b[^>]*PartName="\/xl\/(?:richData\/[^"]+|metadata\.xml)"[^>]*\/>/gu);
    replace('xl/_rels/workbook.xml.rels',/<(?:\w+:)?Relationship\b[^>]*Id="rMeta"[^>]*\/>/u);
    replace('xl/worksheets/sheet1.xml',/<(?:\w+:)?c\b[^>]*r="B2"[^>]*>.*?<\/(?:\w+:)?c>/su);
    const fresh = open(file,zipSync(clean));
    fresh.apply({kind:'sheet.insertCellImage',sheetId,cell:'B3',...media(0)});
    const again = open(file,fresh.save());
    try {
      assert.deepEqual(again.ast().metadataCatalog.richValues.workbookOwned,imageLinks);
      const freshReopen = inspect(again);
      assert.equal(freshReopen.cells.B3.cellImage.partPath,'xl/media/image1.png');
      assert.equal(freshReopen.cells.B3.formula,undefined);
    } finally {again.close(); fresh.close()}
  });
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,worksheetImageFixture),saved);
}
