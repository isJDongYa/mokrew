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
import { strFromU8, unzipSync } from 'fflate';

export const nativeShapeFixture = 'xlsx-106-native-worksheet-shapes-and-text.xlsx';
export const nativeShapeSamples = {
  shape:{name:'Route gate',geometry:'ellipse',fill:'#c74460',row:4,column:2,width:154,height:78},
  box:{name:'Measurement directions',text:'Calibrate west intake\nRecord station reading',row:4,column:5,width:264,height:92},
  art:{name:'Inspection banner',text:'INSPECTION ROUTE',preset:'textWave1',color:'#7b248a',row:10,column:3,width:340,height:124},
};

export function assertShapeNativePackage(source,saved) {
  const original = unzipSync(source), after = unzipSync(saved);
  for (const part of Object.keys(original).filter(name=>!['[Content_Types].xml','xl/worksheets/sheet1.xml'].includes(name))) {
    assert.deepEqual(after[part],original[part],part);
  }
  const authored = strFromU8(after['xl/drawings/drawing1.xml']);
  assert.equal([...authored.matchAll(/<xdr:oneCellAnchor\b/gu)].length,3);
  assert.equal([...authored.matchAll(/<xdr:sp\b/gu)].length,3);
  assert.equal([...authored.matchAll(/<xdr:cNvSpPr txBox="1"/gu)].length,2);
  assert.match(authored,/<xdr:cNvPr id="1" name="Route gate"/u);
  assert.match(authored,/<a:prstGeom prst="ellipse"><a:avLst\/><\/a:prstGeom><a:solidFill><a:srgbClr val="C74460"/u);
  assert.match(authored,/<xdr:cNvPr id="2" name="Measurement directions"/u);
  assert.match(authored,/<a:t>Calibrate west intake<\/a:t><\/a:r><\/a:p><a:p>.*?<a:t>Record station reading<\/a:t>/u);
  assert.match(authored,/<xdr:cNvPr id="3" name="Inspection banner"/u);
  assert.match(authored,/<a:bodyPr\b[^>]*fromWordArt="1"[^>]*><a:prstTxWarp prst="textWave1"><a:avLst\/><\/a:prstTxWarp>/u);
  assert.match(authored,/<a:rPr sz="2800" b="1"><a:solidFill><a:srgbClr val="7B248A"\/><\/a:solidFill><a:latin typeface="Arial"\/><\/a:rPr><a:t>INSPECTION ROUTE<\/a:t>/u);
  assert.match(strFromU8(after['xl/worksheets/_rels/sheet1.xml.rels']),/\bType="[^"]+\/drawing" Target="\.\.\/drawings\/drawing1\.xml"/u);
  assert.match(strFromU8(after['[Content_Types].xml']),/PartName="\/xl\/drawings\/drawing1\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.drawing\+xml"/u);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const dir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-native-shapes');
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { createXlsxDocumentSession:open } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const path = join(dir,nativeShapeFixture);
  const original=readFileSync(path);
  const document=open(path,original);
  const sheets = doc => doc.readWorkbookView({view:'workbench'}).workbook.sheets;
  const [source,previous]=sheets(document);
  assert.equal(source.drawings.length,0);
  assert.equal(previous.drawings[0].tree.paragraphs[0].text,'Original archived station');
  const command = (kind,sample) => {
    const {row,column,width,height,...metadata}=sample;
    return {kind,sheetId:source.id,...metadata,anchor:{kind:'oneCell',from:{row,column},width,height}};
  };
  assert.throws(()=>document.apply(command('sheet.addWordArt',{...nativeShapeSamples.art,preset:'not-a-preset'})),/WordArt preset/u);
  assert.deepEqual(document.save(),original,'invalid object creation does not add package parts');
  for (const [kind,type] of [['sheet.addShape','shape'],['sheet.addTextBox','box'],['sheet.addWordArt','art']]) {
    const change=document.apply(command(kind,nativeShapeSamples[type]));
    assert.equal(change.structuralChanges[0].property,'drawings');
    assert.ok(change.changedParts.includes('xl/drawings/drawing1.xml'));
  }
  const bytes=document.save();
  assertShapeNativePackage(original,bytes);
  const [result,preserved]=sheets(open(path,bytes));
  assert.deepEqual(preserved.drawings,previous.drawings);
  const [shape,box,art]=result.drawings;

  test('XLSX-E242 creates a general DrawingML shape and preserves its native preset, position and actual fill',()=>{
    assert.equal(shape.name,nativeShapeSamples.shape.name);
    assert.equal(shape.tree.shape,'ellipse');
    assert.equal(shape.tree.fill,'#C74460');
    assert.equal(shape.anchor.from.column,2);
    assert.equal(shape.anchor.width,154);
    assert.equal(shape.tree.textBox,undefined);
  });
  test('XLSX-E243 saves a native textbox with two independent DrawingML text paragraphs',()=>{
    assert.equal(box.tree.textBox,true);
    assert.deepEqual(box.tree.paragraphs.map(row=>row.text),nativeShapeSamples.box.text.split('\n'));
    assert.equal(box.tree.paragraphs[0].runs[0].fontSize,13.5);
    assert.equal(box.anchor.from.column,5);
  });
  test('XLSX-E244 persists editable text with its native WordArt warp and color',()=>{
    assert.equal(art.tree.wordArtPreset,'textWave1');
    assert.equal(art.tree.paragraphs[0].text,nativeShapeSamples.art.text);
    assert.equal(art.tree.paragraphs[0].runs[0].color,'#7B248A');
    assert.equal(art.tree.paragraphs[0].runs[0].bold,true);
    assert.equal(art.anchor.from.row,10);
  });

  test('C-106 shape, text box and WordArt follow the three anchor policies across grid edits, zoom and grouping',t=>{
    const book=open(path,bytes);
    t.after(()=>book.close());
    const sheetId=source.id;
    const current=doc=>sheets(doc)[0].drawings;
    const run=(kind,args)=>book.apply({kind:'sheet.'+kind,sheetId,...args});
    const set=(index,anchor)=>run('setDrawingAnchor',{drawingId:current(book)[index].id,anchor});
    const point=(row,column)=>({row,column,rowOffset:0,columnOffset:0});
    const fixed={kind:'absolute',x:110,y:78,width:127,height:72};
    set(0,{kind:'oneCell',from:point(3,3),width:135,height:92});
    set(1,{kind:'twoCell',from:point(3,3),to:point(7,7)});
    set(2,fixed);
    run('setShapeText',{drawingId:current(book)[0].id,text:'West lane'});
    run('setDrawingAppearance',{drawingId:current(book)[0].id,appearance:{fill:'#2460AA'}});
    const verifyRound=check=>{
      check(book);
      for (const mode of ['incremental','full']) {
        const copy=open(path,book.compile({mode}).bytes);
        try {
          check(copy);
          assert.deepEqual(sheets(copy)[1].drawings,previous.drawings);
        } finally {copy.close()}
      }
    };
    const verify=(row,column,endRow,endColumn,scale)=>verifyRound(doc=>{
      const anchors=[{kind:'oneCell',from:point(row,column),width:135,height:92},
        {kind:'twoCell',from:point(row,column),to:point(endRow,endColumn)},fixed];
      const items=current(doc);
      assert.deepEqual(items.map(item=>item.anchor),anchors);
      assert.equal(items[0].tree.text,'West lane');
      assert.equal(items[0].tree.fill,'#2460AA');
      assert.equal(items[1].tree.textBox,true);
      assert.equal(items[2].tree.wordArtPreset,'textWave1');
      assert.equal(sheets(doc)[0].view.zoomScale,scale);
      const agent=doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'objects',sheetId}}).xlsx;
      const objects=agent.items.filter(item=>item.kind==='drawing');
      assert.deepEqual(objects.map(item=>item.anchor),anchors);
      assert.deepEqual(objects.map(({anchorSource:a})=>[a.moveWithCells,a.resizeWithCells]),[[true,false],[true,true],[false,false]]);
    });
    run('setViewState',{workbookViewId:0,zoomScale:75});
    verify(3,3,7,7,75);
    run('insertRows',{beforeRow:2,count:2});
    run('insertColumns',{beforeColumn:2,count:1});
    verify(5,4,9,8,75);
    run('insertRows',{beforeRow:6,count:3});
    run('insertColumns',{beforeColumn:5,count:2});
    run('setViewState',{workbookViewId:0,zoomScale:145});
    verify(5,4,12,10,145);
    run('deleteRows',{startRow:6,count:3});
    run('deleteColumns',{startColumn:5,count:2});
    verify(5,4,9,8,145);
    run('deleteRows',{startRow:2,count:2});
    run('deleteColumns',{startColumn:2,count:1});
    verify(3,3,7,7,145);
    run('groupDrawings',{drawingIds:current(book).slice(0,2).map(d=>d.id)});
    const grouped=doc=>{
      const [group,art]=current(doc);
      assert.equal(group.kind,'group');
      assert.deepEqual(group.tree.children.map(child=>child.text),['West lane',nativeShapeSamples.box.text]);
      assert.equal(group.tree.children[0].fill,'#2460AA');
      assert.deepEqual(art.anchor,fixed);
    };
    verifyRound(grouped);
    run('deleteDrawing',{drawingId:current(book)[0].id});
    verifyRound(doc=>assert.deepEqual(current(doc).map(d=>d.name),[nativeShapeSamples.art.name]));
    assert.ok(book.undo());
    verifyRound(grouped);
    assert.ok(book.redo());
    verifyRound(doc=>assert.deepEqual(current(doc).map(d=>d.anchor),[fixed]));
  });
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,nativeShapeFixture),bytes);
}
