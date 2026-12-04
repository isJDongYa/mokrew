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
  assert.equal(document.state().legacyFallbackCount,0);
  assert.equal(document.state().nativeAst,true);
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
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,nativeShapeFixture),bytes);
}
