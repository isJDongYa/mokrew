import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { assertTextAtlasPixels, buildTextFixture, textFixture, width, height } from './pdf-text-operator-fixture.mjs';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-text-operators');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtimePath = join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const mod = name => import(pathToFileURL(join(runtimePath,name)));
const { readPdfDocumentBuffer } = await mod('pdfEngine.js');
const { parsePdfDocumentModel } = await mod('document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await mod('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));

const ref = objectNumber => ({kind:'ref',objectNumber,generationNumber:0});
const sampleCanvas = canvas => (x,y) => [...canvas.getContext('2d').getImageData(x,y,1,1).data];
async function verifyPixels(path, original, sampleId) {
  const bytes = readFileSync(path);
  const {pages} = await readPdfDocumentBuffer(path,bytes);
  const diagnostics = pages.flatMap(page=>page.diagnostics);
  assert.deepEqual(diagnostics,[]);
  for (const [index,page] of pages.entries()) {
    const suffix = `${sampleId}-page-${index+1}`;
    const canvas = createCanvas(width,height);
    await renderPdfPageToCanvas({
      canvas,page,renderResources:page.renderResources,scale:1,
      browserRuntime:{ document:{createElement:() => createCanvas(1,1)} },
    });
    writeFileSync(join(output,'pdf-40-echo-'+suffix+'.png'),canvas.toBuffer('image/png'));
    assertTextAtlasPixels(sampleCanvas(canvas),index,'mokrew '+suffix);
    const prefix = join(output,'pdf-40-poppler-'+suffix);
    execFileSync('pdftoppm',['-r','72','-png','-f',String(index+1),'-l',String(index+1),'-singlefile',path,prefix]);
    const image = await loadImage(prefix + '.png');
    assert.deepEqual([image.width,image.height],[width,height]);
    const reference = createCanvas(width,height);
    reference.getContext('2d').drawImage(image,0,0);
    assertTextAtlasPixels(sampleCanvas(reference),index,'Poppler '+suffix,false);
  }
  if (!original) assert.match(pages[0].text,/TEXT ATLAS VERIFIED/u);
  return pages;
}
test('text segmentation and clip modes, Type 3 metrics and independent raster witnesses survive a native edit and reload', async () => {
  mkdirSync(output,{recursive:true});
  const path = join(fixtures,textFixture);
  const bytes = readFileSync(path);
  const model = parsePdfDocumentModel(bytes);
  const font = model.resolve(ref(9)).data;
  assert.deepEqual(bytes,buildTextFixture(font));
  assert.equal(createHash('sha256').update(font).digest('hex'), '657b00ed36a31ed52a96a126398baa8e05a416892ea20d43fc41d62c6a5134c2');
  const pages = await verifyPixels(path,true,'before');
  for (const page of pages) {
    assert.equal(page.renderOps.filter(command=>command.type==='beginText').length,
      page.renderOps.filter(command=>command.type==='endText').length);
    for (const item of page.operations.filter(item=>item.operator!=='d0' && item.operator!=='d1')) {
      assert.equal(typeof item.sourceSpan.start,'number');
      assert.equal(typeof item.sourceSpan.end,'number');
    }
  }
  const [modes,positions] = pages;
  const tr = modes.operations.filter(item=>item.operator==='Tr');
  assert.deepEqual(tr.map(item=>item.operands[0]),[0,1,2,3,4,5,6,7]);
  for (const mode of [4,5,6,7]) {
    assert.equal(modes.renderOps.filter(command=>command.type==='showGlyphRun' && command.renderingMode===mode).length,2);
  }
  assert.deepEqual(positions.operations.filter(item=>['d0','d1'].includes(item.operator))
    .map(item=>[item.operator,item.operands,item.scope.resources.at(-1)?.objectNumber]),
    Array.from({length:2},()=>[['d0',[600,0],11],['d1',[640,0,102,100,535,610],12]]).flat());
  for (const name of ['Tc','Tw','Tz','TL','Tf','Ts','Td','TD','Tm','T*','Tj','TJ',"'","\""]) {
    assert.ok(positions.operations.some(item=>item.operator===name),name);
  }
  const pageTwoCommands = model.resolve(ref(6)).data;
  const arrays = positions.textItems.filter(({contentSource}) =>
    pageTwoCommands.subarray(contentSource.start,contentSource.end).toString()==='[(A) -450 (B)] TJ');
  assert.deepEqual(arrays.map(({text,contentSource})=>[text,contentSource.streamReference,contentSource.textOperandIndex]),
    [['A',[6,0],0],['B',[6,0],1]]);
  const edit = createPdf2DocumentSession(path,bytes);
  assert.equal(edit.apply({kind:'pdf.appendText',pageNumber:1,x:26,y:23,fontSize:9,text:'TEXT ATLAS VERIFIED'}).changed,true);
  const saved = edit.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,bytes.length)),bytes);
  const reopened = join(output,'pdf-40-text-atlas-native-reopened.pdf');
  writeFileSync(reopened,saved);
  const reopenedModel = parsePdfDocumentModel(readFileSync(reopened));
  for (let objectNumber=5;objectNumber<=13;objectNumber++) {
    assert.deepEqual(reopenedModel.resolve(ref(objectNumber)),model.resolve(ref(objectNumber)));
  }
  await verifyPixels(reopened,false,'reopened');
});
