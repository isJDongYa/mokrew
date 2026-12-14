import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas, loadImage, Path2D } from '@napi-rs/canvas';
import { glyphHitFixture, buildGlyphHitFixture, expectedHits, width, height } from './pdf-glyph-hit-fixture.mjs';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-glyph-hit');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const imported = (pkg, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', path)));
const runtime = name => imported('growth.document.pdf', 'engine/pdfRuntime/'+name);
const { createPdfPreviewDocumentSource } = await runtime('pdfEngine.js');
const { parsePdfDocumentModel } = await runtime('document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await runtime('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas } = await imported('document', 'canvas/pdfCanvasDevice.js');
const { pdfGlyphHitGeometry, pdfGlyphAt } = await imported('growth.web', 'ui/pdf-glyph-hit.js');
globalThis.Path2D = Path2D;
const ref = objectNumber => ({kind:'ref',objectNumber,generationNumber:0});

function assertPixel(canvas,probe,label) {
  const actual=canvas.getContext('2d').getImageData(Math.round(probe.x),Math.round(height-probe.y),1,1).data;
  assert.ok(actual[3]===255 && probe.color.every((channel,index)=>Math.abs(channel-actual[index])<=13),
    `${label} ${probe.font} (${probe.x},${probe.y}) ${actual}`);
}
async function checkStage(file,bytes,reopened=false) {
  const source = createPdfPreviewDocumentSource(file,bytes);
  assert.ok((await source.createPreviewSnapshot()).pages[0].textItems.every(item=>!item.glyphHitShapes));
  const snapshot = await source.createPreviewSnapshot(undefined,{textHitGeometry:true});
  const page = snapshot.pages[0];
  const canvas=createCanvas(width,height);
  const context=canvas.getContext('2d');
  const type3=page.textItems.find(item=>item.fontName==='Stencil');
  assert.equal(type3.text,reopened?'B':'AB');
  const probes=reopened ? expectedHits.map(probe=>probe.glyph===1 && probe.font==='Stencil'
    ? {...probe,glyph:-1,color:[255,255,255]} : probe).filter(probe=>probe.font!=='Stencil' || probe.glyph!==-1 || probe.x>280)
    : expectedHits;
  await renderPdfPageToCanvas({canvas,page,renderResources:snapshot.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  const label=reopened?'reopened':'original';
  writeFileSync(join(output,'pdf-65-'+label+'-echo.png'),canvas.toBuffer('image/png'));
  const other=join(output,'pdf-65-'+label+'-poppler');
  execFileSync('pdftoppm',['-r','72','-png','-singlefile',file,other]);
  const reference=createCanvas(width,height);
  reference.getContext('2d').drawImage(await loadImage(other+'.png'),0,0);
  for(const probe of probes) {
    const run=probe.font==='Stencil' ? type3 : page.textItems.find(item=>item.fontSource==='embedded');
    const geometry=pdfGlyphHitGeometry(run.glyphHitShapes);
    assert.ok(geometry?.length);
    assert.equal(pdfGlyphAt(context,geometry,probe.x,probe.y)?.start??-1,probe.glyph,JSON.stringify(probe));
    assertPixel(canvas,probe,'mokrew '+label);
    assertPixel(reference,probe,'Poppler '+label);
  }
  return type3.editTarget;
}

test('Actual skewed Type3 and embedded font glyph contours and unpainted holes drive editor hits after native save',async()=>{
  mkdirSync(output,{recursive:true});
  const file=join(fixtures,glyphHitFixture);
  const bytes=readFileSync(file);
  const model=parsePdfDocumentModel(bytes);
  assert.deepEqual(bytes,buildGlyphHitFixture(model.resolve(ref(7)).data));
  const target=await checkStage(file,bytes);
  const session=createPdf2DocumentSession(file,bytes);
  const original=session.ast();
  assert.throws(()=>session.apply({kind:'pdf.replaceText',pageNumber:1,target,text:'Z'}),/CharProc|cannot encode/u);
  assert.equal(session.ast(),original);
  assert.equal(session.apply({kind:'pdf.replaceText',pageNumber:1,target,text:'B'}).changed,true);
  const saved=session.serialize();
  const reopened=join(output,'pdf-65-native-glyph-hit-saved-reopened.pdf');
  writeFileSync(reopened,saved);
  const revised=parsePdfDocumentModel(saved);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  for(let index=5;index<=10;index++) assert.deepEqual(revised.resolve(ref(index)),model.resolve(ref(index)));
  await checkStage(reopened,saved,true);
});
