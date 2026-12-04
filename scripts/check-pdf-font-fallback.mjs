import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { fallbackFixture, fallbackText, requestedFamily, buildFallbackFixture, width, height, fallbackInk, skewInk } from './pdf-font-fallback-fixture.mjs';

import { createCanvas, loadImage } from '@napi-rs/canvas';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-font-fallback');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const module = name => import(pathToFileURL(join(runtime, name)));
const { createPdfPreviewDocumentSource } = await module('pdfEngine.js');
const { parsePdfDocumentModel } = await module('document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await module('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const environmentBonds = { requireById: type => type === 'mokrew.trait.environment.filesystem' ? { existsSync, readFileSync } : undefined };
const ref = objectNumber => ({ kind:'ref', objectNumber, generationNumber:0 });
const replacement = 'MISSING TOOT';

function inkCount(canvas, area, eligible) {
  const [x, y, right, top] = area;
  const { data } = canvas.getContext('2d').getImageData(x, height - top, right-x, top-y);
  let count = 0;
  for (let offset=0; offset<data.length; offset+=4) {
    if (eligible(...data.subarray(offset, offset+4))) count++;
  }
  return count;
}

async function verify(file, bytes, run, phase) {
  const document = createPdfPreviewDocumentSource(file, bytes, { environmentBonds });
  const snapshot = await document.createPreviewSnapshot();
  const page = snapshot.pages[0];
  const item = page.textItems.find(item => item.text === run);
  assert.equal(item.fontSource, 'system-substitute');
  assert.equal(item.glyphOutlineStatus, 'rendered');
  assert.deepEqual(item.fontSubstitution, { requestedName: requestedFamily, substituteName:'Arial Bold Italic' });
  assert.deepEqual([item.x, item.y, Math.round(item.width*100)], [31, 176, 17568]);
  assert.ok(page.textItems.some(({text,fontSource})=>text==='Standard font control' && fontSource==='standard-font'));
  const [match] = document.readTextPages('missing');
  assert.equal(match.page,1);
  assert.equal(match.source,undefined);
  assert.ok(match.text.includes(run));
  const diagnostic = snapshot.conformance.diagnostics.find(item => item.code==='pdf-font.system-substitution');
  assert.equal(diagnostic.pageNumber, 1);
  assert.match(diagnostic.message, /EchoAbsentFixture-SansBoldItalic.+Arial Bold Italic/);
  const canvas = createCanvas(width,height);
  await renderPdfPageToCanvas({ canvas, page, renderResources:snapshot.renderResources, scale:1,
    browserRuntime:{ document:{createElement:()=>createCanvas(1,1)} } });
  const echoFile = join(output, 'pdf-62-'+phase+'-echo.png');
  writeFileSync(echoFile, canvas.toBuffer('image/png'));
  const compare = join(output, 'pdf-62-'+phase+'-poppler');
  execFileSync('pdftoppm', ['-png','-r','72','-singlefile',file,compare]);
  const png = await loadImage(compare+'.png');
  const reference = createCanvas(width,height);
  reference.getContext('2d').drawImage(png,0,0);
  for (const rendered of [canvas,reference]) {
    assert.ok(inkCount(rendered,fallbackInk,(r,g,b,a)=>r<100 && g<100 && b<100 && a===255)>400);
    assert.ok(inkCount(rendered,skewInk,(r,g,b,a)=>r<100 && r<g && g<b && a===255)>400);
  }
  return item.editTarget;
}

test('Missing simple font retains searchable source and printable substitute after original AST replacement and reopening', async () => {
  mkdirSync(output,{recursive:true});
  const file = join(fixtures,fallbackFixture);
  const original = readFileSync(file);
  assert.deepEqual(original,buildFallbackFixture());
  const target = await verify(file,original,fallbackText,'original');
  const native = createPdf2DocumentSession(file,original,{environmentBonds});
  assert.equal(native.apply({ kind:'pdf.replaceText', pageNumber:1, target, text:replacement }).changed,true);
  const bytes = native.serialize();
  assert.deepEqual(bytes.subarray(0,original.length),original);
  const reopened = join(output,'pdf-62-native-fallback-saved-reopened.pdf');
  writeFileSync(reopened,bytes);
  const before = parsePdfDocumentModel(original);
  const after = parsePdfDocumentModel(bytes);
  assert.notDeepEqual(before.resolve(ref(4)).data,after.resolve(ref(4)).data);
  for (let index=5; index<=10; index++) assert.deepEqual(before.resolve(ref(index)),after.resolve(ref(index)));
  await verify(reopened,bytes,replacement,'reopened');
});
