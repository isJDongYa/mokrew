import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [file, report] = process.argv.slice(2);
assert.ok(file && report);
const source = resolve(file);
const output = resolve(report);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packages = join(tree, 'node_modules/@mokrew');
const runtime = join(packages, 'growth.document.pdf/dist/engine/pdfRuntime');
const load = (base, path) => import(pathToFileURL(join(base, path)).href);
const { writePdfWithFullCrossReference } = await load(runtime, 'document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await load(runtime, 'document/pdfDocumentModel.js');
const { extractPdfSyntax } = await load(runtime, 'document/pdfDocumentHeader.js');
const { pdfStream, pdfName: name } = await load(runtime, 'editing/pdfSessionMutationValues.js');
const { createPdf2DocumentSession } = await load(runtime, 'editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSource } = await load(runtime, 'pdfEngine.js');
const { renderPdfPageToCanvas } = await load(join(packages, 'document/dist/canvas'), 'pdfCanvasDevice.js');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const environmentBonds = { requireById: id => ({
  'mokrew.trait.environment.filesystem': { existsSync, readFileSync },
  'mokrew.trait.environment.module': { createRequire },
}[id]) };
const browserRuntime = { window: { DOMException, DOMMatrix, Image }, document: { createElement: () => createCanvas(1, 1) } };

function equivalentFile(model, phase) {
  const objects = [...model.objects.values()].flatMap(({ objectNumber, generationNumber, value }) => {
    if (value.kind === 'stream' && value.dict.entries.Type?.value === 'XRef') return [];
    if (value.kind === 'stream' && value.dict.entries.Filter?.value === 'BrotliDecode') {
      const decoded = execFileSync('brotli', ['--decompress', '--stdout'], { input: value.data, maxBuffer: 2 ** 20 });
      value = pdfStream(deflateSync(decoded), { ...value.dict.entries, Filter: name('FlateDecode') });
    }
    return [{ ref: { kind: 'ref', objectNumber, generationNumber }, value }];
  });
  const { Root, Info, ID } = model.trailer.entries;
  const path = join(output, phase + '-independent-flate.pdf');
  writeFileSync(path, writePdfWithFullCrossReference(objects, { Root, Info, ID }, '2.0'));
  return path;
}

async function render(path, bytes, model, phase) {
  const native = createPdfPreviewDocumentSource(path, bytes, { environmentBonds });
  const { pages, renderResources } = await native.createPreviewSnapshot(id => id, { pageOffset: 0, pageLimit: 1 });
  const canvas = createCanvas(1, 1);
  await renderPdfPageToCanvas({ canvas, page: pages[0], renderResources, scale: 1, browserRuntime, sharedImageCache: new Map() });
  const reference = execFileSync('pdftoppm', ['-r', '72', '-f', '1', '-l', '1', '-png', '-singlefile', equivalentFile(model, phase)]);
  const image = await loadImage(reference);
  const other = createCanvas(image.width, image.height);
  other.getContext('2d').drawImage(image, 0, 0);
  const sample = raster => Array.from(raster.getContext('2d').getImageData(113, 216, 1, 1).data);
  const echoPixel = sample(canvas);
  const referencePixel = sample(other);
  for (const pixel of [echoPixel, referencePixel])
    assert.ok(pixel[0] < 40 && pixel[1] > 98 && pixel[2] > pixel[1] && pixel[3] === 255, JSON.stringify(pixel));
  assert.ok(echoPixel.every((value, channel) => Math.abs(value - referencePixel[channel]) <= 2));
  writeFileSync(join(output, phase + '-echo.png'), canvas.toBuffer('image/png'));
  writeFileSync(join(output, phase + '-poppler.png'), reference);
  return { page: pages[0], echoPixel, referencePixel, poppler: sha(reference) };
}

mkdirSync(output, { recursive: true });
const bytes = readFileSync(source);
const model = parsePdfDocumentModel(bytes);
const syntax = extractPdfSyntax(model);
assert.equal(syntax.effectiveVersion, '2.0');
assert.ok(syntax.extensions.some(entry => entry.prefix === 'PDFa' && entry.level === 1 && entry.revisionMatches));
const content = model.objects.get('5 0').value;
assert.deepEqual(content.dict.entries.DecodeParms.entries, { Predictor: 2, Columns: 92 });
const before = await render(source, bytes, model, 'source');
assert.ok(before.page.textItems.some(item => item.text === 'Brotli canal registry'));
const editor = createPdf2DocumentSession(source, bytes, { environmentBonds });
const text = 'Registry review recorded';
assert.equal(editor.apply({ kind: 'pdf.appendText', pageNumber: 1, x: 34, y: 160, fontSize: 14, text }).changed, true);
const saved = Buffer.from(editor.save());
editor.close();
assert.deepEqual(saved.subarray(0, bytes.length), bytes);
const reopened = join(output, 'brotli-native-reopened.pdf');
writeFileSync(reopened, saved);
const reopenedModel = parsePdfDocumentModel(readFileSync(reopened));
assert.deepEqual(reopenedModel.objects.get('5 0').value, content);
assert.deepEqual(extractPdfSyntax(reopenedModel).extensions, syntax.extensions);
const after = await render(reopened, saved, reopenedModel, 'reopened');
assert.ok(after.page.textItems.some(item => item.text === text));
assert.deepEqual([after.echoPixel, after.referencePixel], [before.echoPixel, before.referencePixel]);
assert.notEqual(after.poppler, before.poppler);
writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({
  summary: { treeLock: readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim(), files: 1, verified: 1, unverified: 0 },
  results: [{ source, sourceSha256: sha(bytes), reopened, reopenedSha256: sha(saved), pages: 1, version: '2.0',
    status: 'verified', independentDecoder: 'Brotli CLI', independentRenderer: 'Poppler with identical predictor data re-encoded using Flate',
    echoPixel: after.echoPixel, independentPixel: after.referencePixel, retainedBrotliSha256: sha(content.data) }],
}, null, 2) + '\n');
console.log('Verified Brotli predictor data and xref, independent rendered comparison and native save/reopen.');
