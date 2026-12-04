import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync, inflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [mode, directory, report] = process.argv.slice(2);
assert.ok(['generate', 'verify'].includes(mode) && directory && report);
const fixtures = resolve(directory);
const output = resolve(report);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packages = join(tree, 'node_modules/@mokrew');
const runtime = join(packages, 'growth.document.pdf/dist/engine/pdfRuntime');
const load = (root, file) => import(pathToFileURL(join(root, file)).href);
const { createPdfFile } = await load(runtime, 'document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await load(runtime, 'document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await load(runtime, 'editing/pdfDocumentSession.js');
const { pdfDict: dict, pdfName: name, pdfRef: ref, pdfStream } = await load(runtime, 'editing/pdfSessionMutationValues.js');
const { createPdfPreviewDocumentSource } = await load(runtime, 'pdfEngine.js');
const { renderPdfPageToCanvas } = await load(join(packages, 'document/dist/canvas'), 'pdfCanvasDevice.js');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const browserRuntime = { window: { DOMException, DOMMatrix, Image }, document: { createElement: () => createCanvas(1, 1) } };
const environmentBonds = { requireById: id => ({
  'mokrew.trait.environment.filesystem': { existsSync, readFileSync },
  'mokrew.trait.environment.module': { createRequire },
}[id]) };
const program = '{ dup 1 exch sub exch 1 exch sub 1 }';
const source = join(fixtures, 'pdf13-flate-calculator-separation-tint.pdf');

function generate() {
  const stream = (data, entries = {}) => pdfStream(Buffer.from(data), entries);
  const objects = [
    dict({ Type: name('Catalog'), Pages: ref(2) }),
    dict({ Type: name('Pages'), Count: 1, Kids: [ref(3)] }),
    dict({ Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 306, 166], Contents: ref(4),
      Resources: dict({ ColorSpace: dict({ PressBlue: [name('Separation'), name('HarborBlue'), name('DeviceRGB'), ref(5)] }),
        Font: dict({ F1: ref(6) }) }) }),
    stream('q 1 g 0 0 306 166 re f /PressBlue cs .25 scn 18 57 74 54 re f .6 scn 116 57 74 54 re f ' +
      '1 scn 214 57 74 54 re f Q BT /F1 14 Tf 18 137 Td (Harbor ink control strip) Tj ET'),
    stream(deflateSync(program), { FunctionType: 4, Domain: [0, 1], Range: [0, 1, 0, 1, 0, 1], Filter: name('FlateDecode'),
      DecodeParms: dict({ Predictor: 1 }) }),
    dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica') }),
    dict({ Title: 'Harbor spot ink report' }),
  ].map((value, index) => ({ ref: ref(index + 1), value }));
  writeFileSync(source, createPdfFile(objects, ref(1), ref(7), '1.3'));
}

function expectTint(canvas) {
  const ctx = canvas.getContext('2d');
  const samples = [55, 153, 251].map(x => Array.from(ctx.getImageData(x, 82, 1, 1).data).slice(0, 3));
  for (const [index, sample] of samples.entries()) {
    const expected = [191, 102, 0][index];
    assert.ok(sample[2] >= 251 && sample.slice(0, 2).every(value => Math.abs(value - expected) <= 4), JSON.stringify(samples));
  }
  return samples;
}

async function render(path, bytes, stage) {
  const document = createPdfPreviewDocumentSource(path, bytes, { environmentBonds });
  const { pages, renderResources } = await document.createPreviewSnapshot(id => id, { pageOffset: 0, pageLimit: 1 });
  const real = createCanvas(1, 1);
  await renderPdfPageToCanvas({ canvas: real, page: pages[0], renderResources, scale: 1, browserRuntime, sharedImageCache: new Map() });
  const independent = execFileSync('pdftoppm', ['-r', '72', '-f', '1', '-l', '1', '-png', '-singlefile', path]);
  const reference = await loadImage(independent);
  const canvas = createCanvas(reference.width, reference.height);
  canvas.getContext('2d').drawImage(reference, 0, 0);
  writeFileSync(join(output, stage + '-echo.png'), real.toBuffer('image/png'));
  writeFileSync(join(output, stage + '-poppler.png'), independent);
  return { page: pages[0], samples: [expectTint(real), expectTint(canvas)], independent: sha(independent) };
}

mkdirSync(fixtures, { recursive: true });
mkdirSync(output, { recursive: true });
if (mode === 'generate') generate();
const bytes = readFileSync(source);
const model = parsePdfDocumentModel(bytes);
const before = await render(source, bytes, 'source');
const expected = model.resolve(ref(5));
assert.equal(inflateSync(expected.data).toString(), program);
assert.equal(expected.dict.entries.Filter.value, 'FlateDecode');
const target = before.page.textItems.find(item => item.text === 'Harbor ink control strip')?.editTarget;
assert.ok(target);
const editor = createPdf2DocumentSession(source, bytes, { environmentBonds });
const heading = 'Harbor ink control strip, second pass';
assert.equal(editor.apply({ kind: 'pdf.replaceText', pageNumber: 1, target, text: heading }).changed, true);
const saved = Buffer.from(editor.save());
editor.close();
assert.deepEqual(saved.subarray(0, bytes.length), bytes);
const reopened = join(output, 'native-reopened.pdf');
writeFileSync(reopened, saved);
const reopenedModel = parsePdfDocumentModel(readFileSync(reopened));
assert.deepEqual(reopenedModel.resolve(ref(5)), expected);
const after = await render(reopened, saved, 'reopened');
assert.deepEqual(after.samples, before.samples);
assert.notEqual(after.independent, before.independent);
assert.ok(after.page.textItems.some(item => item.text === heading));
writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({
  summary: { treeLock: readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim(), files: 1, verified: 1, unverified: 0 },
  results: [{ source, sourceSha256: sha(bytes), reopened, reopenedSha256: sha(saved), version: '1.3', pages: 1,
    status: 'verified', tintSamples: after.samples, calculatorStreamSha256: sha(expected.data) }],
}, null, 2) + '\n');
console.log('Verified PDF 1.3 compressed calculator tint, both renderers and native text save/reopen.');
