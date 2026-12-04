import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [mode, directory, report] = process.argv.slice(2);
assert.ok(['generate', 'verify'].includes(mode) && directory && report);
const fixtures = resolve(directory);
const output = resolve(report);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const installed = join(tree, 'node_modules/@mokrew');
const runtime = process.env.MOKREW_PDF_RUNTIME ?? join(installed, 'growth.document.pdf/dist/engine/pdfRuntime');
const load = (base, path) => import(pathToFileURL(join(base, path)).href);
const native = path => load(runtime, path);
const { parsePdfDocumentModel } = await native('document/pdfDocumentModel.js');
const { createPdfFile } = await native('document/pdfIncrementalUpdate.js');
const { pdfDict: dict, pdfName: name, pdfRef: ref, pdfStream } = await native('editing/pdfSessionMutationValues.js');
const { readPdfSfntTables, pdfSfntTableSlice } = await native('font/pdfTruetypeReader.js');
const { decodePdfEmbeddedStreamData } = await native('filters/pdfEmbeddedStreamData.js');
const { createPdf2DocumentSession } = await native('editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSource } = await native('pdfEngine.js');
const { renderPdfPageToCanvas } = await load(join(installed, 'document/dist/canvas'), 'pdfCanvasDevice.js');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const environmentBonds = { requireById: id => ({
  'mokrew.trait.environment.filesystem': { existsSync, readFileSync },
  'mokrew.trait.environment.module': { createRequire },
}[id]) };
const browserRuntime = { window: { DOMException, DOMMatrix, Image }, document: { createElement: () => createCanvas(1, 1) } };
const file = 'pdf17-cid-truetype-opentype-metrics.pdf';
const source = join(fixtures, file);
const previous = join(dirname(fixtures), 'pdf-60-native-cid-vertical-and-cff-fonts.pdf');

function metrics(program) {
  const tables = readPdfSfntTables(program);
  const header = pdfSfntTableSlice(program, tables, 'head');
  const units = header.readUInt16BE(18);
  const os = pdfSfntTableSlice(program, tables, 'OS/2');
  const hhea = pdfSfntTableSlice(program, tables, 'hhea');
  const scale = number => Math.round(number * 1000 / units);
  return {
    Leading: scale(hhea.readInt16BE(8)),
    AvgWidth: scale(os.readInt16BE(2)),
    MaxWidth: scale(hhea.readUInt16BE(10)),
    Style: dict({ Panose: { kind: 'hex-bytes', data: os.subarray(30, 42) } }),
  };
}

function generate() {
  const model = parsePdfDocumentModel(readFileSync(previous));
  const { FontFile2, ...descriptor } = model.resolve(ref(11)).entries;
  const oldStream = model.resolve(FontFile2);
  const program = decodePdfEmbeddedStreamData(model.objects, oldStream);
  const objects = [...model.objects.values()].map(({ objectNumber, generationNumber, value }) => ({
    ref: { kind: 'ref', objectNumber, generationNumber },
    value: objectNumber === 11 ? dict({ ...descriptor, ...metrics(program), FontFile3: FontFile2 })
      : objectNumber === FontFile2.objectNumber ? pdfStream(program, { Subtype: name('OpenType') }) : value,
  }));
  // Versions of the atlas share the same embedded font program and glyph origin coordinates.
  writeFileSync(source, createPdfFile(objects, model.trailer.entries.Root, model.trailer.entries.Info, '1.7'));
}

function verifyFont(model) {
  const descriptor = model.resolve(ref(11)).entries;
  const programStream = model.resolve(descriptor.FontFile3);
  assert.equal(programStream.dict.entries.Subtype.value, 'OpenType');
  assert.equal(descriptor.FontFile2, undefined);
  const program = decodePdfEmbeddedStreamData(model.objects, programStream);
  const expected = metrics(program);
  assert.equal(descriptor.Style.entries.Panose, expected.Style.entries.Panose.data.toString('latin1'));
  for (const key of ['Leading', 'AvgWidth', 'MaxWidth']) assert.equal(descriptor[key], expected[key]);
  return sha(program);
}

async function render(path, bytes, title) {
  const document = createPdfPreviewDocumentSource(path, bytes, { environmentBonds });
  const { pages, renderResources } = await document.createPreviewSnapshot(id => id, { pageOffset: 0, pageLimit: 1 });
  const canvas = createCanvas(1, 1);
  await renderPdfPageToCanvas({ canvas, page: pages[0], renderResources, scale: 1, browserRuntime, sharedImageCache: new Map() });
  const poppler = execFileSync('pdftoppm', ['-r', '72', '-f', '1', '-l', '1', '-png', '-singlefile', path], { stdio: ['ignore', 'pipe', 'pipe'] });
  const independent = await loadImage(poppler);
  const reference = createCanvas(independent.width, independent.height);
  reference.getContext('2d').drawImage(independent, 0, 0);
  function glyphs(raster) {
    const ctx = raster.getContext('2d');
    const pixels = [[39, 261], [60, 258], [112, 258], [273, 245], [275, 137]].map(([x, y]) =>
      Array.from(ctx.getImageData(x, raster.height - y, 1, 1).data));
    assert.ok(pixels.every(([red, green, blue, alpha]) => alpha > 245 && Math.max(red, green, blue) < 85), JSON.stringify(pixels));
    return sha(ctx.getImageData(28, raster.height - 268, 260, 135).data);
  }
  writeFileSync(join(output, title + '-echo.png'), canvas.toBuffer('image/png'));
  writeFileSync(join(output, title + '-poppler.png'), poppler);
  return { page: pages[0], glyphs: { echo: glyphs(canvas), poppler: glyphs(reference) }, poppler: sha(poppler) };
}

mkdirSync(fixtures, { recursive: true });
mkdirSync(output, { recursive: true });
if (mode === 'generate') generate();
const bytes = readFileSync(source);
const initial = parsePdfDocumentModel(bytes);
const font = verifyFont(initial);
const before = await render(source, bytes, 'source');
const original = await render(previous, readFileSync(previous), 'truetype-reference');
assert.deepEqual(before.glyphs, original.glyphs);
const target = before.page.textItems.find(item => item.text === 'OpenType CFF')?.editTarget;
assert.ok(target, 'The source heading has a native text edit target');
const session = createPdf2DocumentSession(source, bytes, { environmentBonds });
const heading = 'Included CFF';
assert.equal(session.apply({ kind: 'pdf.replaceText', pageNumber: 1, target, text: heading }).changed, true);
const saved = Buffer.from(session.save());
session.close();
assert.deepEqual(saved.subarray(0, bytes.length), bytes);
const reopened = join(output, 'native-reopened-' + file);
writeFileSync(reopened, saved);
const after = parsePdfDocumentModel(readFileSync(reopened));
assert.deepEqual(after.resolve(ref(11)), initial.resolve(ref(11)));
assert.equal(font, verifyFont(after));
const revised = await render(reopened, saved, 'reopened');
assert.deepEqual(revised.glyphs, before.glyphs);
assert.ok(revised.page.textItems.some(item => item.text === heading));
assert.notEqual(revised.poppler, before.poppler, 'The independently rendered heading changed');
const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary: { treeLock, files: 1, verified: 1, unverified: 0 },
  results: [{ source, reopened, sourceSha256: sha(bytes), reopenedSha256: sha(saved),
    status: 'verified', pages: 1, version: '1.7', glyphs: revised.glyphs, fontSha256: font }] }, null, 2) + '\n');
console.log('Verified CID font descriptors and text edit with the same authored glyph pixels in Echo and Poppler.');
