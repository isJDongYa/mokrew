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
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { inflateSync } from 'node:zlib';
import { installed, packageFile } from '../document-check.mjs';
import { rgbCharts } from './support/jpeg-charts.mjs';
import { checkedEdit } from './support/history.mjs';
import { comparePage } from './support/compare-render.mjs';
import { dict, name } from './support/model-file.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { compile, engine, parse, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { createPdfIncrementalUpdate } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { createPdfContentRedactedCopy, pdfTextRedactionOptions } = await engine('editing/pdfRedactedCopy');
const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
const check = path => execFileSync(qpdf, ['--check', path], { timeout: 30000 });
const folder = 'arlington-dct-color-transform';
const base = JSON.parse(sample(join(folder, 'manifest.json')).toString()).find(item => item.version === '2.0');
const different = color => [color, ...base.samples.slice(1)];
const charts = rgbCharts('2.0', {
  Raw: different([51, 79, 167]),
  FilterArray: different([99, 111, 77]),
});

function count(buffer, needle) {
  assert.ok(needle.length);
  let total = 0;
  for (let i = buffer.indexOf(needle); i !== -1; i = buffer.indexOf(needle, i + needle.length)) total++;
  return total;
}

async function examine({ source, bytes: input, output: out, manifest: record, label: test }) {
  assert.equal(sha(input), record.sha256);
  const affected = record.swatches.filter(item => ['Raw', 'FilterArray'].includes(item.id));
  assert.equal(affected.length, 2);

  const original = await comparePage(source, parse(input), test + '-source');
  for (const item of affected) {
    const expected = (item.samples ?? record.samples)[0];
    for (const canvas of [original.native, original.reference]) {
      const data = canvas.getContext('2d').getImageData(item.x + 24, canvas.height - item.y - 64, 1, 1).data;
      assert.deepEqual([...data].slice(0, 3), expected);
    }
  }
  const session = open(source, input, { environmentBonds });
  const markedPath = join(out, 'marked.pdf');
  try {
    for (const swatch of affected) {
      checkedEdit(session, { kind: 'pdf.addRedactAnnotation', pageNumber: 1,
        x: swatch.x + 10, y: swatch.y + 53, width: 25, height: 24 });
    }
    const bytes = Buffer.from(session.serialize());
    assert.deepEqual(bytes, Buffer.from(compile(session.ast())));
    writeFileSync(markedPath, bytes);
  } finally { session.close() }
  check(markedPath);
  const marked = parse(readFileSync(markedPath));
  const { model } = marked;
  const ref = objectNumber => ({ kind: 'ref', objectNumber, generationNumber: 0 });
  const page=model.getPages()[0];
  assert.equal(model.header.version,'2.0');
  const annotations = model.resolve(page.dict.entries.Annots);
  assert.equal(annotations.length, affected.length);
  const [annotation] = annotations;
  const originals = model.resolve(page.resources.entries.XObject).entries;
  for (const item of record.swatches) assert.equal(sha(model.resolve(originals[item.id]).data), item.streamSha256);
  const appearanceRef=model.resolve(annotation).entries.AP.entries.N;
  const appearance=model.resolve(appearanceRef);
  const resources=appearance.dict.entries.Resources;
  const states=resources.entries.ExtGState;
  const originalState=states.entries.GS0;
  assert.match(appearance.data.toString('latin1'),/\/GS0 gs/u);
  const nextObject=model.trailer.entries.Size;
  assert.ok(Number.isSafeInteger(nextObject));

  function replaceState(value,objects=[]) {
    const nextStates=dict({...states.entries,GS0:value});
    const nextResources=dict({...resources.entries,ExtGState:nextStates});
    const nextAppearance={...appearance,dict:dict({...appearance.dict.entries,Resources:nextResources})};
    const revised=createPdfIncrementalUpdate(model,{objects:[{ref:appearanceRef,value:nextAppearance},...objects]});
    return parse(revised);
  }

  function redact(ast) {
    const options=pdfTextRedactionOptions(ast.model);
    const selected=options.marks.map(mark=>mark.id);
    assert.equal(selected.length,affected.length);
    return createPdfContentRedactedCopy(ast, { markIds: selected }, environmentBonds, canvas);
  }

  const indirect=ref(nextObject);
  const indirectOpacity=redact(replaceState(indirect,[{ref:indirect,value:originalState}]));
  const directOpacity=redact(marked);
  assert.equal(directOpacity.images,2);
  assert.equal(indirectOpacity.images,2);
  assert.throws(()=>redact(replaceState(null)),/shared PDF image.+visibility could not be verified/u);

  const maskRef=ref(nextObject);
  const maskGroup={kind:'stream',dict:dict({Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,25,24],
    Group:dict({S:name('Transparency'),CS:name('DeviceRGB')}),Resources:dict({})}),
    data:Buffer.from('.5 g 0 0 25 24 re f','ascii')};
  const activeMask=dict({...originalState.entries,SMask:dict({S:name('Luminosity'),G:maskRef})});
  assert.throws(()=>redact(replaceState(activeMask,[{ref:maskRef,value:maskGroup}])),
    /shared PDF image.+visibility could not be verified/u);

  async function verify(result, label) {
    const path = join(out, label + '.pdf');
    writeFileSync(path, result.bytes);
    check(path);
    const bytes = readFileSync(path);
    const ast = parse(bytes);
    assert.deepEqual(Buffer.from(compile(ast)), bytes);
    const reopened = ast.model;
    assert.equal(reopened.xref.revisions.length, 1);
    const [page] = reopened.getPages();
    assert.equal(page.dict.entries.Annots, undefined);
    const xObjects = reopened.resolve(page.resources.entries.XObject).entries;
    const { native, reference, rendered } = await comparePage(path, ast, test + '-' + label);
    const samples = affected.map(({ id, x, y }) => {
      const stream = reopened.resolve(xObjects[id]);
      assert.equal(stream.dict.entries.Filter.value, 'FlateDecode');
      assert.equal(stream.dict.entries.DecodeParms, undefined);
      // Other image objects in the archived chart deliberately reuse the JPEG.
      // Only the untouched objects may still contain it after a full rewrite.
      const compressed = model.resolve(originals[id]).data;
      const surviving = record.swatches.filter(item => !affected.includes(item));
      const allowed = surviving.reduce((sum, item) => sum + count(model.resolve(originals[item.id]).data, compressed), 0);
      if (test === 'generated') assert.equal(allowed, 0);
      assert.equal(count(bytes, compressed), allowed, id);
      const streams = [...reopened.objects.values()].filter(({ value }) => value?.kind === 'stream');
      assert.equal(streams.reduce((sum, { value }) => sum + count(value.data, compressed), 0), allowed);
      if (test === 'generated' && id === 'FilterArray') assert.ok(!bytes.includes(inflateSync(compressed)));
      const image = inflateSync(stream.data);
      const read = (column, row) => [...image.subarray((row * 32 + column) * 3, (row * 32 + column) * 3 + 3)];
      const expected = [[0, 0, 0], record.samples[1]];
      const raw = [read(8, 8), read(24, 8)];
      assert.deepEqual(raw, expected);
      const render = canvas => {
        const context = canvas.getContext('2d');
        const pair = [24, 64].map(dx => [...context.getImageData(x + dx, canvas.height - y - 64, 1, 1).data].slice(0, 3));
        assert.deepEqual(pair, expected, id);
        return pair;
      };
      return { id, raw, allowed, native: render(native), poppler: render(reference) };
    });
    for (const item of record.swatches.filter(item => !affected.includes(item))) {
      assert.equal(sha(reopened.resolve(xObjects[item.id]).data), item.streamSha256);
    }
    return { path, sha256: sha(bytes), rendered, samples };
  }

  const direct = await verify(directOpacity, 'direct-opacity-state');
  const indirectResult = await verify(indirectOpacity, 'indirect-opacity-state');
  assert.deepEqual(direct.rendered, indirectResult.rendered);
  assert.deepEqual(readFileSync(source), input);
  save(test + '-redaction', { source, direct, indirect: indirectResult,
    rejected: ['unresolved appearance graphics state', 'active appearance soft mask'] });
}
for (const chart of charts) await examine(chart);
console.log('Reopened direct and indirect copies and verified the image data and both renderers.');
