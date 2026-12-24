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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { execFileSync } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { deflateSync, inflateSync } from 'node:zlib';
import { compareEdit } from './support/compare-render.mjs';
import { engine, fixtures, out, sample, save, sha, verifier } from './support/runtime.mjs';

const { writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { extractPdfSyntax } = await engine('document/pdfDocumentHeader');
const { pdfStream, pdfName: name } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');

function equivalentFile(_path, model, phase) {
  const objects = [...model.objects.values()].flatMap(({ objectNumber, generationNumber, value }) => {
    if (value.kind === 'stream' && value.dict.entries.Type?.value === 'XRef') return [];
    if (value.kind === 'stream' && value.dict.entries.Filter?.value === 'BrotliDecode') {
      const decoded = execFileSync('brotli', ['--decompress', '--stdout'], { input: value.data, maxBuffer: 2 ** 20 });
      value = pdfStream(deflateSync(decoded), { ...value.dict.entries, Filter: name('FlateDecode') });
    }
    return [{ ref: { kind: 'ref', objectNumber, generationNumber }, value }];
  });
  const { Root, Info, ID } = model.trailer.entries;
  const path = join(out, phase + '-independent-flate.pdf');
  writeFileSync(path, writePdfWithFullCrossReference(objects, { Root, Info, ID }, '2.0'));
  return path;
}

test('Brotli predictor retains its content stream and renders as independently decoded Flate', async () => {
  const text = 'Registry review recorded';
  const { before, after } = await compareEdit('comparison-38-brotli-extension-registry.pdf', 'predictor',
    () => ({ operation: 'appendText', pageNumber: 1, x: 34, y: 160, fontSize: 14, text }), equivalentFile);
  const syntax = extractPdfSyntax(before.model);
  assert.equal(syntax.effectiveVersion, '2.0');
  assert.ok(syntax.extensions.some(entry => entry.prefix === 'PDFa' && entry.level === 1 && entry.revisionMatches));
  const content = before.model.objects.get('5 0').value;
  assert.deepEqual(content.dict.entries.DecodeParms.entries, { Predictor: 2, Columns: 92 });
  assert.ok(before.page.textItems.some(item => item.text === 'Brotli canal registry'));
  assert.deepEqual(after.model.objects.get('5 0').value, content);
  assert.ok(after.page.textItems.some(item => item.text === text));
  const pixels = frame => {
    const pair = [frame.native, frame.reference].map(bitmap => Array.from(bitmap.getContext('2d').getImageData(113, 216, 1, 1).data));
    for (const pixel of pair) {
      assert.ok(pixel[0] < 40 && pixel[1] > 98 && pixel[2] > pixel[1] && pixel[3] === 255, JSON.stringify(pixel));
    }
    assert.ok(pair[0].every((value, channel) => Math.abs(value - pair[1][channel]) <= 2));
    return pair;
  };
  assert.deepEqual(pixels(after), pixels(before));
  assert.notEqual(after.rendered.reference, before.rendered.reference);
  save('predictor', { pixels: pixels(after), stream: sha(content.data) });
});

function expectTint(canvas) {
  const ctx = canvas.getContext('2d');
  const samples = [55, 153, 251].map(x => Array.from(ctx.getImageData(x, 82, 1, 1).data).slice(0, 3));
  for (const [index, sample] of samples.entries()) {
    const expected = [191, 102, 0][index];
    assert.ok(sample[2] >= 251 && sample.slice(0, 2).every(value => Math.abs(value - expected) <= 4), JSON.stringify(samples));
  }
  return samples;
}

test('a native text change leaves a compressed separation tint function and its three ink levels intact', async () => {
  const heading = 'Harbor ink control strip, second pass';
  const { before, after } = await compareEdit('arlington-calculator-tint/pdf13-flate-calculator-separation-tint.pdf',
    'tint', ({page}) => {
      const target = page.textItems.find(item => item.text === 'Harbor ink control strip')?.editTarget;
      assert.ok(target);
      return { operation: 'replaceText', pageNumber: 1, target, text: heading };
    });
  const stream = model => model.resolve({ kind: 'ref', objectNumber: 5, generationNumber: 0 });
  const expected = stream(before.model);
  assert.equal(inflateSync(expected.data).toString(), '{ dup 1 exch sub exch 1 exch sub 1 }');
  assert.equal(expected.dict.entries.Filter.value, 'FlateDecode');
  assert.deepEqual(stream(after.model), expected);
  assert.ok(after.page.textItems.some(item => item.text === heading));
  const levels = frame => [frame.native, frame.reference].map(expectTint);
  assert.deepEqual(levels(after), levels(before));
  assert.notEqual(after.rendered.reference, before.rendered.reference);
  save('tint', { levels: levels(after), calculator: sha(expected.data) });
});

function measureColumns(canvas,columns) {
  const context=canvas.getContext('2d');
  return columns.map(column=>{
    const x=Math.floor(column.x)-18;
    const y=Math.floor(canvas.height-column.y)-15;
    const data=context.getImageData(x,y,45,300).data;
    let count=0;
    for (let i=0;i<data.length;i+=4) {
      if (data[i+3]>127 && Math.min(data[i],data[i+1],data[i+2])<160) count++;
    }
    return count;
  });
}

test('all six vertical Japanese CID columns retain their punctuation, ink and exact pixels after a metadata edit', async () => {
  const file = 'arlington-reference-cid/pdf-association-vertical-cid-text.pdf';
  assert.equal(sha(sample(file)), '64df210d4b119e2af344911a6711764a3569c970265b8b61a2fa08b6c1fe073c');
  // The Japanese runs are drawn from the rightmost column to the leftmost.
  const expected = ['縦書きのテスト', '「括弧も縦書き。」', '【括弧も縦書き。】', '〔括弧も縦書き。〕', '『括弧も縦書き。』', '句読点、棒ですー。'];
  const { before, after } = await compareEdit(file, 'cid',
    () => ({ operation: 'setMetadata', values: { Title: 'Vertical Japanese CID witness' } }));
  const positions = JSON.parse(execFileSync(verifier, ['-c', `import json, sys, pikepdf
files = []
for path in sys.argv[1:]:
    with pikepdf.open(path) as pdf:
        xs = []
        font = ''
        for args, op in pikepdf.parse_content_stream(pdf.pages[0]):
            if str(op) == 'Tf':
                font = str(args[0])
            if str(op) == 'Tm' and font == '/Japanese':
                xs.append(float(args[4]))
        files.append(xs)
        if len(files) == 2:
            assert str(pdf.docinfo.Title) == 'Vertical Japanese CID witness'
print(json.dumps(files))`, join(fixtures, file), join(out, 'cid-saved.pdf')]));
  assert.deepEqual(positions[0], [465.06, 389.45999, 342.23999, 295.01999, 247.73999, 172.2]);
  assert.deepEqual(positions[1], positions[0]);
  for (const frame of [before, after]) {
    const columns = frame.page.textItems.filter(item => item.fontName === 'HiraMinPro-W3-Identity-V');
    assert.deepEqual(columns.map(item => item.text), expected);
    assert.deepEqual(columns.map(item => item.x), positions[0]);
    const ink = [frame.native, frame.reference].map(bitmap => measureColumns(bitmap, columns));
    for (const counts of ink) assert.ok(counts.every(count => count >= 280), counts.join(', '));
    save(frame === before ? 'cid-input' : 'cid-reopened', { ink, expected, x: positions[0] });
  }
  assert.deepEqual(after.rendered, before.rendered);
});
