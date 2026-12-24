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
import { execFileSync, spawnSync } from 'node:child_process';
import * as files from 'node:fs';
import { basename, join } from 'node:path';
import test from 'node:test';
import { deflateSync, inflateSync } from 'node:zlib';
import { packageFile } from '../document-check.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds, paintPage } from './support/raster.mjs';
import { compile, engine, out, parse, sample, save, sha } from './support/runtime.mjs';

const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { decodePdfEmbeddedStreamData: decode, pdfStreamStorageDictionary } = await engine('filters/pdfEmbeddedStreamData');
const { decodePdfStreamData } = await engine('filters/pdfFilters');
const folder = 'arlington-postscript-storage/';
const manifest = JSON.parse(sample(folder + 'postscript-storage-source.json'));
const title = 'Legacy PostScript inspection card';
const columns = 33, Filter = n('FlateDecode'), DecodeParms = d({ Predictor: 12, Colors: 1, BitsPerComponent: 8, Columns: columns });

function line(text) {
  return Buffer.from(text.padEnd(Math.ceil(text.length / columns) * columns));
}
const examples = [
  ['InlinePS', false], ['ExternalPS', false, 'print-inline-source.flate'],
  ['InlinePass', true], ['ExternalPass', true, 'empty-pdf-fallback.flate'],
].map(([key, wrapper, sidecar]) => ({
  key, wrapper, sidecar,
  print: line('% ' + key + ' printer-only fragment\ngsave 1 0 0 setrgbcolor\n0 0 190 100 rectfill grestore\n'),
  fallback: line('% ' + key + ' LanguageLevel 1 fragment\ngsave 0 0 0 setrgbcolor\n'
    + 'newpath 0 0 moveto 20 0 lineto 20 20 lineto closepath fill grestore\n'),
}));

function pack(bytes) {
  assert.equal(bytes.length % columns, 0);
  const data = [];
  bytes.forEach((b, i) => {
    if (i % columns === 0) data.push(2);
    data.push(b - (bytes[i - columns] ?? 0));
  });
  return deflateSync(Buffer.from(data));
}

function unpack(bytes) {
  const rows = inflateSync(bytes), width = columns + 1;
  assert.equal(rows.length % width, 0);
  const data = Buffer.alloc(rows.length / width * columns);
  let pos = 0;
  for (let i = 0; i < rows.length; i += width) {
    assert.equal(rows[i], 2);
    for (let j = 1; j < width; j++, pos++) data[pos] = rows[i + j] + (data[pos - columns] ?? 0);
  }
  return data;
}

function rebuild(Producer) {
  const values = [d({ Type: n('Catalog'), Pages: ref(2) }), d({ Type: n('Pages'), Kids: [ref(3)], Count: 1 }), null];
  const add = value => ref(values.push(value));
  const stream = (data, fields = {}) => add(pdfStream(data, fields));
  const block = bytes => stream(pack(bytes), { Filter, DecodeParms });
  const XObject = {}, sidecars = new Map();
  for (const { key, wrapper, print, sidecar, fallback } of examples) {
    const Level1 = block(fallback);
    const fields = wrapper && { Subtype2: n('PS'), PS: block(print), FormType: 1, BBox: [0, 0, 0, 0], Matrix: [1, 0, 0, 1, 0, 0] };
    const body = pack(wrapper ? Buffer.alloc(0) : print);
    if (sidecar) sidecars.set(sidecar, body);
    const storage = sidecar ? { F: sidecar, FFilter: Filter, FDecodeParms: DecodeParms } : { Filter, DecodeParms };
    XObject[key] = stream(sidecar ? Buffer.alloc(0) : body, {
      Type: n('XObject'), Subtype: n(wrapper ? 'Form' : 'PS'), Level1, ...storage, ...fields,
    });
  }
  const Contents = stream(Buffer.from(['1 1 1 rg 0 0 320 240 re f', '.08 .52 .69 rg 196 86 75 72 re f',
    ...examples.map(({ key }) => 'q /' + key + ' Do Q'), ''].join('\n')));
  values[2] = d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 320, 240], Resources: d({ XObject: d(XObject) }), Contents });
  const info = add(d({ Title: title, Producer }));
  return { bytes: createPdfFile(values.map((value, i) => ({ ref: ref(i + 1), value })), ref(1), info, '1.2'), sidecars };
}

test('Bad predictor dimensions and truncated rows are rejected', () => {
  const bad = d({ ...DecodeParms.entries, Columns: -1 });
  assert.throws(() => decodePdfStreamData(pack(Buffer.alloc(0)), d({ Filter, DecodeParms: bad })), /invalid PDF predictor dimensions/iu);
  assert.throws(() => decodePdfStreamData(deflateSync(Buffer.alloc(columns + 2, 2)), d({ Filter, DecodeParms })), /predictor row is truncated/iu);
});

function graph(ast, sidecars, expected) {
  assert.equal(ast.source.effectiveVersion, '1.2');
  assert.equal(ast.pages.length, 1);
  const { model } = ast, resources = model.getPages()[0].resources.entries;
  assert.equal(model.resolve(model.trailer.entries.Info).entries.Title, expected);
  const items = model.resolve(resources.XObject).entries;
  return examples.map(({ key, wrapper, sidecar, print, fallback }) => {
    const object = model.resolve(items[key]), fields = object.dict.entries;
    assert.equal(fields.Type.value, 'XObject');
    assert.equal(fields.Subtype.value, wrapper ? 'Form' : 'PS');
    assert.equal(fields.Length, object.data.length);
    assert.equal(fields.Level1.kind, 'ref');
    const levelOne = model.resolve(fields.Level1);
    assert.deepEqual(unpack(levelOne.data), fallback);
    assert.deepEqual(decode(model.objects, levelOne), fallback);
    const encoded = sidecar ? sidecars.get(sidecar) : object.data;
    const body = wrapper ? Buffer.alloc(0) : print;
    let logical;
    if (sidecar) {
      assert.equal(fields.F, sidecar);
      assert.deepEqual(fields.FFilter, Filter);
      assert.deepEqual(fields.FDecodeParms, DecodeParms);
      assert.equal(object.data.length, 0);
      assert.throws(() => decode(model.objects, object), /no embedded data/u);
      logical = decodePdfStreamData(encoded, pdfStreamStorageDictionary(object.dict));
    } else {
      assert.deepEqual(fields.Filter, Filter);
      assert.deepEqual(fields.DecodeParms, DecodeParms);
      logical = decode(model.objects, object);
    }
    assert.deepEqual(logical, body);
    assert.deepEqual(unpack(encoded), body);
    if (wrapper) {
      assert.equal(fields.Subtype2.value, 'PS');
      assert.equal(fields.PS.kind, 'ref');
      assert.equal(fields.FormType, 1);
      assert.deepEqual(fields.BBox, [0, 0, 0, 0]);
      assert.deepEqual(fields.Matrix, [1, 0, 0, 1, 0, 0]);
      const alternate = model.resolve(fields.PS);
      assert.deepEqual(decode(model.objects, alternate), print);
      assert.deepEqual(unpack(alternate.data), print);
    }
    const properties = ['Level1', 'Filter', 'DecodeParms', 'F', 'FFilter', 'FDecodeParms'];
    const keys = properties.filter(name => Object.hasOwn(fields, name));
    assert.deepEqual(keys, sidecar ? ['Level1', 'F', 'FFilter', 'FDecodeParms'] : ['Level1', 'Filter', 'DecodeParms']);
    return { key, wrapper, keys, reference: items[key], encoded: sha(encoded), logical: sha(logical), printer: sha(print), levelOne: sha(fallback) };
  });
}

async function paint(path, ast, bonds, stage) {
  execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
  const { canvas: native } = await paintPage(path, ast, 1, 1, bonds);
  const result = spawnSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-singlefile', '-png', path], { timeout: 15000 });
  assert.equal(result.status, 0, result.error?.message ?? result.stderr.toString());
  const png = result.stdout;
  const diagnostics = result.stderr.toString().split(/\r?\n/u).filter(Boolean);
  for (const line of diagnostics) assert.equal(line, "Syntax Error: Bad 'Filter' attribute in stream");
  const image = await canvas.loadImage(png);
  const reference = canvas.createCanvas(image.width, image.height);
  reference.getContext('2d').drawImage(image, 0, 0);
  for (const surface of [native, reference]) {
    assert.deepEqual([surface.width, surface.height], [320, 240]);
    const point = (x, y) => [...surface.getContext('2d').getImageData(x, surface.height - y, 1, 1).data];
    for (const [x, y] of [[82, 40], [14, 5]]) assert.deepEqual(point(x, y), [255, 255, 255, 255]);
    assert.ok(point(220, 120).every((v, i) => Math.abs(v - [20, 133, 176, 255][i]) <= 2));
  }
  const bitmap = native.toBuffer('image/png');
  files.writeFileSync(join(out, stage + '-native.png'), bitmap);
  files.writeFileSync(join(out, stage + '-poppler.png'), png);
  return { native: sha(bitmap), reference: sha(png), diagnostics };
}

test('PostScript data remains inert in all four storage forms, with no automatic companion lookup', async () => {
  const source = sample(folder + manifest.filename);
  assert.equal(sha(source), manifest.sha256);
  const { model } = parse(source);
  // Retain the archive's producer string to compare the complete regenerated PDF byte for byte.
  const { bytes, sidecars } = rebuild(model.resolve(model.trailer.entries.Info).entries.Producer);
  assert.deepEqual(bytes, source);
  assert.equal(sidecars.size, 2);
  for (const [name, data] of sidecars) {
    assert.equal(sha(data), manifest.sidecars[name]);
    assert.deepEqual(sample(folder + name), data);
    files.writeFileSync(join(out, name), data);
  }
  const requests = [];
  const monitored = { ...files };
  for (const op of ['existsSync', 'readFileSync', 'openSync', 'statSync']) {
    monitored[op] = (path, ...args) => {
      if (typeof path === 'string' && sidecars.has(basename(path))) requests.push({ path, op });
      return files[op](path, ...args);
    };
  }
  const bonds = { requireById: id => id === 'mokrew.trait.environment.filesystem' ? monitored : environmentBonds.requireById(id) };
  const path = join(out, manifest.filename), output = join(out, 'inspected.pdf');
  files.writeFileSync(path, bytes);
  const doc = open(path, bytes, { environmentBonds: bonds });
  const Title = 'Inspected legacy PostScript storage';
  try {
    const before = graph(doc.ast(), sidecars, title);
    const original = await paint(path, doc.ast(), bonds, 'initial');
    const edited = checkedEdit(doc, { operation: 'setMetadata', values: { Title } });
    const saved = Buffer.from(doc.serialize());
    assert.deepEqual(saved, compile(edited));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    files.writeFileSync(output, saved);
    const ast = parse(files.readFileSync(output));
    assert.deepEqual(compile(ast), saved);
    assert.deepEqual(graph(ast, sidecars, Title), before);
    assert.deepEqual(await paint(output, ast, bonds, 'saved'), original);
    assert.deepEqual(requests, []);
    assert.deepEqual(sample(folder + manifest.filename), bytes);
    for (const [name, data] of sidecars) assert.deepEqual(files.readFileSync(join(out, name)), data);
    save('storage', { source: sha(source), saved: sha(saved), requests, sidecars: manifest.sidecars, objects: before, pages: original });
  } finally { doc.close() }
});
