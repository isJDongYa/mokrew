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
import { join, resolve } from 'node:path';
import test from 'node:test';
import { pathToFileURL } from 'node:url';
import { deflateSync, inflateSync } from 'node:zlib';
import { installed, packageFile } from '../document-check.mjs';
import { compareEdit } from './support/compare-render.mjs';
import { engine, fixtures, out, sample, save, sha } from './support/runtime.mjs';

const { effectivePdfVersion } = await installed('document/dist/pdf/document/pdfVersion.js');
const { extractPdfMetadata, extractPdfObjectMetadata } = await engine('document/pdfMetadataStructure');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { decodePdfStreamData } = await engine('filters/pdfFilters');

const title = 'Harbor spectrum inventory';
const description = 'Readings from the synthetic survey.';
const revised = title + ', second pass';
const program = '{ dup 1 exch sub exch 1 exch sub 1 }';
const packet = [
  '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>',
  '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">',
  '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">',
  '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">' + title + '</rdf:li></rdf:Alt></dc:title>',
  '<dc:description><rdf:Alt><rdf:li xml:lang="x-default">' + description + '</rdf:li></rdf:Alt></dc:description>',
  '</rdf:Description></rdf:RDF></x:xmpmeta>',
  '<?xpacket end="w"?>',
].join('\n');

function buildPacket(version, embedded) {
  const objects = [];
  function add(value) {
    const pointer = ref(objects.length + 1);
    objects.push({ ref: pointer, value });
    return pointer;
  }
  function stored(body, fields, filename) {
    const clear = Buffer.from(body), compressed = deflateSync(clear);
    const filter = n('FlateDecode'), params = d({ Predictor: 1 });
    if (!embedded) return add(pdfStream(compressed, {
      ...fields, Filter: filter, DecodeParms: params, DL: clear.length,
    }));
    const payload = add(pdfStream(compressed, {
      Type: n('EmbeddedFile'), Subtype: n('application/octet-stream'), Params: d({ Size: compressed.length }),
    }));
    const file = add(d({ Type: n('Filespec'), F: filename, UF: filename, EF: d({ F: payload, UF: payload }) }));
    return add(pdfStream(Buffer.from('Unused inline bytes'), {
      ...fields, F: file, FFilter: filter, FDecodeParms: params, DL: clear.length,
    }));
  }
  const catalog = d({ Type: n('Catalog'), Pages: ref(2) });
  const root = add(catalog);
  add(d({ Type: n('Pages'), Count: 1, Kids: [ref(3)] }));
  const page = d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 306, 166] });
  add(page);
  const metadata = stored(packet, { Type: n('Metadata'), Subtype: n('XML') }, 'survey-packet.xmp.deflate');
  const tint = stored(program, { FunctionType: 4, Domain: [0, 1], Range: [0, 1, 0, 1, 0, 1] }, 'screen-calc.deflate');
  const font = add(d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica') }));
  page.entries.Contents = add(pdfStream(Buffer.from(
    '1 g 0 0 306 166 re f /SurveyBlue cs .25 scn 18 57 74 54 re f .6 scn 116 57 74 54 re f ' +
    '1 scn 214 57 74 54 re f 0 g BT /F1 14 Tf 18 137 Td (Synthetic harbor spectrum survey) Tj ET')));
  page.entries.Metadata = catalog.entries.Metadata = metadata;
  page.entries.Resources = d({
    ColorSpace: d({ SurveyBlue: [n('Separation'), n('SurveyBlue'), n('DeviceRGB'), tint] }), Font: d({ F1: font }),
  });
  return createPdfFile(objects, root, add(d({ Title: 'Synthetic harbor survey' })), version);
}

function inspectStream(model, pointer, embedded, expected) {
  const stream = model.resolve(pointer);
  const fields = stream.dict.entries;
  const prefix = embedded ? 'F' : '';
  assert.equal(fields[prefix + 'Filter'].value, 'FlateDecode');
  assert.equal(fields[prefix + 'DecodeParms'].entries.Predictor, 1);
  let bytes = stream.data;
  if (embedded) {
    assert.equal(bytes.toString(), 'Unused inline bytes');
    const files = model.resolve(model.resolve(fields.F).entries.EF).entries;
    assert.deepEqual(files.F, files.UF);
    const payload = model.resolve(files.UF);
    bytes = payload.data;
    assert.equal(payload.dict.entries.Params.entries.Size, bytes.length);
  }
  const clear = inflateSync(bytes);
  assert.equal(clear.length, fields.DL);
  assert.deepEqual(clear, Buffer.from(expected));
}

const checkFile = path => execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path]);
const pixel = (surface, x, y) => [...surface.getContext('2d').getImageData(x, y, 1, 1).data];
const inline = 'arlington-xmp-storage/pdf15-inline-xmp-and-calculator.pdf';

for (const [version, file] of [
  ['1.5', inline],
  ['2.0', 'arlington-xmp-storage/pdf20-embedded-xmp-and-calculator.pdf'],
]) test('PDF ' + version + ' preserves the shared page packet and type 4 tint when replacing catalog XMP', async () => {
  const embedded = file !== inline, label = 'xmp-' + version;
  const generated = Buffer.from(buildPacket(version, embedded));
  writeFileSync(join(out, label + '.pdf'), generated);
  assert.deepEqual(generated, sample(file));
  checkFile(join(fixtures, file));
  // The reference renderer evaluates the same tint inline. The native path reads the actual /F storage.
  const { before, after, output } = await compareEdit(file, label, () => ({
    operation: 'setCatalogMetadata', xmp: { title: revised },
  }), () => join(fixtures, inline));
  checkFile(output);
  const original = before.model.catalog.entries.Metadata;
  const tint = model => model.resolve(model.getPages()[0].resources.entries.ColorSpace).entries.SurveyBlue[3];
  for (const frame of [before, after]) {
    const { model, native, reference } = frame;
    assert.equal(effectivePdfVersion(model), version);
    const pagePacket = model.getPages()[0].dict.entries.Metadata;
    assert.deepEqual(pagePacket, original);
    assert.deepEqual(tint(model), tint(before.model));
    inspectStream(model, pagePacket, embedded, packet);
    inspectStream(model, tint(model), embedded, program);
    const document = extractPdfMetadata(model).metadata;
    assert.equal(document.title, frame === after ? revised : title);
    assert.equal(document.description, description);
    assert.equal(extractPdfObjectMetadata(model).find(row => row.pageNumber === 1).title, title);
    [55, 153, 251].forEach((x, i) => {
      const expected = pixel(reference, x, 82), [r, g, b] = expected;
      assert.ok(Math.abs(r - [191, 102, 0][i]) <= 2 && Math.abs(r - g) <= 2 && b >= 253);
      pixel(native, x, 82).forEach((v, j) => assert.ok(Math.abs(v - expected[j]) <= 4));
    });
  }
  const replacement = after.model.catalog.entries.Metadata;
  assert.notDeepEqual(replacement, original);
  assert.deepEqual(Object.keys(after.model.resolve(replacement).dict.entries).sort(), ['Length', 'Subtype', 'Type']);
  assert.deepEqual(after.rendered, before.rendered);
});

function schemaValidator(directory, hashes) {
  const schemas = [
    ['CxF3_Core.xsd', hashes.coreSha256, 'CxF3-core'],
    ['ISO17972-4_CxFX-4_schema.xsd', hashes.spotSha256, 'CxF3-SpotInkCharacterisation'],
  ];
  const imports = schemas.map(([name, digest, namespace]) => {
    const source = resolve(directory, name);
    assert.equal(sha(readFileSync(source)), digest);
    const location = pathToFileURL(source).href.replaceAll('&', '&amp;');
    return '<xs:import namespace="http://colorexchangeformat.com/' + namespace + '" schemaLocation="' + location + '"/>';
  });
  const schema = join(out, 'combined-cxf-schema.xsd');
  writeFileSync(schema, ['<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema">', ...imports, '</xs:schema>'].join('\n'));
  return path => execFileSync('xmllint', ['--nonet', '--noout', '--schema', schema, path]);
}

test('PDF 2.0 preserves two CxF/X-4b spot inks and their displayed swatches', async () => {
  const directory = 'arlington-spectral-data/';
  const manifest = JSON.parse(sample(directory + 'manifest.json'));
  const { shots, schema } = manifest;
  assert.equal(shots.length, 2);
  const schemaRoot = process.env.MOKREW_PDF_CXF_SCHEMA_DIR;
  const validate = schemaRoot && schemaValidator(schemaRoot, schema);
  for (const { code, cxfSha256, samples } of shots) {
    const file = directory + code + '.cxf';
    const xml = sample(file);
    assert.equal(sha(xml), cxfSha256);
    assert.equal(samples.length, 36);
    assert.ok(xml.includes('SpotInkName="' + code + '"'));
    assert.ok(xml.includes('TintLevel="100"'));
    assert.ok(xml.includes('>' + samples.join(' ') + '</ReflectanceSpectrum>'));
    if (validate) validate(join(fixtures, file));
  }

  const file = directory + manifest.filename;
  assert.equal(sha(sample(file)), manifest.sha256);
  checkFile(join(fixtures, file));
  const Title = 'Reviewed spot ink swatches';
  const { before, after, output } = await compareEdit(file, 'swatches', () => ({ operation: 'setMetadata', values: { Title } }));
  checkFile(output);
  assert.equal(after.model.resolve(after.model.trailer.entries.Info).entries.Title, Title);
  for (const { model, native, reference } of [before, after]) {
    assert.equal(model.header.version, manifest.version);
    const intent = model.resolve(model.resolve(model.catalog.entries.OutputIntents)[0]).entries;
    const data = model.resolve(intent.SpectralData).entries;
    assert.deepEqual(Object.keys(data), shots.map(shot => shot.code));
    const spaces = model.getPages()[0].resources.entries.ColorSpace.entries;
    shots.forEach(({ code, cxfSha256, displayRgb }, i) => {
      assert.equal(data[code].kind, 'ref');
      const stream = model.resolve(data[code]);
      assert.equal(sha(decodePdfStreamData(stream.data, stream.dict)), cxfSha256);
      assert.equal(spaces[code][0].value, 'Separation');
      assert.equal(spaces[code][1].value, code);
      const expected = Buffer.from(displayRgb.slice(1), 'hex');
      assert.equal(expected.length, 3);
      for (const surface of [native, reference]) {
        const rgb = pixel(surface, 45 + 190 * i, 110);
        expected.forEach((value, j) => assert.ok(Math.abs(value - rgb[j]) <= 6, code + ' ' + rgb));
      }
    });
  }
  assert.deepEqual(after.rendered, before.rendered);
  save('cxf-validation', { checkedOfficialSchemas: Boolean(validate), schema, inks: shots.map(shot => shot.code) });
});
