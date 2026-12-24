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
import * as processes from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { dispatch, inspection, keywords, labels, packet, portfolio } from './support/extension-records.mjs';
import { canvas } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { collectPdfNameTree } = await engine('document/pdfDocumentStructureHelpers');
const { readPdfAstContentStream } = await engine('document/pdfDocumentAst');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const qpdf = packageFile('sand.process/qpdf/bin/qpdf');
const prefix = 'arlington-v002-';
const info = model => model.resolve(model.trailer.entries.Info).entries;

async function check(driver, id, path, dpi, verify) {
  processes.execFileSync(qpdf, ['--check', path], { timeout: 15000 });
  const bytes = files.readFileSync(path), ast = parse(bytes), { model } = ast;
  assert.deepEqual(compile(ast), bytes);
  assert.equal(ast.source.effectiveVersion, '1.7');
  const { ADBE } = model.resolve(model.catalog.entries.Extensions).entries;
  assert.equal(ADBE.entries.ExtensionLevel, 3);
  await driver.open({ id, name: id + '.pdf', path, bytes, history: [], cursor: 0, cleanCursor: 0 });
  const projection = await driver.project(id, { page: 1 });
  const state = verify(ast, projection, path);
  const images = [];
  for (let page = 1; page <= ast.pages.length; page++) {
    const native = Buffer.from((await driver.render(id, page, AbortSignal.timeout(20000))).bytes);
    const reference = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', [
      '-r', String(dpi), '-f', String(page), '-l', String(page), '-singlefile', '-png', path,
    ], { timeout: 15000 });
    assert.ok(native.length > 3000 && reference.length > 3000);
    images.push({ native: sha(native), reference: sha(reference) });
    files.writeFileSync(join(out, id + '-' + page + '-native.png'), native);
    files.writeFileSync(join(out, id + '-' + page + '-poppler.png'), reference);
  }
  return { state, images, title: projection.documentInfo.Title, sha: sha(bytes) };
}

async function roundtrip(id, path, dpi, verify, command) {
  const driver = create({ context: async () => canvas }, files, processes);
  try {
    const source = files.readFileSync(path);
    const before = await check(driver, id, path, dpi, verify);
    const edit = command(before.state);
    assert.equal(driver.apply(id, edit).changed, true);
    assert.equal(driver.undo(id), true);
    assert.equal(driver.redo(id), true);
    const bytes = Buffer.from(await driver.serialize(id, false));
    assert.deepEqual(bytes.subarray(0, source.length), source);
    const output = join(out, id + '-saved.pdf');
    files.writeFileSync(output, bytes);
    const after = await check(driver, id + '-saved', output, dpi, verify);
    assert.deepEqual(after.images, before.images);
    assert.notEqual(after.sha, before.sha);
    assert.equal(after.title, edit.values?.Title ?? before.title);
    assert.deepEqual(files.readFileSync(path), source);
    if (edit.operation === 'setMetadata') assert.deepEqual(after.state, before.state);
    save(id, { edit, before, after });
    return { before, after };
  } finally { await driver.release() }
}

test('Bates numbers stay in the page artifact property list as a single string and an array', async () => {
  const file = prefix + 'bates/pdf17-ext3-dispatch-bates-artifacts.pdf';
  assert.deepEqual(dispatch(), sample(file));
  const Title = 'Reviewed dispatch records';
  const { after } = await roundtrip('bates', join(fixtures, file), 72, (ast, preview, path) => {
    assert.equal(ast.pages.length, 2);
    assert.equal(ast.model.objects.get('13 0').value.entries.Title, preview.documentInfo.Title);
    return ast.pages.map((page, i) => {
      const pointer = page.dict.entries.Contents;
      const { nodes } = readPdfAstContentStream(ast, pointer);
      const artifacts = nodes.filter(node => node.operator === 'BDC' && node.operands[0].value === 'Artifact');
      assert.equal(artifacts.length, 1);
      const { Type, Subtype, Contents, ...rest } = artifacts[0].operands[1].entries;
      assert.deepEqual([Type, Subtype], [{ kind: 'name', value: 'Pagination' }, { kind: 'name', value: 'BatesN' }]);
      assert.deepEqual(Contents, i ? labels[i] : labels[i][0]);
      assert.deepEqual(rest, {});
      assert.equal(ast.model.objects.get((10 + i) + ' 0').value.entries.A, undefined);
      const extracted = processes.execFileSync(qpdf, ['--show-object=' + pointer.objectNumber, '--filtered-stream-data', path],
        { timeout: 10000, encoding: 'utf8' });
      for (const text of labels[i]) assert.ok(extracted.includes(text));
      return { page: i + 1, Contents };
    });
  }, () => ({ operation: 'setMetadata', values: { Title } }));
  assert.equal(after.title, Title);
});

test('Page template, XFA dataset and two layout attribute revisions survive a structure edit', async () => {
  const dir = prefix + 'legacy-tags/', manifest = JSON.parse(sample(dir + 'manifest.json'));
  const file = dir + manifest.filename;
  const source = sample(file), corrected = inspection();
  assert.equal(sha(source), manifest.sha256);
  assert.equal(sha(packet), manifest.xfaSha256);
  const [original, generated] = [source, corrected.bytes].map(bytes => parse(bytes).model);
  for (const [key, { value }] of original.objects) {
    if (key === '15 0') continue;
    assert.deepEqual(generated.objects.get(key).value, value);
  }
  assert.deepEqual(info(generated), { ...info(original), Keywords: corrected.Keywords });
  const control = join(out, 'template-control.pdf');
  files.writeFileSync(control, corrected.bytes);
  const alternateDescription = 'Reference copy for gate 12';
  const frames = [];
  for (const [id, path, expected] of [['template-original', join(fixtures, file), null], ['template-valid', control, corrected.Keywords]]) {
    const { before, after } = await roundtrip(id, path, 76, ({ model }, view) => {
      const names = model.resolve(model.catalog.entries.Names).entries;
      const [name, pointer] = model.resolve(names.Templates).entries.Names;
      assert.equal(name, 'InspectionSlip');
      const template = model.resolve(pointer).entries;
      assert.equal(template.Type.value, 'Template');
      assert.deepEqual(model.getPages()[0].dict.entries.Contents[0], template.Contents);
      const [dataset, data] = model.resolve(names.XFAResources).entries.Names;
      assert.equal(dataset, 'datasets');
      assert.equal(decode(model.objects, model.resolve(data)).toString(), packet);
      assert.equal(view.pageCount, 1);
      assert.deepEqual(view.documentInfo['AAPL:Keywords'], keywords);
      assert.equal(view.documentInfo.Keywords, expected);
      if (expected === null) {
        const ref = info(model).Keywords;
        assert.equal(ref.objectNumber, 8);
        assert.equal(model.resolve(ref).entries.Type.value, 'Font');
      } else assert.equal(info(model).Keywords, expected);
      assert.deepEqual(view.catalogResources.templateInstantiations, [{ pageNumber: 1, template: name }]);
      assert.deepEqual(view.catalogResources.legacyXfaResources.map(item => item.name), [dataset]);
      assert.equal(view.logicalStructure.suspects, true);
      const item = view.logicalStructure.elements.find(element => element.type === 'P');
      assert.equal(item.revision, 1);
      const layout = item.attributes.map(value => [value.revision, value.values.SpaceAfter]);
      assert.deepEqual(layout, [[0, 4], [1, 7]]);
      return { id: item.id, layout, alternateDescription: item.alternateDescription, Keywords: expected };
    }, state => ({ operation: 'setStructureElement', elementId: state.id, alternateDescription }));
    assert.notEqual(before.state.alternateDescription, alternateDescription);
    assert.deepEqual(after.state, { ...before.state, alternateDescription });
    frames.push(after.images);
  }
  assert.deepEqual(frames[0], frames[1]);
  save('keyword-origin', { donor: corrected.donor ?? null, archive: manifest.sha256, control: sha(corrected.bytes),
    invalidReference: '8 0 R', objectType: 'Font', controlText: corrected.Keywords, array: keywords });
});

test('A portfolio reconstructed from the archived predecessor preserves the navigator, localized labels and assets', async () => {
  const dir = prefix + 'historical-portfolio/', manifest = JSON.parse(sample(dir + 'manifest.json'));
  const file = dir + manifest.filename, bytes = sample(file);
  assert.equal(sha(bytes), manifest.sha256);
  // The archived writer used literal strings for both identifiers. The
  // current writer preserves the file ID and hashes the new revision up to
  // the xref table. Check every other byte against the original archive.
  const { model } = parse(bytes);
  const permanent = Buffer.from(model.trailer.entries.ID[0], 'latin1').toString('hex');
  const xref = model.xref.revisions[0].startOffset;
  const revision = sha(bytes.subarray(0, xref)).slice(0, 32);
  const start = bytes.lastIndexOf('/ID [');
  const end = bytes.indexOf('] >>', start);
  assert.ok(start > xref && end > start);
  assert.deepEqual(portfolio(bytes, manifest), Buffer.concat([
    bytes.subarray(0, start), Buffer.from('/ID [<' + permanent + '> <' + revision + '>'), bytes.subarray(end),
  ]));
  const Title = 'Acrobat 9 portfolio archive review';
  const { after } = await roundtrip('portfolio', join(fixtures, file), 76, ({ model }, preview) => {
    assert.equal(preview.catalogResources.collection.view, 'C');
    const nav = preview.catalogResources.collection.legacyNavigator;
    assert.deepEqual([nav.name, nav.description, nav.category, nav.id, nav.version, nav.apiVersion,
      nav.loadType, nav.locale, nav.movie, nav.icon, nav.movieEmbedded], [
      'AcrobatUsers.com v1', 'AUC Portfolio Design', 'AcrobatUsers.com', 'AUC_01:CODIFYDESIGNSTUDIO:GeraciTestApp.swf',
      '0.5', '0.1', 'Module', 'en_US', 'GeraciTestApp.swf', 'Icon.png', true,
    ]);
    assert.equal(nav.initialFields.length, 4);
    assert.deepEqual(nav.localizedStrings, [{ name: 'portfolioTitle', value: 'AcrobatUsers portfolio' }]);
    assert.deepEqual(nav.collectionResources.map(item => item.name), ['Icon.png']);
    const collection = model.resolve(model.catalog.entries.Collection).entries;
    const resources = model.resolve(collection.Navigator).entries.Resources;
    const assets = collectPdfNameTree(model, resources).entries.map(({ name, value }) => {
      const data = decode(model.objects, model.resolve(value));
      if (name === nav.movie) assert.match(data.toString('ascii', 0, 3), /^[CFZ]WS$/u);
      if (name === nav.icon) assert.equal(data.subarray(0, 8).toString('hex'), '89504e470d0a1a0a');
      return { name, sha: sha(data) };
    });
    for (const name of [nav.movie, nav.icon]) assert.ok(assets.some(item => item.name === name));
    assert.ok(preview.attachments.length > 0);
    return { nav, assets, files: preview.attachments.map(item => item.filename) };
  }, () => ({ operation: 'setMetadata', values: { Title } }));
  assert.equal(after.title, Title);
});
