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
import { records, taggedBooklet, uri } from './support/booklet-tags.mjs';
import { canvas } from './support/raster.mjs';
import { compile, out, parse, sample, save, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const folder = 'arlington-v002-prepress/';
const manifest = JSON.parse(sample(folder + 'manifest.json'));

async function inspectTags({ logicalStructure, attachments, documentParts }, driver, id, key) {
  const { namespaces, pronunciationLexicons, elements } = logicalStructure;
  const namespace = namespaces.find(entry => entry.name === uri);
  assert.deepEqual(namespace.schema, { filename: records[0].filename, ref: manifest.schema });
  assert.deepEqual(pronunciationLexicons, [{ filename: records[1].filename, ref: manifest.lexicon }]);
  for (const { filename, contents } of records) {
    const file = attachments.find(item => item.filename === filename);
    assert.ok(file.associations.some(row => row.ownerType === 'StructTreeRoot' && row.ownerRef === manifest.structure));
    assert.deepEqual(Buffer.from((await driver.asset(id, file.resourceId)).bytes), Buffer.from(contents));
  }
  const heading = elements.find(item => item.type === 'BookletHeading');
  assert.equal(heading.effectiveRole.role, 'H1');
  assert.equal(heading.effectiveLanguage, 'en');
  const node = documentParts.nodes.find(item => item.ref === manifest.jobRef);
  const { CIP4_Metadata, CIP4_Production, CIP4_IntentSummary } = node.metadata.CIP4_Root;
  const { CIP4_Address, CIP4_Company } = CIP4_Metadata.CIP4_Author;
  assert.equal(CIP4_Address.CIP4_PostBox, '214');
  assert.equal(CIP4_Company.CIP4_DescriptiveName, 'Booklet prepress department');
  assert.deepEqual(CIP4_Production.CIP4_Resource, [{ [key]: 'matte back for booklet covers' }]);
  const cover = CIP4_IntentSummary.CIP4_MediaIntent[0];
  assert.deepEqual([cover.CIP4_BackCoating, cover.CIP4_ISOPaperSubstrate, cover.CIP4_LABColorValue],
    ['Matte', 'PS1', [96, .5, -2.5]]);
  return heading;
}

async function redactions(driver, id) {
  const results = [];
  for (const [i, ref] of manifest.redactions.entries()) {
    const proposal = await driver.project(id, { view: 'redaction-preview', page: i + 1, annotationId: 'annot:' + ref });
    assert.notEqual(proposal.preview, proposal.before);
    assert.equal(proposal.appearance, i === 0 ? 'overlay' : 'fill');
    const png = Buffer.from(proposal.preview, 'base64');
    files.writeFileSync(join(out, id + '-proposal-' + (i + 1) + '.png'), png);
    const bitmap = await canvas.loadImage(png);
    const context = canvas.createCanvas(bitmap.width, bitmap.height).getContext('2d');
    context.drawImage(bitmap, 0, 0);
    const sx = bitmap.width / 420, sy = bitmap.height / 595;
    const count = (x, w, accept) => {
      const { data } = context.getImageData(Math.ceil(x * sx), Math.ceil((595 - 65 - 17) * sy), Math.floor(w * sx), Math.floor(17 * sy));
      let total = 0;
      for (let j = 0; j < data.length; j += 4) if (accept(data[j], data[j + 1], data[j + 2])) total++;
      return total;
    };
    const white = (r, g, b) => Math.min(r, g, b) > 220;
    const purple = count(46, 130, (r, g, b) => r > 70 && r < 110 && g < 50 && b > 100 && b < 140);
    const left = count(48, 56, white), right = count(112, 65, white);
    if (i === 0) assert.ok(purple > 1000);
    else assert.ok(left < 10 && right > 150);
    results.push({ purple, left, right, sha: sha(png) });
  }
  return results;
}

async function inspect(driver, id, bytes, key) {
  const path = join(out, id + '.pdf');
  files.writeFileSync(path, bytes, { flag: 'wx' });
  processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
  const input = files.readFileSync(path), ast = parse(input);
  assert.deepEqual(compile(ast), bytes);
  assert.equal(ast.source.effectiveVersion, '2.0');
  assert.equal(ast.pages.length, 4);
  await driver.open({ id, name: manifest.file, path, bytes: input, history: [], cursor: 0, cleanCursor: 0 });
  const { id: heading, alternateDescription } = await inspectTags(await driver.project(id, { page: 1 }), driver, id, key);
  const images = [];
  for (let page = 1; page <= 4; page++) {
    const native = Buffer.from((await driver.render(id, page, AbortSignal.timeout(15000))).bytes);
    const reference = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
      ['-r', '66', '-f', String(page), '-l', String(page), '-singlefile', '-png', path], { timeout: 15000 });
    assert.ok(native.length > 4000 && reference.length > 3500);
    files.writeFileSync(join(out, id + '-native-' + page + '.png'), native);
    files.writeFileSync(join(out, id + '-poppler-' + page + '.png'), reference);
    images.push({ page, native: sha(native), reference: sha(reference) });
  }
  return { heading, alternateDescription, images, proposals: await redactions(driver, id) };
}

test('Editing the custom H1 alternative retains the pronunciation lexicon, paper stock, and two redaction previews', async t => {
  const input = sample(folder + manifest.file), built = taggedBooklet(manifest);
  assert.equal(sha(input), manifest.sha256);
  const [original, generated] = [input, built].map(data => parse(data).model);
  assert.equal(original.objects.size, generated.objects.size);
  for (const [key, { value }] of original.objects) {
    const current = generated.objects.get(key).value;
    if (key === manifest.jobRef.replace(':', ' ')) {
      const expected = structuredClone(value);
      const data = expected.entries.DPM.entries.CIP4_Root.entries.CIP4_Production.entries.CIP4_Resource[0].entries;
      data.Mokrew_CoverFinish = data.EchoInk_CoverFinish;
      delete data.EchoInk_CoverFinish;
      assert.deepEqual(current, expected);
    } else assert.deepEqual(current, value);
  }
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const alternateDescription = 'The front cover for the harbour walking booklet';
  const observations = [];
  for (const [id, bytes, property] of [['archive', input, 'EchoInk_CoverFinish'], ['generated', built, 'Mokrew_CoverFinish']]) {
    const before = await inspect(driver, id, bytes, property);
    assert.notEqual(before.alternateDescription, alternateDescription);
    const prior = (await driver.project(id, { page: 1 })).attachments.map(item => item.resourceId);
    assert.equal(driver.apply(id, { operation: 'setStructureElement', elementId: before.heading, alternateDescription }).changed, true);
    assert.equal(driver.undo(id), true);
    assert.equal(driver.redo(id), true);
    const saved = Buffer.from(await driver.serialize(id, false));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    const after = await inspect(driver, id + '-saved', saved, property);
    for (const ref of prior) await assert.rejects(driver.asset(id + '-saved', ref), /已过期或来自其他文档/u);
    assert.deepEqual(after, { ...before, alternateDescription });
    save(id, { source: sha(bytes), saved: sha(saved), property, ...after });
    observations.push(after);
  }
  assert.deepEqual(observations[0], observations[1]);
  assert.deepEqual(sample(folder + manifest.file), input);
});
