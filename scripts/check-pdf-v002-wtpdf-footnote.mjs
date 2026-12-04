import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [fixtureDirectory, proofDirectory] = process.argv.slice(2);
assert.ok(fixtureDirectory && proofDirectory, 'Provide the fixture and proof directories');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packageDirectory = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist');
const load = file => import(pathToFileURL(join(packageDirectory, file)).href);
const { create } = await load('format.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const { effectivePdfVersion } = await load('engine/pdfRuntime/document/pdfDocumentHeader.js');
const verapdf = process.env.MOKREW_VERAPDF ?? 'verapdf';
const poppler = process.env.MOKREW_PDFTOPPM ?? 'pdftoppm';
const filename = 'pdf20-wtpdf-reuse-harbour-gate-footnote.pdf';
const source = join(resolve(fixtureDirectory), filename);
const proof = resolve(proofDirectory);
const reopened = join(proof, filename.replace('.pdf', '-native-reopened.pdf'));
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const alternateDescription = 'Opening time on Sundays is 08:00.';
const driver = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) },
  { existsSync, readFileSync }, { spawn });
const signal = new AbortController().signal;

function checkStructure(bytes) {
  const model = parsePdfDocumentModel(bytes);
  assert.equal(effectivePdfVersion(model), '2.0');
  const get = value => model.resolve(value).entries;
  const structure = get(model.catalog.entries.StructTreeRoot);
  const document = get(structure.K);
  assert.equal(document.S.value, 'Document');
  assert.deepEqual(structure.Namespaces, [document.NS]);
  assert.equal(get(document.NS).NS, 'http://iso.org/pdf2/ssn');
  const [title, paragraph, note] = document.K;
  const footnote = get(note);
  assert.equal(footnote.S.value, 'FENote');
  assert.deepEqual(footnote.NS, document.NS);
  const attr = get(footnote.A);
  assert.deepEqual(attr.O, { kind: 'name', value: 'FENote' });
  assert.deepEqual(attr.NoteType, { kind: 'name', value: 'Footnote' });
  const [label, body] = footnote.K;
  assert.equal(get(label).S.value, 'Lbl');
  const [bodyMcid, citation] = get(paragraph).K;
  assert.equal(bodyMcid, 1);
  assert.deepEqual(get(citation).Ref, [note]);
  assert.deepEqual(footnote.Ref, [citation]);
  assert.deepEqual(get(structure.ParentTree).Nums, [0, [title, paragraph, citation, label, body]]);
  const font = get(get(get(model.getPages()[0].dict.entries.Resources).Font).F1);
  assert.equal(font.Subtype.value, 'TrueType');
  assert.ok(model.resolve(get(font.FontDescriptor).FontFile2).data.length > 1000);
  assert.ok(model.resolve(font.ToUnicode).data.length > 100);
}

function validateProfile(id, path) {
  const xml = execFileSync(verapdf, ['--format', 'xml', '--flavour', 'wt1r', '--success', path],
    { encoding: 'utf8', maxBuffer: 4 * 1024 * 1024 });
  assert.match(xml, /<validationReport\b[^>]*profileName="WTPDF 1\.0 Reuse validation profile"[^>]*isCompliant="true"/u);
  for (const testNumber of [2, 3, 4]) {
    const rule = new RegExp(`<rule[^>]*clause="8\\.2\\.5\\.14"[^>]*testNumber="${testNumber}"[^>]*`
      + 'status="passed"[^>]*passedChecks="1"[^>]*failedChecks="0"', 'u');
    assert.match(xml, rule);
  }
  const report = join(proof, id + '-verapdf.xml');
  writeFileSync(report, xml);
  return report;
}

async function inspect(id, path, bytes) {
  checkStructure(bytes);
  await driver.open({ id, name: filename, bytes, history: [], cursor: 0, cleanCursor: 0 });
  const projection = await driver.project(id, { page: 1 });
  assert.equal(projection.pageCount, 1);
  assert.ok(projection.profileDeclarations.some(item => item.family === 'WTPDF' && item.label === 'WTPDF 1.0 reuse'));
  const note = projection.logicalStructure.elements.find(item => item.effectiveRole.role === 'FENote');
  assert.equal(note.noteType, 'Footnote');
  assert.equal(note.attributes.find(item => item.owner === 'FENote').values.NoteType, 'Footnote');
  const text = projection.pages[0].textItems.map(item => item.text).join(' ');
  assert.match(text, /pedestrian gate opens at 07:00/u);
  assert.match(text, /On Sundays, the gate opens at 08:00/u);
  const echo = Buffer.from((await driver.render(id, 1, signal)).bytes);
  const independent = execFileSync(poppler, ['-r', '96', '-f', '1', '-l', '1', '-singlefile', '-png', path]);
  assert.ok(echo.length > 7000 && independent.length > 7000);
  writeFileSync(join(proof, id + '-echo.png'), echo);
  writeFileSync(join(proof, id + '-poppler.png'), independent);
  return { note, render: { echo: hash(echo), poppler: hash(independent) }, validation: validateProfile(id, path) };
}

mkdirSync(proof, { recursive: true });
const original = readFileSync(source);
try {
  const before = await inspect('source', source, original);
  driver.apply('source', { kind: 'pdf.setStructureElement', elementId: before.note.id, alternateDescription });
  const saved = Buffer.from(await driver.serialize('source', false));
  assert.deepEqual(saved.subarray(0, original.length), original);
  assert.ok(saved.length > original.length);
  writeFileSync(reopened, saved);
  const after = await inspect('reopened', reopened, saved);
  assert.equal(after.note.alternateDescription, alternateDescription);
  assert.deepEqual(before.note.attributes, after.note.attributes);
  assert.deepEqual(before.render, after.render);
  const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
  writeFileSync(join(proof, 'roundtrip.json'), JSON.stringify({
    summary: { treeLock, files: 1, verified: 1, unverified: 0 },
    results: [{ source, reopened, sourceSha256: hash(original), reopenedSha256: hash(saved), version: '2.0',
      pages: 1, status: 'verified', edit: 'pdf.setStructureElement', renders: after.render,
      profile: 'WTPDF 1.0 reuse', owner: 'FENote', noteType: after.note.noteType,
      validator: 'veraPDF', rule: '8.2.5.14', tests: [2, 3, 4],
      sourceValidation: before.validation, reopenedValidation: after.validation }],
  }, null, 2) + '\n');
  console.log('Verified the WTPDF FENote attribute and reciprocal references before and after native save.');
} finally {
  await driver.release();
}
