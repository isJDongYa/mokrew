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
import { createHash } from 'node:crypto';
import { readFileSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { packageFile } from '../document-check.mjs';
import { comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { environmentBonds } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { pdfDocumentPartIndex } = await engine('document/pdfDocumentPartStructure');
const { extractPdfAttachments } = await engine('document/pdfAttachmentStructure');
const { createPdfPreviewDocumentSourceFromAst: preview } = await engine('pdfEngine');

function parts(ast) {
  const tree = pdfDocumentPartIndex(ast.model).snapshot;
  assert.equal(ast.source.effectiveVersion, '2.0');
  assert.deepEqual(tree.issues, []);
  assert.equal(tree.recordLevel, 1);
  assert.equal(tree.pageLinks.length, ast.pages.length);
  assert.ok(tree.pageLinks.every(link => link.verified));
  assert.deepEqual(tree.nodes[0].pageCoverage, { first: 1, last: ast.pages.length, count: ast.pages.length, contiguous: true });
  assert.equal(tree.nodes[1].depth, tree.recordLevel);
  return tree;
}

async function roundTrip(file, digest, edit, inspectPage, checkSyntax = false) {
  const input = sample(file), path = join(fixtures, file);
  assert.equal(sha(input), digest);
  const label = file.split('/').at(-1).slice(0, -4), target = join(out, label + '-saved.pdf');
  const doc = open(path, input, { environmentBonds });
  const before = doc.ast();
  try {
    edit(doc, before);
    const saved = Buffer.from(doc.serialize());
    assert.deepEqual(saved, compile(doc.ast()));
    assert.deepEqual(saved.subarray(0, input.length), input);
    writeFileSync(target, saved);
  } finally { doc.close() }
  const saved = readFileSync(target), after = parse(saved);
  assert.deepEqual(compile(after), saved);
  assert.equal(after.pages.length, before.pages.length);
  const stages = [[path, before, 'source'], [target, after, 'saved']];
  for (const [name, ast] of stages) {
    if (checkSyntax) execFileSync(process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf'), ['--check', name]);
    const snapshot = await preview(name, ast, { environmentBonds }).createPreviewSnapshot(id => id, { pageOffset: 0, pageLimit: 1 });
    assert.deepEqual(snapshot.documentParts, parts(ast));
  }
  const pages = [];
  for (let number = 1; number <= before.pages.length; number++) {
    const frames = [];
    for (const [name, ast, phase] of stages) {
      const stem = label + '-' + phase + '-' + number;
      const frame = await comparePage(name, ast, stem, undefined, number);
      const sizes = ['native', 'poppler'].map(kind => statSync(join(out, stem + '-' + kind + '.png')).size);
      frames.push({ ...frame, sizes, name });
    }
    inspectPage(number, ...frames);
    pages.push({ number, before: frames[0].rendered, after: frames[1].rendered });
  }
  assert.deepEqual(sample(file), input);
  save(label, { file, source: digest, saved: sha(saved), pages, links: parts(after).pageLinks });
  return { before, after, target, saved };
}

function checkJob(ast, book) {
  assert.equal(ast.source.effectiveVersion, book.version);
  assert.equal(ast.pages.length, book.pageTitles.length);
  const { model } = ast, { nodes } = parts(ast);
  const entries = ref => model.resolve(ref).entries;
  const metadata = part => entries(entries(part.DPM).CIP4_Root);
  const job = entries(entries(model.catalog.entries.DPartRoot).DPartRootNode);
  const info = metadata(job), base = entries(info.CIP4_Metadata), shared = entries(info.CIP4_IntentSummary);
  const record = entries(job.DParts[0][0]), section = metadata(record);
  assert.deepEqual(base.CIP4_Conformance, ['CIP4_IntentBase_2.0']);
  assert.equal(nodes[0].metadata.CIP4_Root.CIP4_Metadata.CIP4_Creator, base.CIP4_Creator);
  assert.equal(nodes[1].metadata.CIP4_Root.CIP4_Recipient.CIP4_ExternalID, book.recipient);
  assert.equal(entries(section.CIP4_Recipient).CIP4_ExternalID.value, book.recipient);
  assert.equal(entries(section.CIP4_Production).CIP4_CopyCount, book.copies);
  function intentOf(part) {
    const intent = entries(part.CIP4_Intent);
    for (const [key, ref] of Object.entries(intent)) {
      if (ref?.kind === 'ref') assert.ok(shared[key].some(item =>
        item.objectNumber === ref.objectNumber && item.generationNumber === ref.generationNumber), key);
    }
    return intent;
  }
  const intent = intentOf(section), [group] = record.DParts;
  assert.equal(intent.CIP4_ProductType.value, book.product);
  if (book.assembly) {
    const assembly = entries(intent.CIP4_AssemblingIntent), key = 'CIP4_' + book.assembly;
    assert.equal(assembly.Type.value, 'CIP4_AssemblingIntent');
    assert.equal(Object.keys(assembly).length, 3);
    assert.deepEqual(assembly.CIP4_Container, group[0]);
    assert.equal(entries(assembly[key][0]).Type.value, key);
    assert.deepEqual(entries(assembly[key][0]).CIP4_Child, group[1]);
    assert.match(nodes[2].metadata.CIP4_Root.CIP4_ExternalID, /-container-static$/u);
  }
  assert.equal(group.length, book.groups.length);
  book.groups.forEach(({ from, to, weight, dimensions = [420, 595] }, index) => {
    const node = nodes[index + 2], leaf = intentOf(metadata(entries(group[index])));
    assert.deepEqual([node.pageStart, node.pageEnd], [from, to]);
    assert.equal(entries(leaf.CIP4_MediaIntent).CIP4_Weight, weight);
    assert.deepEqual(entries(leaf.CIP4_LayoutIntent).CIP4_FinishedDimensions.slice(0, 2), dimensions);
  });
}

function checkInk(surface, dimensions) {
  assert.deepEqual([surface.width, surface.height], dimensions);
  const x = n => Math.floor(n * surface.width / 420), y = n => Math.floor(n * surface.height / 595);
  const context = surface.getContext('2d');
  assert.ok(context.getImageData(x(10), y(14), 1, 1).data.slice(0, 3).every(c => c < 150));
  const body = context.getImageData(x(18), y(228), x(384), y(248)).data;
  let occupied = 0;
  for (let i = 0; i < body.length; i += 4) if (Math.max(body[i], body[i + 1], body[i + 2]) < 160) occupied++;
  assert.ok(occupied > Math.max(10, x(20) * y(5)), 'missing body text');
}

for (const [folder, count] of [['arlington-authored-cip4', 3], ['arlington-authored-cip4-assembly', 4]]) {
  const { books } = JSON.parse(sample(folder + '/fixture-source.json'));
  assert.equal(books.length, count);
  for (const book of books) test('CIP4 print and assembly intents survive a title edit in ' + book.filename, async () => {
    const Title = book.title + ' - verified copy';
    const { before, after } = await roundTrip(folder + '/' + book.filename, book.sha256,
      doc => checkedEdit(doc, { operation: 'setMetadata', values: { Title } }),
      (page, a, b) => {
        const { dimensions = [420, 595] } = book.groups.find(group => page >= group.from && page <= group.to);
        for (const frame of [a, b]) {
          assert.ok(frame.page.textItems.some(item => item.text === book.pageTitles[page - 1]));
          for (const surface of [frame.native, frame.reference]) checkInk(surface, dimensions);
        }
        assert.deepEqual(b.page.renderOps, a.page.renderOps);
        assert.deepEqual(b.rendered, a.rendered);
      });
    assert.deepEqual(after.model.trailer.entries.Info, before.model.trailer.entries.Info);
    assert.equal(after.model.resolve(after.model.trailer.entries.Info).entries.Title, Title);
    for (const ast of [before, after]) checkJob(ast, book);
    assert.deepEqual(parts(after), parts(before));
  });
}

function transferPage(doc, ast) {
  const leaves = parts(ast).nodes.filter(node => node.pageStart);
  const changes = [{ id: leaves[0].id, start: 1, end: 2 }, { id: leaves[1].id, start: 3, end: 3 }];
  const move = ranges => ({ operation: 'setDocumentPartRanges', ranges });
  assert.throws(() => doc.apply(move(changes.slice(0, 1))), /cover every page once/u);
  assert.equal(doc.ast(), ast);
  checkedEdit(doc, move(changes));
}

test('moving a page keeps all CIP4 contact roles and the shared job dictionary', async () => {
  const folder = 'arlington-cip4-contact-roles/';
  const { file, people, jobRef, sha256, upstream } = JSON.parse(sample(folder + 'manifest.json'));
  assert.equal(upstream, sha(sample('arlington-authored-cip4/harbour-saddle-booklet.pdf')));
  assert.deepEqual(people, {
    CIP4_Accounting: ['Invoices for the press job', 'Casey', 'Quill', 'Harbour', 'Dr', 'Jr'],
    CIP4_Administrator: ['Production approval contact', 'Samira', 'Pearl', 'Example', 'Ms', 'Sr'],
    CIP4_Sender: ['Dispatch origin contact', 'Jordan', 'Reef', 'Sample', 'Mx', 'III'],
  });
  const { before, after } = await roundTrip(folder + file, sha256, transferPage, (number, a, b) => {
    for (const { sizes } of [a, b]) assert.ok(sizes[0] > 4000 && sizes[1] > 3500);
    assert.deepEqual(a.rendered, b.rendered);
    const proof = [a, b].map(({ name }) => execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
      ['-r', '66', '-f', String(number), '-l', String(number), '-singlefile', '-png', name]));
    assert.ok(proof[0].length > 3500);
    assert.deepEqual(proof[0], proof[1]);
  }, true);
  const fields = ['DescriptiveName', 'FirstName', 'AdditionalNames', 'FamilyName', 'NamePrefix', 'NameSuffix'];
  for (const ast of [before, after]) {
    assert.ok(ast.source.extensions.some(item => item.prefix === 'GTSm' && item.level === 1));
    const { nodes } = parts(ast);
    assert.equal(nodes[0].ref, jobRef);
    for (const [role, values] of Object.entries(people)) {
      const contact = nodes[0].metadata.CIP4_Root.CIP4_Metadata[role];
      assert.equal(contact.Type, 'CIP4_Contact');
      assert.deepEqual(contact.CIP4_Person, { Type: 'CIP4_Person',
        ...Object.fromEntries(fields.map((name, i) => ['CIP4_' + name, values[i]])) });
    }
  }
  const ranges = ast => parts(ast).nodes.slice(2).map(node => [node.pageStart, node.pageEnd]);
  assert.deepEqual(ranges(before), [[1, 1], [2, 3], [4, 4]]);
  assert.deepEqual(ranges(after), [[1, 2], [3, 3], [4, 4]]);
  assert.deepEqual(parts(after).nodes.map(n => n.id), parts(before).nodes.map(n => n.id));
  assert.equal(parts(after).pageLinks[1].partRef, parts(before).nodes[2].ref);
  const job = ({ model }) => model.resolve(pdfDocumentPartIndex(model).references.get('dpart:' + jobRef));
  assert.deepEqual(job(after), job(before));
});

function distribution(doc, expected) {
  const { model, pages } = doc.ast(), get = ref => model.resolve(ref).entries;
  assert.equal(model.header.version, '2.0');
  assert.equal(model.catalog.entries.AF, undefined);
  assert.equal(model.catalog.entries.Names, undefined);
  const root = get(model.catalog.entries.DPartRoot);
  assert.deepEqual(root.NodeNameList.map(item => item.value), ['Packet', 'Desk']);
  const [group] = get(root.DPartRootNode).DParts;
  const [spec] = get(group[0]).AF;
  const embedded = model.resolve(get(get(spec).EF).UF);
  const files = extractPdfAttachments(model);
  assert.equal(files.length, 1);
  const [file] = files;
  assert.equal(file.filename, 'route-distribution.csv');
  assert.equal(file.association, 'Data');
  assert.deepEqual(file.associations.map(a => [a.scope, a.ownerType]), [['object', 'DPart']]);
  assert.deepEqual(doc.readPreviewResource(file.resourceId).bytes, expected);
  return { group, spec, file, params: get(embedded.dict.entries.Params),
    intervals: group.map(ref => [get(ref).Start, get(ref).End]), owners: pages.map(p => p.dict.entries.DPart) };
}

test('DPart CSV replacement follows a page transfer, while adding a catalog attachment stays separate', async () => {
  const folder = 'arlington-authored-dpart-attachment/';
  const { sha256 } = JSON.parse(sample(folder + 'manifest.json'));
  const original = Buffer.from('desk,route,priority\nRiver,19,true\nBridge,21,false\n');
  const revised = Buffer.from('desk,route,priority\nRiver,19,false\nBridge,21,true\n');
  const dataBase64 = revised.toString('base64'), text = 'Transféré au bureau River à 10:00';
  const description = 'River desk sorting priorities with transferred instructions';
  let start;
  const { target, saved, before } = await roundTrip(folder + 'pdf20-distribution-parts-with-csv.pdf', sha256, (doc, ast) => {
    start = distribution(doc, original);
    transferPage(doc, ast);
    checkedEdit(doc, { operation: 'updateAttachment', attachmentId: start.file.id, description, dataBase64 });
    checkedEdit(doc, { operation: 'appendText', pageNumber: 2, fontSize: 14, x: 28, y: 47, text });
  }, (number, a, b) => {
    for (const { sizes } of [a, b]) assert.ok(sizes.every(n => n > 2500));
    if (number !== 2) return assert.deepEqual(b.rendered, a.rendered);
    assert.ok(b.page.textItems.some(item => item.text === text));
    for (const kind of ['native', 'reference']) assert.notEqual(b.rendered[kind], a.rendered[kind]);
  });
  const doc = open(target, saved, { environmentBonds });
  try {
    const next = distribution(doc, revised), { model, pages } = doc.ast();
    assert.deepEqual(next.spec, start.spec);
    assert.equal(next.file.id, start.file.id);
    assert.equal(next.file.description, description);
    assert.deepEqual(next.file.associations, start.file.associations);
    assert.equal(start.params.ModDate, 'D:20261203090000Z');
    assert.deepEqual(Buffer.from(start.params.CheckSum, 'latin1'), createHash('md5').update(original).digest());
    assert.match(next.params.ModDate, /^D:\d{14}Z$/u);
    assert.notEqual(next.params.ModDate, start.params.ModDate);
    assert.equal(next.params.CheckSum, undefined);
    assert.equal(next.params.Size, revised.length);
    const [a, b, c] = before.pages.map(p => p.pageRef), [river, bridge] = start.group;
    assert.deepEqual(start.intervals, [[a, a], [b, c]]);
    assert.deepEqual(next.intervals, [[a, b], [c, c]]);
    assert.deepEqual(next.owners, [river, river, bridge]);
    const font = model.resolve(model.resolve(pages[1].resources.entries.Font).entries.MokrewHelvetica).entries;
    assert.deepEqual([font.FirstChar, font.LastChar, font.Widths.length], [32, 255, 224]);
    for (const [code, width] of [[39, 191], [96, 333], [233, 556], [224, 556], [255, 500]]) {
      assert.equal(font.Widths[code - 32], width);
    }
    assert.equal(font.FontDescriptor.kind, 'ref');
    const face = model.resolve(font.FontDescriptor).entries;
    assert.equal(face.FontName.value, 'Helvetica');
    assert.deepEqual(face.FontBBox, [-166, -225, 1000, 931]);
    checkedEdit(doc, { operation: 'addAttachment', filename: 'regenerated-index.csv', association: 'Data', dataBase64 });
    const added = parse(doc.serialize()).model, get = ref => added.resolve(ref).entries;
    const [spec] = added.resolve(added.catalog.entries.AF);
    const stream = added.resolve(get(get(spec).EF).F);
    assert.equal(stream.dict.entries.Subtype.value, 'application/octet-stream');
    assert.match(get(stream.dict.entries.Params).ModDate, /^D:\d{14}Z$/u);
    assert.deepEqual(get(river).AF, [start.spec]);
  } finally { doc.close() }
});
