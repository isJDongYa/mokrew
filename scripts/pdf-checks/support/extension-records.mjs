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
import { installed } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { compile, engine, parse, sha } from './runtime.mjs';

const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { writePdfWithFullCrossReference, createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { collectPdfNameTree } = await engine('document/pdfDocumentStructureHelpers');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');

const objects = entries => entries.map((value, i) => ({ ref: ref(i + 1), value }));
const stream = data => pdfStream(Buffer.from(data), {});
const extensions = () => d({ ADBE: d({ BaseVersion: n('1.7'), ExtensionLevel: 3 }) });
const font = () => d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') });
const element = (type, parent, fields) => d({ Type: n('StructElem'), S: n(type), P: ref(parent), ...fields });

export const labels = [['RIVER-000107'], ['RIVER-000108', 'REVIEW-000002']];
export function dispatch() {
  const streams = labels.map((numbers, i) => {
    const values = numbers.map(number => '(' + number + ')');
    const Contents = i ? '[' + values.join(' ') + ']' : values[0];
    const tags = values.map((text, j) => 'BT /F1 11 Tf ' + (20 + 168 * j) + ' 21 Td ' + text + ' Tj ET').join(' ');
    return stream([
      '/Artifact BMC 0.94 0.97 0.98 rg 0 0 360 170 re f EMC',
      '/P << /MCID 0 >> BDC .09 .22 .33 rg BT /F1 20 Tf 20 109 Td (Dispatch record ' + (i + 1) + ') Tj ET EMC',
      '/Artifact << /Type /Pagination /Subtype /BatesN /Contents ' + Contents + ' >> BDC .18 .31 .38 rg ' + tags + ' EMC', '',
    ].join('\n'));
  });
  const pages = labels.map((_, i) => d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 360, 170],
    Contents: ref(i + 5), StructParents: i, Resources: d({ Font: d({ F1: ref(7) }) }) }));
  return writePdfWithFullCrossReference(objects([
    d({ Type: n('Catalog'), Pages: ref(2), Lang: 'en-US', MarkInfo: d({ Marked: true }),
      StructTreeRoot: ref(8), Extensions: extensions() }),
    d({ Type: n('Pages'), Kids: [ref(3), ref(4)], Count: 2 }), ...pages, ...streams, font(),
    d({ Type: n('StructTreeRoot'), K: ref(9), ParentTree: ref(12), ParentTreeNextKey: 2 }),
    element('Document', 8, { K: [ref(10), ref(11)] }),
    ...pages.map((_, i) => element('P', 9, { Pg: ref(i + 3), K: 0 })),
    d({ Nums: [0, [ref(10)], 1, [ref(11)]] }), d({ Title: 'Dispatch records with Bates numbering' }),
  ]), { Root: ref(1), Info: ref(13) }, '1.7');
}

export const keywords = ['harbour', 'gate, inspection', 'archive'];
export const packet = '<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data>'
  + '<inspection><gate>12</gate><status>cleared</status></inspection></xfa:data></xfa:datasets>';

export function inspection() {
  let Keywords = 'harbour, "gate, inspection", archive', donor;
  if (process.env.MOKREW_PDF_KEYWORD_SOURCE) {
    const bytes = readFileSync(process.env.MOKREW_PDF_KEYWORD_SOURCE);
    const { model } = parse(bytes);
    const info = model.resolve(model.trailer.entries.Info).entries;
    assert.deepEqual(model.resolve(info['AAPL:Keywords']), keywords);
    // A reference from another PDF is meaningless in the new document.
    Keywords = model.resolve(info.Keywords);
    assert.equal(typeof Keywords, 'string');
    donor = sha(bytes);
  }
  const MediaBox = [0, 0, 450, 275], Resources = d({ Font: d({ F1: ref(8) }) });
  const template = 'InspectionSlip', Title = 'Inspection archive';
  const attribute = SpaceAfter => d({ O: n('Layout'), SpaceAfter });
  const detail = (R, A) => element('P', 5, { Pg: ref(3), K: 1, R, A });
  const authored = createPdfFile(objects([
    d({ Type: n('Catalog'), Pages: ref(2), Lang: 'en-GB', StructTreeRoot: ref(4), MarkInfo: d({ Marked: true, Suspects: true }),
      Extensions: extensions(), Names: d({ Templates: ref(13), XFAResources: ref(14) }) }),
    d({ Type: n('Pages'), Count: 1, Kids: [ref(3)] }),
    d({ Type: n('Page'), Parent: ref(2), MediaBox, Resources, Contents: [ref(9), ref(11)], StructParents: 0,
      TemplateInstantiated: n(template) }),
    d({ Type: n('StructTreeRoot'), K: ref(5), ParentTree: d({ Nums: [0, [ref(6), ref(7)]] }), ParentTreeNextKey: 1 }),
    element('Document', 4, { K: [ref(6), ref(7)] }), element('H1', 5, { Pg: ref(3), K: 0 }),
    detail(0, [attribute(4), 0]), font(),
    stream('/Artifact BMC .08 .20 .32 rg 0 202 450 73 re f .95 .96 .97 rg 39 45 372 99 re f EMC\n'),
    d({ Type: n('Template'), MediaBox, Resources, Contents: ref(9) }),
    stream('/H1 <</MCID 0>> BDC 1 g BT /F1 23 Tf 50 230 Td (' + Title + ') Tj ET EMC\n'
      + '/P <</MCID 1>> BDC .08 .20 .32 rg BT /F1 14 Tf 55 102 Td (Gate 12 clearance) Tj ET EMC\n'),
    stream(packet), d({ Names: [template, ref(10)] }), d({ Names: ['datasets', ref(12)] }),
    d({ Title, Keywords, 'AAPL:Keywords': keywords }),
  ]), ref(1), ref(15), '1.7');
  const update = { ref: ref(7), value: detail(1, [attribute(4), 0, attribute(7), 1]) };
  const bytes = compile(mutate(parse(authored), { objects: [update] }));
  assert.deepEqual(bytes.subarray(0, authored.length), authored);
  return { bytes, Keywords, donor };
}

export function portfolio(source, manifest) {
  const last = source.lastIndexOf('%%EOF');
  const boundary = source.lastIndexOf('%%EOF', last - 1);
  assert.ok(boundary > 0 && last > boundary);
  const bytes = source.subarray(0, boundary + '%%EOF\n'.length);
  assert.equal(sha(bytes), manifest.upstreamSha256);
  const tree = parse(bytes), { model } = tree;
  assert.equal(tree.source.effectiveVersion, '1.7');
  const collection = model.catalog.entries.Collection;
  const data = model.resolve(collection).entries;
  const navigator = model.resolve(data.Navigator).entries;
  const { entries } = collectPdfNameTree(model, navigator.Resources);
  const icon = entries.find(item => item.name === navigator.Icon);
  assert.ok(icon);
  const Resources = ref(model.trailer.entries.Size), Strings = ref(Resources.objectNumber + 1);
  const result = compile(mutate(tree, { objects: [
    { ref: collection, value: d({ ...data, Resources }) },
    { ref: data.Navigator, value: d({ ...navigator, Locale: 'en_US', Strings }) },
    { ref: Resources, value: d({ Names: ['Icon.png', icon.value] }) },
    { ref: Strings, value: d({ Names: ['portfolioTitle', 'AcrobatUsers portfolio'] }) },
  ] }));
  assert.deepEqual(result.subarray(0, bytes.length), bytes);
  return result;
}
