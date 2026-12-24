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
import { deflateSync } from 'node:zlib';
import { sha } from './runtime.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef: ref, pdfName: n, pdfDict: d, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const stream = (body, entries) => pdfStream(Buffer.from(body), entries);
const date = 'D:20261203193700Z';
const media = [0, 0, 480, 310];
const widths = [
  278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
  556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,
  1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,
  667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,
  333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,
  556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,
];

function text(value, x, y, size = 12, color = '.13 .25 .36') {
  const encoded = value.replace(/[\\()]/gu, '\\$&');
  return color + ' rg BT /F1 ' + size + ' Tf ' + x + ' ' + y + ' Td (' + encoded + ') Tj ET';
}

const resources = font => d({ Font: d({ F1: font }) });
const titleBand = '1 g 0 0 480 310 re f .10 .19 .31 rg 0 252 480 58 re f';
const attr = (owner, values) => d({ O: n(owner), ...values });

function tagged({ add, page, title }) {
  const root = d({ Type: n('StructTreeRoot') }), rootRef = add(root);
  const document = d({ Type: n('StructElem'), S: n('Document'), P: rootRef }), head = add(document);
  const standard = add(d({ Type: n('Namespace'), NS: 'http://iso.org/pdf2/ssn' }));
  const custom = add(d({ Type: n('Namespace'), NS: 'https://example.invalid/harbor-survey/attributes' }));
  const parentTree = [], content = ['/Artifact BMC ' + titleBand + ' EMC'];
  function element(parent, type, values = {}, paint) {
    const owner = d({ Type: n('StructElem'), S: n(type), NS: standard, P: parent, Pg: page, ...values });
    const pointer = add(owner);
    if (paint !== undefined) {
      const id = parentTree.push(pointer) - 1;
      owner.entries.K = id;
      content.push('/' + type + ' <</MCID ' + id + '>> BDC\n' + paint + '\nEMC');
    }
    return { pointer, entries: owner.entries };
  }
  const heading = element(head, 'H1', {}, text(title, 29, 277, 22, '1 1 1'));
  const table = element(head, 'Table'), row = element(table.pointer, 'TR');
  const style = attr('Layout', {
    BackgroundColor: [.82, .91, .94], BorderColor: [.16, .49, .58], BorderStyle: n('Solid'),
    BorderThickness: 2, Padding: [8, 8, 8, 8], BlockAlign: n('Middle'), TBorderStyle: n('Solid'), TPadding: [8, 8, 8, 8],
  });
  const cell = element(row.pointer, 'TH', { A: style },
    'q .82 .91 .94 rg .16 .49 .58 RG 2 w 34 195 310 42 re B Q\n' + text('North berth sounding register', 46, 211, 13));
  row.entries.K = [cell.pointer];
  table.entries.K = [row.pointer];
  const vertical = element(head, 'P', { A: attr('Layout', { WritingMode: n('TbRl'), GlyphOrientationVertical: 90 }) },
    'q 0 1 -1 0 420 164 cm ' + text('North berth', 0, 0, 15) + ' Q');
  function list(id, y, label, value, previous) {
    const values = { ListNumbering: n('Decimal') };
    if (previous) Object.assign(values, { ContinuedList: true, ContinuedFrom: previous.entries.ID });
    const block = element(head, 'L', { ID: id, A: attr('List', values), ...(previous ? { Ref: [previous.pointer] } : {}) });
    const item = element(block.pointer, 'LI');
    const number = element(item.pointer, 'Lbl', {}, text(label, 40, y, 13));
    const body = element(item.pointer, 'LBody', {}, text(value, 63, y, 13));
    item.entries.K = [number.pointer, body.pointer];
    block.entries.K = [item.pointer];
    return block;
  }
  const first = list('survey-checks', 151, '1.', 'Verify tide correction');
  const line = element(head, 'P', { A: attr('NSO', { NS: custom, SurveyDesk: 'North berth' }),
    PhoneticAlphabet: n('ipa'), Phoneme: 'nɔːθ bɜːθ' }, text('North berth', 40, 113));
  const second = list('survey-continuation', 76, '2.', 'Archive depth checks', first);
  const csv = Buffer.from('task,status\narchive depth checks,complete\n');
  const data = add(stream(csv, { Type: n('EmbeddedFile'), Subtype: n('text/csv'), Params: d({ Size: csv.length, ModDate: date }) }));
  second.entries.AF = [add(d({ Type: n('Filespec'), F: 'survey-archive.csv', UF: 'survey-archive.csv',
    Desc: 'Supporting survey check', AFRelationship: n('Data'), EF: d({ F: data, UF: data }) }))];
  Object.assign(document.entries, { NS: standard, Pg: page, K: [heading, table, vertical, first, line, second].map(item => item.pointer) });
  Object.assign(root.entries, {
    K: head, Namespaces: [standard, custom],
    IDTree: add(d({ Names: [first.entries.ID, first.pointer, second.entries.ID, second.pointer] })),
    ParentTree: add(d({ Nums: [0, parentTree] })), ParentTreeNextKey: 1,
  });
  return { content, page: { StructParents: 0, Tabs: n('S') }, refs: { cell: cell.pointer, first: first.pointer,
    second: second.pointer, line: line.pointer }, catalog: { StructTreeRoot: rootRef, MarkInfo: d({ Marked: true }), Lang: 'en-GB' } };
}

function layers({ add }) {
  const Creator = 'mokrew survey archive';
  const group = (Name, metadata) => add(d({ Type: n('OCG'), Name, Intent: n('View'), ...metadata }));
  const baseline = group('Base depth survey');
  const details = group('Survey depth detail', { Usage: d({ CreatorInfo: d({ Creator, Subtype: n('Technical') }) }) });
  const annotated = group('Correction warning');
  const membership = { Type: n('OCMD'), OCGs: [details, annotated], P: n('AnyOn') };
  const any = add(d(membership)), ve = add(d({ ...membership, VE: [n('And'), details, [n('Not'), annotated]] }));
  const patch = (OC, color) => add(stream(color + ' rg 0 0 371 36 re f\n',
    { Type: n('XObject'), Subtype: n('Form'), FormType: 1, BBox: [0, 0, 371, 36], Resources: d({}), OC }));
  const order = [baseline, details, annotated];
  const config = d({ Name: 'Original survey review', Creator, Intent: n('View'), BaseState: n('OFF'),
    ON: [baseline, details], Locked: [baseline], Order: order });
  return {
    refs: { baseline, details, annotated, any, ve }, catalog: { OCProperties: d({ OCGs: order, D: config }) },
    resources: { Properties: d({ Background: baseline }),
      XObject: d({ AnyReview: patch(any, '.15 .51 .69'), VerifiedReview: patch(ve, '.13 .59 .34') }) },
    content: [
      text('A locked base survey remains visible in both review states.', 40, 224),
      '/OC /Background BDC .89 .93 .96 rg 39 70 403 115 re f EMC',
      'q 1 0 0 1 54 128 cm /AnyReview Do Q', 'q 1 0 0 1 54 81 cm /VerifiedReview Do Q',
      text('Blue: any review. Green: depth review without a warning.', 40, 49, 11),
    ],
  };
}

const xmp = [
  '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>',
  '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">' +
    '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:description><rdf:Alt>' +
    '<rdf:li xml:lang="x-default">Painted harbor inset used in print and view</rdf:li>' +
    '</rdf:Alt></dc:description></rdf:Description></rdf:RDF></x:xmpmeta>',
  '<?xpacket end="w"?>',
].join('\n');

const common = (font, width, height) => ({
  Type: n('XObject'), Subtype: n('Form'), FormType: 1, Matrix: [1, 0, 0, 1, 0, 0],
  BBox: [0, 0, width, height], Resources: resources(font),
});

function rotated({ add, font }) {
  const bytes = Buffer.from('.19 .56 .69 rg 0 0 176 79 re f\n' + text('Harbor chart inset', 16, 36, 15, '1 1 1') + '\n');
  const piece = add(d({ LastModified: date, Private: 'Inset generated from the surveyed berth geometry' }));
  const form = add(stream(deflateSync(bytes), { ...common(font, 176, 79),
    Metadata: add(stream(xmp, { Type: n('Metadata'), Subtype: n('XML') })), PieceInfo: d({ Echo_Survey: piece }),
    LastModified: date, Filter: n('FlateDecode'), DecodeParms: d({ Predictor: 1 }), DL: bytes.length }));
  return {
    refs: { form }, tree: { Rotate: 90 },
    page: { CropBox: [16, 12, 464, 296], TrimBox: [26, 22, 454, 286], BleedBox: [21, 17, 459, 291], ArtBox: [31, 27, 449, 281],
      Trans: d({ S: n('Split'), D: .4, Dm: n('V'), M: n('O') }) },
    catalog: { ViewerPreferences: d({ ViewArea: n('CropBox'), ViewClip: n('ArtBox'), PrintArea: n('TrimBox'), PrintClip: n('BleedBox') }) },
    resources: { XObject: d({ Harbor: form }) },
    content: [text('The page inherits a quarter turn from its page tree.', 38, 228),
      'q 1 0 0 1 49 92 cm /Harbor Do Q', 'q 1 0 0 1 251 92 cm /Harbor Do Q',
      text('Both instances call the same compressed form resource.', 38, 64, 11)],
  };
}

function blueprint({ add, font }) {
  const form = add(stream('.18 .52 .65 rg 0 0 295 91 re f\n' + text('Original blueprint insert', 11, 40, 14, '1 1 1') + '\n',
    { ...common(font, 295, 91), Name: n('Blueprint'), XUID: [1000000, 1906, 713] }));
  return { refs: { form }, resources: { XObject: d({ Blueprint: form }) }, content: [
    text('The reference form has an XUID in a historical PDF 1.2 file.', 40, 224),
    'q 1 0 0 1 57 97 cm /Blueprint Do Q', text('The archival form stream draws both colour and text.', 40, 69),
  ] };
}

const cases = {
  'pdf-survey-qualified-layout-v20.pdf': tagged,
  'pdf-survey-layer-membership-v17.pdf': layers,
  'pdf-survey-rotated-layout-v17.pdf': rotated,
  'pdf-survey-legacy-form-identity-v12.pdf': blueprint,
};

export function buildSurvey({ filename, title, version }) {
  const values = [null, null, null], add = value => ref(values.push(value));
  const type1 = { Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') };
  if (version === '2.0') {
    const descriptor = add(d({ Type: n('FontDescriptor'), FontName: n('Helvetica'), Flags: 32, FontBBox: [-166, -225, 1000, 931],
      ItalicAngle: 0, Ascent: 718, Descent: -207, CapHeight: 718, StemV: 88 }));
    Object.assign(type1, { FirstChar: 32, LastChar: 126, Widths: widths, FontDescriptor: descriptor });
  }
  const font = add(d(type1)), create = cases[filename];
  const spec = create({ add, font, page: ref(3), title });
  const lines = create === tagged ? spec.content :
    [titleBand, text(title, 29, 277, 22, '1 1 1'), ...spec.content, text('Harbor surveying archive', 28, 19, 9)];
  values[0] = d({ Type: n('Catalog'), Pages: ref(2), ...spec.catalog });
  values[1] = d({ Type: n('Pages'), Kids: [ref(3)], Count: 1, ...spec.tree });
  values[2] = d({ Type: n('Page'), Parent: ref(2), MediaBox: media, Resources: d({ Font: d({ F1: font }), ...spec.resources }),
    Contents: add(stream(lines.join('\n') + '\n')), ...spec.page });
  const info = add(d({ Title: title, CreationDate: date, Producer: 'mokrew authored PDF structure and page witness' }));
  const objects = values.map((value, i) => ({ ref: ref(i + 1), value }));
  const bytes = createPdfFile(objects, ref(1), info, version);
  const refs = Object.fromEntries(Object.entries(spec.refs).map(([key, value]) => [key, value.objectNumber]));
  return { bytes, record: { filename, title, version, sha256: sha(bytes), refs } };
}
