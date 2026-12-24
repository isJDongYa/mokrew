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
import { parse } from './runtime.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfName: n, pdfDict: d, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const date = 'D:20261203100100Z';
const blue = [37, 69, 112], orange = [198, 83, 43];
const rgb = values => values.map(x => x / 255);
const paint = (color, box) => rgb(color).join(' ') + ' rg ' + box.join(' ') + ' re f';
const group = space => d({ Type: n('Group'), S: n('Transparency'), CS: n(space), I: true, K: false });
const settings = data => d({ MokrewPress: d({ LastModified: date, Private: d(data) }) });
const transfer = () => d({ FunctionType: 2, Domain: [0, 1], C0: [1, 1, 1], C1: rgb(blue), N: 1 });
const separation = tone => d({ PressBlue: [n('Separation'), n('PressBlue'), n('DeviceRGB'), tone] });

// Preserve the archive's numbered references so the same manifest checks both inputs.
function booklet(version, title, count, external = false) {
  const pages = Array.from({ length: count }, (_, i) => ref(3 + i));
  const values = [null, d({ Type: n('Pages'), Kids: pages, Count: count }), ...pages.map(() => null)];
  const add = value => ref(values.push(value));
  const stream = (data, fields = {}) => add(pdfStream(Buffer.from(data), fields));
  const form = (data, fields) => stream(data, { Type: n('XObject'), Subtype: n('Form'), FormType: 1, ...fields });
  const face = (data, w, h, fields) => form(data, { Resources: d({}), BBox: [0, 0, w, h], ...fields });
  const layer = Name => add(d({ Type: n('OCG'), Name }));
  const page = (i, content, fields) => {
    const resources = { Type: n('Page'), Parent: ref(2), ...(external && { MediaBox: [0, 0, 342, 190] }), Resources: d({}) };
    values[2 + i] = d({ ...resources, Contents: stream(content), ...fields });
  };
  function attach(file, content, type, Desc) {
    const data = Buffer.from(content);
    const item = stream(data, { Type: n('EmbeddedFile'), Subtype: n(type), Params: d({ Size: data.length, ModDate: date }) });
    return add(d({ Type: n('Filespec'), F: file, UF: file, EF: d({ F: item, UF: item }),
      ...(type === 'text/csv' && { AFRelationship: n('Data') }), Desc }));
  }
  function xmp(label) {
    return stream([
      '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>',
      '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">',
      '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/">',
      '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">', label, '</rdf:li></rdf:Alt></dc:title>',
      '<xmp:ModifyDate>2026-12-03T10:01:00Z</xmp:ModifyDate></rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>',
    ].join(''), { Type: n('Metadata'), Subtype: n('XML') });
  }
  function finish(fields = {}) {
    values[0] = d({ Type: n('Catalog'), Pages: ref(2), ...(!external && { Lang: 'en-GB' }), ...fields });
    const info = add(d({ Title: title, ...(!external && { ModDate: date }) }));
    return createPdfFile(values.map((value, i) => ({ value, ref: ref(i + 1) })), ref(1), info, version);
  }
  return { add, pages, stream, form, face, layer, page, attach, xmp, finish };
}

function layers(Name, OCGs) {
  return d({ OCGs, D: d({ Name, BaseState: n('ON'), Order: OCGs }) });
}

function compressed(text) {
  return { Filter: [n('FlateDecode')], DecodeParms: [d({ Predictor: 1 })], DL: Buffer.byteLength(text) };
}

export function traps(readOnly = true) {
  const book = booklet('1.7', 'Trapping pass for two-ink packaging', 1);
  const OC = book.layer('Approved trapping overlay');
  const plate = (data, extra) => book.form(deflateSync(data), {
    BBox: [0, 0, 221, 28], Matrix: [1, 0, 0, 1, 0, 0], Resources: d({}), ...compressed(data), PCM: n('DeviceCMYK'), ...extra,
  });
  const press = plate(['0 .72 .94 .06 k 0 0 110 28 re f', '1 .26 0 .02 k 111 0 110 28 re f',
    '.72 .62 .85 .19 k 109 0 4 28 re f'].join('\n'), {
    Group: group('DeviceCMYK'), Metadata: book.xmp('Two-ink registration traps'), PieceInfo: settings({ Job: 'PalletLabel' }),
    LastModified: date, OC, Name: n('ApprovedTraps'), TrapStyles: 'Choke at the cyan and orange boundary',
  });
  const down = plate('0 .8 .9 0 k 0 0 220 28 re f');
  const trap = book.add(d({
    Type: n('Annot'), Subtype: n('TrapNet'), P: book.pages[0], Rect: [48, 76, 269, 104], F: readOnly ? 68 : 4, AS: n('Press'),
    AP: d({ N: d({ Press: press }), D: d({ Press: down }) }), LastModified: date,
    NM: 'approved-trapping', Contents: 'Approved process-color choke', M: date, Border: [0, 0, 0], C: [.65, .2, .45], OC,
  }));
  book.page(0, paint([248, 248, 246], [0, 0, 320, 180]) + '\n' + paint([70, 86, 97], [30, 137, 260, 2]),
    { MediaBox: [0, 0, 320, 180], LastModified: date, Annots: [trap] });
  return book.finish({ OCProperties: layers('Prepress', [OC]) });
}

function artifacts(book, mark, stamp) {
  const root = d({}), tree = book.add(root);
  const NS = book.add(d({ Type: n('Namespace'), NS: 'http://iso.org/pdf2/ssn' }));
  const document = d({ Type: n('StructElem'), S: n('Document'), NS, P: tree });
  const P = book.add(document), Pg = book.pages[0];
  const owners = [mark, stamp].map((Obj, i) => book.add(d({
    Type: n('StructElem'), S: n('Artifact'), NS, P, Pg,
    A: d({ O: n('Artifact'), Type: n('Pagination'), Subtype: n(i ? 'Watermark' : 'Header') }),
    K: d({ Type: n('OBJR'), Pg, Obj }),
  })));
  document.entries.K = owners;
  const ParentTree = book.add(d({ Nums: owners.flatMap((ptr, i) => [i, ptr]) }));
  Object.assign(root.entries, { Type: n('StructTreeRoot'), K: P, Namespaces: [NS], ParentTree, ParentTreeNextKey: 2 });
  return tree;
}

export function overlays() {
  const book = booklet('2.0', 'Press overlay verification register', 2);
  const groups = ['Review watermarks', 'Plate calibration marks', 'Process blue test bars'].map(book.layer);
  const positions = book.attach('watermark-register.csv', 'page,horizontal,vertical\n1,0.55,0.60\n2,0.55,0.60\n',
    'text/csv', 'Watermark placement register');
  const csv = book.attach('plate-bands.csv', 'band,alternate-r,alternate-g,alternate-b\n1,37,69,112\n',
    'text/csv', 'Calibration bar color record');
  const colors = separation(book.add(transfer()));
  const band = '/PressBlue cs 1 scn 0 0 110 30 re f\n1 g 7 7 2 16 re f 102 7 2 16 re f';
  const replacement = booklet('2.0', 'Process blue calibrated replacement', 1);
  replacement.page(0, band, { MediaBox: [0, 0, 110, 30], Resources: d({ ColorSpace: separation(replacement.add(transfer())) }) });
  const bytes = replacement.finish();
  const F = book.attach('process-blue-plate.pdf', bytes, 'application/pdf', 'Full-resolution process mark');
  const ID = parse(bytes).model.trailer.entries.ID.map(value => ({ kind: 'hex-bytes', data: Buffer.from(value, 'latin1') }));
  const Selected = book.form(deflateSync(band), {
    BBox: [0, 0, 110, 30], Matrix: [1, 0, 0, 1, .5, .5], Resources: d({ ColorSpace: colors }),
    Colorants: colors, MarkStyle: 'Process blue calibration band', Group: group('DeviceRGB'),
    Ref: d({ F, Page: 0, ID }), Metadata: book.xmp('Process blue press band'),
    PieceInfo: settings({ Plate: 'PressBlue', Revision: 2 }), LastModified: date, OC: groups[2], AF: [csv], ...compressed(band),
  });
  const roll = book.face(paint(orange, [0, 0, 110, 30]), 110, 30, { MarkStyle: 'Alternate physical proof plate' });
  const Alternative = book.face(paint([103, 63, 150], [0, 0, 110, 30]), 110, 30, { MarkStyle: 'Alternate process proof band' });
  const mark = book.add(d({
    Type: n('Annot'), Subtype: n('PrinterMark'), P: book.pages[0], Rect: [54, 246, 164, 276], F: 68,
    Contents: 'Process blue press calibration', NM: 'process-calibration', MN: n('ColorBar'), M: date, AS: n('Selected'),
    AP: d({ N: d({ Selected, Alternative }), R: d({ Selected: roll }) }), OC: groups[1], AF: [csv],
    CA: .52, ca: .4, BM: n('Normal'), Lang: 'en-GB', StructParent: 0,
  }));
  const Proof = book.face(paint([28, 158, 173], [0, 0, 68, 22]) + '\n1 g 5 4 2 14 re f 57 4 2 14 re f', 68, 22);
  const hover = book.face(paint(orange, [0, 0, 68, 22]), 68, 22);
  const FixedPrint = book.add(d({ Type: n('FixedPrint'), Matrix: [1, 0, 0, 1, 14, 13], H: .55, V: .60 }));
  const stamps = book.pages.map((P, i) => book.add(d({
    Type: n('Annot'), Subtype: n('Watermark'), P, Rect: [44, 66, 112, 88], F: 4,
    Contents: 'Prepress inspection stamp', NM: 'inspection-stamp', M: date, AS: n('Proof'),
    AP: d({ N: d({ Proof }), R: d({ Proof: hover }) }), Border: [0, 0, 0], C: [.11, .62, .68],
    CA: .71, ca: .42, BM: n('Normal'), Lang: 'en-GB', OC: groups[0], AF: [positions], FixedPrint,
    ...(!i && { StructParent: 1 }),
  })));
  const StructTreeRoot = artifacts(book, mark, stamps[0]);
  const background = [paint([240, 243, 246], [10, 20, 400, 300]), paint([219, 228, 235], [32, 105, 345, 16]),
    '32 44 8 8 re W n', '1 0 0 1 80 55 cm', '.7 .1 .3 rg'].join('\n');
  stamps.forEach((stamp, i) => book.page(i, background, {
    MediaBox: [10, 20, 410, 320], CropBox: [30, 40, 390, 300], ...(i && { Rotate: 90 }),
    Annots: i ? [stamp] : [mark, stamp], Tabs: n('S'),
  }));
  return book.finish({ OCProperties: layers('Prepress overlays', groups), MarkInfo: d({ Marked: true }), StructTreeRoot });
}

const fill = (pixel, box) => rgb(pixel).map(value => value.toFixed(6)).join(' ') + ' rg ' + box.join(' ') + ' re f\n';
const moment = 'D:20261203115500Z';
export const plates = [
  { name: 'PrinterMark', file: 'color-bar.pco', x: 38, y: 132, width: 128,
    data: fill([41, 85, 151], [0, 0, 128, 28]) + fill([255, 255, 255], [12, 4, 3, 20]) + fill([255, 255, 255], [112, 4, 3, 20]),
    fields: { MarkStyle: 'Ink density calibration bar' }, edge: { MN: n('ColorBar') } },
  { name: 'TrapNet', file: 'two-ink-trap.pco', x: 38, y: 52, width: 138,
    data: fill([209, 95, 49], [0, 0, 69, 28]) + fill([32, 143, 167], [69, 0, 69, 28]) + fill([31, 42, 48], [66, 0, 6, 28]),
    fields: { PCM: n('DeviceRGB'), TrapStyles: 'Six-point overlap at the two-ink boundary' }, edge: { LastModified: moment } },
];

export function externalPlates() {
  const book = booklet('1.7', 'External-stream press placement proof', 2, true);
  const Columns = 52, height = 28;
  const Annots = plates.map(({ name, file, x, y, width, data, fields, edge }) => {
    const padded = Buffer.from(data.padEnd(Columns * Math.ceil(data.length / Columns)));
    const rows = [];
    padded.forEach((sample, i) => {
      if (i % Columns === 0) rows.push(2);
      rows.push(sample - (padded[i - Columns] ?? 0));
    });
    const raw = deflateSync(Buffer.from(rows));
    const blob = book.stream(raw, {
      Type: n('EmbeddedFile'), Subtype: n('application/octet-stream'), Params: d({ Size: raw.length }),
    });
    const F = book.add(d({ Type: n('Filespec'), F: file, EF: d({ F: blob }) }));
    // The magenta decoy must never take precedence over the supplied /F stream.
    const N = book.form(fill([231, 27, 154], [0, 0, width, height]), {
      BBox: [0, 0, width, height], Resources: d({}), F, FFilter: n('FlateDecode'),
      FDecodeParms: d({ Predictor: 12, Colors: 1, BitsPerComponent: 8, Columns }), DL: padded.length, ...fields,
    });
    return book.add(d({ Type: n('Annot'), Subtype: n(name), Rect: [x, y, x + width, y + height],
      P: book.pages[0], F: 4, AP: d({ N }), ...edge }));
  });
  const paper = fill([241, 246, 246], [0, 0, 342, 190]);
  const proof = plates.map(({ x, y, data }) => 'q 1 0 0 1 ' + x + ' ' + y + ' cm\n' + data + 'Q\n').join('');
  book.page(0, paper, { Annots, LastModified: moment });
  book.page(1, paper + proof, {});
  return book.finish();
}
