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
import { zipSync } from 'fflate';
import { engine } from './runtime.mjs';

const { pdfName: n, pdfDict: d, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { writePdfWithFullCrossReference, createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const stream = (bytes, entries) => pdfStream(Buffer.from(bytes), entries);
const objects = values => values.map((value, i) => ({ value, ref: ref(i + 1) }));
const pages = d({ Type: n('Pages'), Kids: [ref(3)], Count: 1 });
const embedded = (payload, type, extra) => stream(payload, {
  Type: n('EmbeddedFile'), Subtype: n(type), Params: d({ Size: payload.length, ...extra }),
});
const tree = filename => d({ EmbeddedFiles: d({ Names: [filename, ref(12)] }) });

export const dispatch = Buffer.from('Dispatch board, route 04, 09:15\n');
export const template = Buffer.from('Classic TEXT template for route 04');
export const code = text => Buffer.from(text).readUInt32BE(0);
export const routes = {
  'route-index.csv': Buffer.from('route,line\n04,1\n'),
  'north-receipt.csv': Buffer.from('received_route,station\n04,North\n'),
};

function resourceFork() {
  const data = 256, map = data + 4 + template.length;
  const bytes = Buffer.alloc(map + 50);
  [data, map, map - data, 50].forEach((value, i) => bytes.writeUInt32BE(value, 4 * i));
  bytes.writeUInt32BE(template.length, data);
  template.copy(bytes, data + 4);
  bytes.copy(bytes, map, 0, 16);
  // One unnamed TEXT resource, reference list offset 10 within the type list.
  bytes.writeUInt16BE(28, map + 24);
  bytes.writeUInt16BE(50, map + 26);
  bytes.write('TEXT', map + 30);
  bytes.writeUInt16BE(10, map + 36);
  bytes.writeInt16BE(128, map + 38);
  bytes.writeInt16BE(-1, map + 40);
  return bytes;
}

export function dispatchFile() {
  const filename = 'route04.txt';
  const related = Object.keys(routes).flatMap((key, i) => [key, ref(8 + i)]);
  const Mac = d({ Subtype: code('TEXT'), Creator: code('ttxt'), ResFork: ref(6) });
  const title = 'Archive dispatch board';
  const values = [
    d({ Type: n('Catalog'), Pages: ref(2), Names: tree(filename) }), pages,
    d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 500, 286], Resources: d({ Font: d({ F1: ref(4) }) }), Contents: ref(5) }),
    d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') }),
    stream('.92 .95 .98 rg 0 0 500 286 re f .11 .19 .29 rg BT /F1 24 Tf 30 229 Td (' + title +
      ') Tj /F1 12 Tf 0 -42 Td (Route 04 - North station) Tj 0 -34 Td (The dispatch includes an index and a receipt.) Tj ' +
      '0 -24 Td (The Macintosh template is stored in its resource fork.) Tj ET'),
    stream(resourceFork()), embedded(dispatch, 'text/plain', { Mac }),
    ...Object.values(routes).map(body => embedded(body, 'text/csv')), related, [...related],
    d({ Type: n('Filespec'), F: filename, UF: filename, Mac: filename, Desc: 'North station dispatch',
      EF: d({ F: ref(7), UF: ref(7), Mac: ref(7) }), RF: d({ F: ref(10), UF: ref(11) }) }),
    d({ Title: title }),
  ];
  return writePdfWithFullCrossReference(objects(values), { Root: ref(1), Info: ref(13) }, '1.7');
}

const columns = 8;
function padded(text) {
  const size = Buffer.byteLength(text);
  return Buffer.from(text.padEnd(columns * Math.ceil(size / columns)));
}
export const survey = { file: 'harbor-survey.csv', type: 'text/csv', data: padded('station,depth_m\nNorth,18.4\nSouth,21.2\n') };
export const units = { file: 'survey-units.txt', type: 'text/plain', data: padded('Depth measurements are in metres.\n') };
// ZIP stores local fields. Use the fixed fixture time without a timezone conversion.
export const unused = Buffer.from(zipSync({ 'DO-NOT-EXPORT.txt': Buffer.from('Unreferenced inline stream bytes') },
  { mtime: new Date(2026, 0, 1, 8) }));

function stored({ file, data, type }, first) {
  const rows = [];
  for (let i = 0; i < data.length; i += columns) {
    rows.push(2);
    for (let j = i; j < i + columns; j++) rows.push((data[j] - (data[j - columns] ?? 0)) & 255);
  }
  const ModDate = 'D:20261203140000Z';
  return [
    embedded(deflateSync(Buffer.from(rows)), 'application/octet-stream', { ModDate }),
    d({ Type: n('Filespec'), F: file + '.deflate', EF: d({ F: ref(first) }) }),
    stream(unused, {
      Type: n('EmbeddedFile'), Subtype: n(type), Params: d({ Size: data.length, ModDate }), F: ref(first + 1),
      FFilter: n('FlateDecode'), FDecodeParms: d({ Predictor: 12, Columns: columns }), DL: data.length,
    }),
  ];
}

export function associatedFile() {
  const values = [
    d({ Type: n('Catalog'), Pages: ref(2), AF: [ref(12)], Names: tree(survey.file) }), pages,
    d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 400, 170], Contents: ref(4), Resources: d({}) }),
    stream('.91 .95 .97 rg 0 0 400 170 re f .17 .29 .43 rg 18 105 364 44 re f\n' +
      '1 g 32 127 m 49 127 l 44 130 l 49 127 l 44 124 l 1.4 w S\n' +
      '.68 .76 .8 RG .8 w 38 27 m 38 89 l 262 89 l S 94 27 m 94 89 l 150 27 m 150 89 l 206 27 m 206 89 l 262 27 m 262 89 l S\n' +
      '.18 .48 .62 rg 38 60 184 13 re f .22 .64 .65 rg 38 37 212 13 re f'),
    ...stored(survey, 5), ...stored(units, 8), [units.file, ref(10)],
    d({ Type: n('Filespec'), F: survey.file, UF: survey.file, Desc: 'Depth samples collected from the harbor',
      AFRelationship: n('Data'), EF: d({ F: ref(7), UF: ref(7) }), RF: d({ UF: ref(11) }) }),
    d({ Title: 'Harbor sounding survey' }),
  ];
  return createPdfFile(objects(values), ref(1), ref(13), '2.0');
}
