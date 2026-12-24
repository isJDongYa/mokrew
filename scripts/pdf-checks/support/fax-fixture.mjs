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
import { sha } from './runtime.mjs';

const { writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfName: n, pdfDict: d, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const width = 32, height = 8, background = [85, 107, 134];
const title = 'Fax scan-line calibration';
const eol = '000000000001';
const words = {
  A: '10011' + '000101' + '101010', // 8 white, 8 black, 16 white
  B: '101010' + '000101' + '10011', // 16 white, 8 black, 8 white
  W: '00011011', X: '00000000111', // white line and deliberately invalid code
};
const pixels = { A: [255, 0, 255, 255], B: [255, 255, 0, 255], W: [255, 255, 255, 255] };
const bits = value => Buffer.from(value.padEnd(Math.ceil(value.length / 8) * 8, '0').match(/.{8}/gu).map(v => parseInt(v, 2)));
const framed = rows => bits([...rows].map(key => eol + words[key]).join('') + eol.repeat(6));
const chart = 'ABAWBAWB', repaired = 'AAWWBAWB';
const cases = [
  ['Framed', 'EOL and RTC override Rows', chart, framed(chart),
    { Rows: 2, EndOfLine: true, EndOfBlock: true }],
  ['Aligned', 'Aligned, row-count stop', chart, Buffer.concat([...chart].map(key => bits(words[key]))),
    { Rows: height, EncodedByteAlign: true, EndOfBlock: false }],
  ['Recovered', 'Two damaged rows', repaired, framed('AXXWBAWB'),
    { Rows: height, EndOfLine: true, EndOfBlock: true, DamagedRowsBeforeError: 2 }],
];

export function faxChart() {
  const images = {}, page = d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 432, 157] });
  const values = [
    d({ Type: n('Catalog'), Pages: ref(2) }), d({ Type: n('Pages'), Count: 1, Kids: [ref(3)] }), page,
    d({ Type: n('FontDescriptor'), FontName: n('Courier'), FontBBox: [-23, -250, 715, 805],
      Flags: 33, ItalicAngle: 0, Ascent: 629, Descent: -157, CapHeight: 562, StemV: 51 }),
    d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Courier'), Encoding: n('WinAnsiEncoding'),
      FontDescriptor: ref(4), FirstChar: 32, LastChar: 126, Widths: Array(95).fill(600) }),
  ];
  const body = ['1 g 0 0 432 157 re f .08 .18 .29 rg BT /F 16 Tf 17 131 Td (' + title + ') Tj ET'];
  const swatches = cases.map(([name, caption, rows, data, flags], i) => {
    const x = 12 + 144 * i, parms = { K: 0, Columns: width, ...flags };
    images[name] = ref(values.push(pdfStream(data, {
      Type: n('XObject'), Subtype: n('Image'), Width: width, Height: height, Filter: n('CCITTFaxDecode'),
      ColorSpace: n('DeviceGray'), BitsPerComponent: 1, DecodeParms: d(parms),
    })));
    body.push(background.map(v => v / 255).join(' ') + ' rg ' + x + ' 28 128 88 re f',
      'q 128 0 0 88 ' + x + ' 28 cm /' + name + ' Do Q',
      '.08 .18 .29 rg BT /F 8 Tf ' + x + ' 13 Td (' + caption + ') Tj ET');
    const raw = Buffer.from([...rows].flatMap(key => pixels[key]));
    return { name, parms, x, y: 28, widthInPage: 128, heightInPage: 88, tiffCompression: name === 'Aligned' ? 2 : 3,
      expectedSha256: sha(raw), rows: raw.toString('hex'), streamSha256: sha(data),
      ...(name === 'Recovered' && { repairedStream: framed(repaired).toString('hex') }) };
  });
  page.entries.Contents = ref(values.push(pdfStream(Buffer.from(body.join('\n') + '\n'))));
  page.entries.Resources = d({ Font: d({ F: ref(5) }), XObject: d(images) });
  const Info = ref(values.push(d({ Title: title, Creator: 'mokrew test1' })));
  const id = { kind: 'hex-bytes', data: Buffer.from(sha(title).slice(0, 32), 'hex') };
  const objects = values.map((value, i) => ({ value, ref: ref(i + 1) }));
  const bytes = writePdfWithFullCrossReference(objects, { Root: ref(1), Info, ID: [id, id] }, '2.0');
  return { bytes, manifest: { filename: 'pdf20-fax-scan-line-calibration.pdf', version: '2.0', sha256: sha(bytes),
    source: 'ISO 32000-2 §7.4.6 Table 11 and ITU-T Recommendation T.4', width, height, background, swatches } };
}
