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

const { writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfName: n, pdfDict: d, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const width = 32, height = 8;
const alphaProfile = [32, 96, 160, 224], matte = [.1, .3, .55];
const background = [57, 89, 126], subject = [203, 94, 42];
const note = 'Synthetic detector calibration. Each 8-column strip adds 64 opacity levels.\n';
const attachedName = 'detector-calibration-note.txt';
const metadataTitle = 'Four-level detector transparency';
const metadata = Buffer.from(
  '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>\n' +
  '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">' +
  '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
  '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">' + metadataTitle + '</rdf:li></rdf:Alt></dc:title>' +
  '<dc:description><rdf:Alt><rdf:li xml:lang="x-default">Calibrated alpha for detector color strips.</rdf:li></rdf:Alt></dc:description>' +
  '</rdf:Description></rdf:RDF></x:xmpmeta>\n<?xpacket end="w"?>');
const body = Buffer.from([
  '1 g 0 0 348 160 re f .12 .2 .27 rg BT /F 16 Tf 18 135 Td (Detector opacity calibration) Tj ET',
  background.map(v => v / 255).join(' ') + ' rg 16 31 316 87 re f',
  'q 304 0 0 75 22 37 cm /Detector Do Q',
  '.12 .2 .27 rg BT /F 11 Tf 22 14 Td (32, 96, 160 and 224 opacity levels) Tj ET\n',
].join('\n'));

function detector() {
  const alpha = Buffer.alloc(width * height), delta = Buffer.alloc(alpha.length), colors = [];
  for (let i = 0; i < alpha.length; i++) {
    const x = i % width;
    alpha[i] = alphaProfile[Math.floor(x / 8)];
    delta[i] = alpha[i] - (x ? alpha[i - 1] : 0);
    const fraction = alpha[i] / 255;
    colors.push(...subject.map((v, j) => Math.round(v * fraction + matte[j] * 255 * (1 - fraction))));
  }
  return { alpha, stored: deflateSync(delta), image: deflateSync(Buffer.from(colors)) };
}

export function calibration(version, external) {
  const page = d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 348, 160] });
  const values = [
    d({ Type: n('Catalog'), Pages: ref(2) }), d({ Type: n('Pages'), Count: 1, Kids: [ref(3)] }), page,
    d({ Type: n('FontDescriptor'), FontName: n('Courier'), FontBBox: [-23, -250, 715, 805],
      Flags: 33, ItalicAngle: 0, Ascent: 629, Descent: -157, CapHeight: 562, StemV: 51 }),
    d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Courier'), Encoding: n('WinAnsiEncoding'),
      FontDescriptor: ref(4), FirstChar: 32, LastChar: 126, Widths: Array(95).fill(600) }),
    pdfStream(metadata, { Type: n('Metadata'), Subtype: n('XML') }),
  ];
  const add = value => ref(values.push(value));
  function attach(file, data, type, fields) {
    const stream = add(pdfStream(data, {
      Type: n('EmbeddedFile'), Subtype: n(type), Params: d({ Size: data.length, ModDate: 'D:20261203000000Z' }),
    }));
    return add(d({ Type: n('Filespec'), F: file, UF: file, EF: d({ F: stream, UF: stream }), ...fields }));
  }
  const { alpha, stored, image } = detector();
  const F = external ? attach('detector-alpha.flate', stored, 'application/octet-stream') : undefined;
  const supplement = version === '2.0' && attach(attachedName, Buffer.from(note), 'text/plain',
    { AFRelationship: n('Supplement'), Desc: 'Detector opacity calibration note' });
  const properties = { Type: n('XObject'), Subtype: n('Image'), Width: width, Height: height, BitsPerComponent: 8, Interpolate: false };
  const Filter = [n('FlateDecode')], DecodeParms = [d({ Predictor: 2, Colors: 1, BitsPerComponent: 8, Columns: width })];
  const SMask = add(pdfStream(external ? Buffer.alloc(0) : stored, {
    ...properties, ColorSpace: n('DeviceGray'), Matte: matte, Metadata: ref(6),
    ...(supplement && { AF: [supplement], DL: alpha.length }),
    ...(external ? { F, FFilter: Filter, FDecodeParms: DecodeParms } : { Filter, DecodeParms }),
  }));
  const Detector = add(pdfStream(image, { ...properties, ColorSpace: n('DeviceRGB'), Filter: n('FlateDecode'), SMask }));
  page.entries.Contents = add(pdfStream(body));
  page.entries.Resources = d({ Font: d({ F: ref(5) }), XObject: d({ Detector }) });
  const Title = 'Detector opacity calibration ' + version + (external ? ' self-contained' : ' inline');
  const Info = add(d({ Title, Creator: 'mokrew test1' }));
  const id = { kind: 'hex-bytes', data: Buffer.from(sha(Title).slice(0, 32), 'hex') };
  const objects = values.map((value, i) => ({ ref: ref(i + 1), value }));
  const bytes = writePdfWithFullCrossReference(objects, { Root: ref(1), Info, ID: [id, id] }, version);
  const filename = 'pdf' + version.replace('.', '') + '-detector-mask-' + (external ? 'embedded-file' : 'inline') + '.pdf';
  const record = { filename, sha256: sha(bytes), version, external, alphaSha256: sha(alpha), storedSha256: sha(stored),
    metadataSha256: sha(metadata), metadataTitle, subject, background, alphaProfile, width, height, matte,
    ...(supplement && { attachedName, noteSha256: sha(note) }) };
  return { bytes, record };
}
