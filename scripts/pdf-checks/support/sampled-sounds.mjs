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
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { deflateSync } from 'node:zlib';
import { out } from './runtime.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
export const clips = [
  ['Unsigned click', 11025, 1, 'u8', 'Raw', 8],
  ['Signed stereo reading', 22050, 2, 's16be', 'Signed', 16],
  ['Packed acoustic reading', 11025, 1, undefined, 'Signed', 12],
  ['Telephone reference', 8000, 1, 'mulaw', 'muLaw', 8],
  ['European line check', 8000, 1, 'alaw', 'ALaw', 8],
  ['Embedded AU source', 8000, 1, 'au'],
  ['Embedded AIFF source', 22050, 2, 'aiff'],
].map(([label, rate, channels, format, encoding, bits]) => ({ label, rate, channels, format, encoding, bits }));

export const ffmpeg = (args, input) => execFileSync('ffmpeg', ['-v', 'error', ...args], {
  input, timeout: 15000, maxBuffer: 4 * 1024 * 1024,
});
export const settings = clip => ['-ar', String(clip.rate), '-ac', String(clip.channels)];

function audio(clip) {
  const { rate, channels, format } = clip;
  if (!format) {
    // Two's-complement 12-bit pairs, most significant nibble first.
    return Buffer.from('8007fffff0004d2b5f03cffc'.repeat(64), 'hex');
  }
  const pcm = Buffer.alloc(2 * channels * Math.ceil(rate / 8));
  for (let i = 0; i < pcm.length / 2; i++) {
    const phase = Math.floor(i / channels) * Math.PI * 2 * (i % channels ? 687 : 413) / rate;
    pcm.writeInt16BE(Math.round(14200 * Math.sin(phase)), i * 2);
  }
  const codec = { au: 'mulaw', aiff: 's16be' }[format] ?? format;
  const args = ['-f', 's16be', ...settings(clip), '-i', 'pipe:0', '-c:a', 'pcm_' + codec, '-f', format];
  if (format !== 'aiff') return ffmpeg([...args, 'pipe:1'], pcm);
  // AIFF writes the frame count back into its header.
  const path = join(out, 'source.aiff');
  ffmpeg([...args, '-n', path], pcm);
  return readFileSync(path);
}

export function soundLibrary() {
  const catalog = d({}), page = d({}), root = d({}), node = d({});
  const values = [catalog, d({ Type: n('Pages'), Kids: [ref(3)], Count: 1 }), page, root, node];
  const add = value => ref(values.push(value));
  const stream = (data, fields) => add(pdfStream(Buffer.from(data), fields));
  const font = add(d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') }));
  const OC = add(d({ Type: n('OCG'), Name: 'Equipment audio assets' }));
  const Resources = d({ Font: d({ Helvetica: font }) });
  const text = (words, x, y, size) => 'BT /Helvetica ' + size + ' Tf ' + x + ' ' + y + ' Td (' + words + ') Tj ET\n';
  const poster = (tone, label) => stream(tone + ' rg 0 0 176 36 re f 1 g 12 12 m 23 18 l 12 24 l h f ' + text(label, 31, 13, 10),
    { Type: n('XObject'), Subtype: n('Form'), BBox: [0, 0, 176, 36], Resources });
  const note = (Subtype, Rect, fields) => add(d({ Type: n('Annot'), Subtype: n(Subtype), P: ref(3), Rect, F: 4, ...fields }));
  const review = note('Text', [492, 23, 506, 37], { Contents: 'Reference record for the captured equipment audio' });
  function sound(clip) {
    const source = audio(clip), data = deflateSync(source);
    const Filter = [n('FlateDecode')], DecodeParms = [d({ Predictor: 1 })], DL = source.length;
    if (clip.encoding) return stream(data, {
      Type: n('Sound'), Filter, DecodeParms, DL, R: clip.rate, C: clip.channels, B: clip.bits, E: n(clip.encoding),
    });
    const au = clip.format === 'au', file = au ? 'telephone.au' : 'stereo.aiff';
    const asset = stream(data, { Type: n('EmbeddedFile'), Subtype: n(au ? 'audio/basic' : 'audio/aiff'),
      Params: d({ Size: data.length }) });
    const F = d({ Type: n('Filespec'), F: file, UF: file, EF: d({ F: asset, UF: asset }) });
    return stream('', { Type: n('Sound'), F, FFilter: Filter, FDecodeParms: DecodeParms, DL });
  }
  const date = 'D:20261203120000Z';
  const annotations = clips.map((clip, i) => {
    const Sound = sound(clip);
    const x = i % 2 ? 218 : 24, y = 237 - 51 * Math.floor(i / 2);
    const Ready = poster('.10 .34 .48', clip.label), Selected = poster('.18 .40 .29', clip.label);
    return note('Sound', [x, y, x + 176, y + 36], {
      Name: n(i === 1 ? 'Mic' : 'Speaker'), Contents: clip.label, Sound, T: 'Recording review',
      NM: 'equipment-sound-' + i, M: date, CreationDate: 'D:20261203090000Z',
      AP: d({ N: d({ Ready, Selected }) }), AS: n('Ready'), Border: [0, 0, 1, [2, 1]], C: [.10, .34, .48], CA: .92, OC,
      ...(!i && { StructParent: 0, IRT: review, RT: n('R'), Subj: 'Equipment audio',
        RC: '<body xmlns="http://www.w3.org/1999/xhtml"><p>Unsigned click</p></body>' }),
    });
  });
  const first = annotations[0];
  const popup = add(d({ Type: n('Annot'), Subtype: n('Popup'), P: ref(3), Parent: first, Rect: [226, 148, 391, 218], Open: false }));
  values[first.objectNumber - 1].entries.Popup = popup;
  const F = d({ Type: n('Filespec'), FS: n('URL'), F: 'https://example.invalid/absent.au' });
  const outside = note('Sound', [218, 84, 394, 120], { Sound: stream('', { Type: n('Sound'), F }),
    Contents: 'External asset stays a reference', AP: d({ N: poster('.40 .26 .16', 'External asset reference') }) });
  Object.assign(node.entries, { Type: n('StructElem'), S: n('Annot'), P: ref(4), Pg: ref(3),
    K: d({ Type: n('OBJR'), Pg: ref(3), Obj: first }), Alt: 'Unsigned equipment click' });
  const ParentTree = add(d({ Nums: [0, ref(5)] }));
  Object.assign(root.entries, { Type: n('StructTreeRoot'), K: ref(5), ParentTree, ParentTreeNextKey: 1 });
  const Title = 'Equipment sound library';
  const Contents = stream('.97 .98 .99 rg 0 0 530 335 re f .10 .18 .25 rg ' + text(Title, 24, 303, 23)
    + text('Recordings for the portable inspection station', 24, 280, 11)
    + text('Left: embedded PCM and G.711 samples', 24, 39, 10) + text('Right: signed and attached audio files', 218, 39, 10));
  Object.assign(page.entries, { Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 530, 335], Resources, Contents,
    Annots: [...annotations, outside, review, popup] });
  Object.assign(catalog.entries, { Type: n('Catalog'), Pages: ref(2), Lang: 'en-US', MarkInfo: d({ Marked: true }),
    StructTreeRoot: ref(4), OCProperties: d({ OCGs: [OC], D: d({ BaseState: n('ON'), Order: [OC] }) }) });
  const info = add(d({ Title, Creator: 'mokrew test1', ModDate: date }));
  return createPdfFile(values.map((value, i) => ({ value, ref: ref(i + 1) })), ref(1), info, '1.7');
}
