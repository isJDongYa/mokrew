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
import { dict as d, name as n, modelFile } from './model-file.mjs';
import { ffmpeg } from './sampled-sounds.mjs';

export const cues = [
  { name: 'Intake alignment', kind: 'Navigation', timeMs: 500 },
  { name: 'Outlet reading stable', kind: 'Event', timeMs: 1500 },
];
export const tones = [[26, 91, 120], [141, 60, 45]];

function timeline() {
  const header = Buffer.from([70, 87, 83, 8, 0, 0, 0, 0]);
  const frames = Buffer.alloc(12);
  // 128 x 72 pixels in twentieths of a pixel, 13 bits per coordinate.
  const rect = [13, 0, 2560, 0, 1440].reduce((bits, v) => (bits << 13n) | BigInt(v), 0n);
  frames.writeBigUInt64BE(rect << 7n);
  frames.writeUInt16LE(8 * 256, 8);
  frames.writeUInt16LE(16, 10);
  const blocks = [header, frames];
  function emit(code, data = Buffer.alloc(0)) {
    assert.ok(data.length < 63);
    const tag = Buffer.alloc(2);
    tag.writeUInt16LE((code << 6) | data.length);
    blocks.push(tag, data);
  }
  emit(69, Buffer.alloc(4));
  for (let i = 0; i < 16; i++) {
    if (i % 8 === 0) emit(9, Buffer.from(tones[i / 8]));
    const marker = cues.find(cue => cue.timeMs === i * 125);
    if (marker) emit(43, Buffer.from(marker.name + '\0'));
    emit(1);
  }
  emit(0);
  const swf = Buffer.concat(blocks);
  swf.writeUInt32LE(swf.length, 4);
  return swf;
}

function marker({ name, kind, timeMs }) {
  function text(value, field = false) {
    const data = Buffer.from(value);
    const length = Buffer.alloc(field ? 2 : 3);
    if (!field) length[0] = 2;
    length.writeUInt16BE(data.length, length.length - 2);
    return Buffer.concat([length, data]);
  }
  const seconds = Buffer.alloc(9);
  seconds.writeDoubleBE(timeMs / 1000, 1);
  const body = Buffer.concat([
    text('onCuePoint'), Buffer.from([3]), text('name', true), text(name), text('time', true), seconds,
    text('type', true), text(kind.toLowerCase()), Buffer.from([0, 0, 9]),
  ]);
  const tag = Buffer.alloc(15 + body.length);
  tag[0] = 18;
  tag.writeUIntBE(body.length, 1, 3);
  tag.writeUIntBE(timeMs, 4, 3);
  body.copy(tag, 11);
  tag.writeUInt32BE(tag.length - 4, tag.length - 4);
  return tag;
}

function video() {
  const streams = tones.flatMap(rgb => ['-f', 'lavfi', '-i', 'color=c=0x' + Buffer.from(rgb).toString('hex') + ':s=128x72:r=8:d=1']);
  const bytes = ffmpeg([...streams, '-filter_complex_threads', '1', '-filter_complex', '[0:v][1:v]concat=n=2:v=1[out]',
    '-map', '[out]', '-threads', '1', '-c:v', 'flv', '-f', 'flv', 'pipe:1']);
  let pos = bytes.readUInt32BE(5) + 4;
  const chunks = [bytes.subarray(0, pos)], remaining = [...cues];
  while (pos < bytes.length) {
    const end = pos + bytes.readUIntBE(pos + 1, 3) + 15;
    assert.ok(end <= bytes.length);
    const time = bytes.readUIntBE(pos + 4, 3) + bytes[pos + 7] * 2 ** 24;
    while (remaining.length && remaining[0].timeMs <= time) chunks.push(marker(remaining.shift()));
    chunks.push(bytes.subarray(pos, end));
    pos = end;
  }
  assert.deepEqual(remaining, []);
  return Buffer.concat(chunks);
}

export function reservoir() {
  const { add, replace, stream, finish } = modelFile();
  const extensions = d({ ADBE: d({ BaseVersion: n('1.7'), ExtensionLevel: 3 }) });
  const root = add(null), pages = add(null), main = add(null), appendix = add(null);
  const Font = d({ F1: add(d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica') })) });
  const swf = timeline(), flv = video();
  function attach(file, data, mime) {
    const bytes = stream(data, { Type: n('EmbeddedFile'), Subtype: n(mime), Params: d({ Size: data.length }) });
    return add(d({ Type: n('Filespec'), F: file, UF: file, EF: d({ F: bytes, UF: bytes }) }));
  }
  const file = 'reservoir-console.swf', movie = 'reservoir-timeline.flv';
  const Asset = attach(file, swf, 'application/x-shockwave-flash');
  const recording = attach(movie, flv, 'video/x-flv');
  const FlashVars = stream('source=' + movie + '&legend=Reservoir+inspection', {}, true);
  const Settings = stream('layout=stage&lastControl=flow');
  const CuePoints = cues.map(cue => d({ Type: n('CuePoint'), Subtype: n(cue.kind), Name: cue.name, Time: cue.timeMs,
    A: d({ Type: n('Action'), S: n('GoTo'), D: [appendix, n('Fit')] }) }));
  const Params = add(d({ Type: n('RichMediaParams'), Binding: n('None'), FlashVars, CuePoints, Settings }));
  const Instance = add(d({ Type: n('RichMediaInstance'), Subtype: n('Flash'), Asset, Params }));
  const Configuration = add(d({ Type: n('RichMediaConfiguration'), Subtype: n('Video'), Name: 'Reservoir checks', Instances: [Instance] }));
  const images = tones.map(tone => {
    const data = Buffer.alloc(128 * 72 * 3);
    for (let i = 0; i < 128 * 72; i++) {
      const x = i % 128, y = Math.floor(i / 128);
      const graph = (x >= 9 && x <= 118 && y >= 54 && y <= 58) || (x >= 91 && x <= 95 && y >= 14 && y <= 54);
      data.set(graph ? [232, 237, 235] : tone, 3 * i);
    }
    return stream(data, { Type: n('XObject'), Subtype: n('Image'), Width: 128, Height: 72, ColorSpace: n('DeviceRGB'),
      BitsPerComponent: 8 }, true);
  });
  const Views = cues.map(({ name, timeMs }, i) => {
    const data = JSON.stringify({ record: name, time: timeMs });
    const Data = i ? stream(data, {}, true) : data;
    return add(d({ Type: n('3DView'), XN: name, IN: i ? 'outlet' : 'intake', Snapshot: images[i], Params: [d({ Instance, Data })] }));
  });
  const N = stream('220 0 0 120 0 0 cm /Snapshot Do\n', {
    Type: n('XObject'), Subtype: n('Form'), BBox: [0, 0, 220, 120], Resources: d({ XObject: d({ Snapshot: images[0] }) }),
  });
  const Assets = add(d({ Names: [file, Asset, movie, recording] }));
  const RichMediaContent = add(d({ Type: n('RichMediaContent'), Assets, Configurations: [Configuration], Views }));
  const Activation = add(d({ Type: n('RichMediaActivation'), Condition: n('XA'), Configuration, View: Views[0] }));
  const RichMediaSettings = add(d({ Type: n('RichMediaSettings'), Activation }));
  const panel = add(d({ Type: n('Annot'), Subtype: n('RichMedia'), P: main, Rect: [24, 58, 244, 178], F: 4,
    NM: 'reservoir-console', Contents: 'Reservoir inspection playback console', RichMediaContent, RichMediaSettings, AP: d({ N }) }));
  const background = '.96 .98 .99 rg 0 0 430 285 re f .08 .16 .23 rg ';
  const line = (value, x, y, size) => 'BT /F1 ' + size + ' Tf ' + x + ' ' + y + ' Td (' + value + ') Tj ET\n';
  const page = { Type: n('Page'), Parent: pages, MediaBox: [0, 0, 430, 285] };
  replace(main, d({ ...page, Contents: stream(background + line('Reservoir inspection', 24, 245, 25)
    + line('Saved checks for inlet and outlet flow', 24, 222, 12)
    + line('Use the media panel to see captured views.', 24, 28, 11)), Resources: d({ Font }), Annots: [panel] }));
  replace(appendix, d({ ...page, Contents: stream(background + line('Reference captures', 24, 245, 25)
    + cues.map((cue, i) => line(cue.name, 24 + i * 200, 197, 13)).join('')
    + 'q 164 0 0 94 24 85 cm /Intake Do Q q 164 0 0 94 224 85 cm /Outlet Do Q\n'),
    Resources: d({ Font, XObject: d({ Intake: images[0], Outlet: images[1] }) }) }));
  replace(pages, d({ Type: n('Pages'), Kids: [main, appendix], Count: 2 }));
  replace(root, d({ Type: n('Catalog'), Pages: pages, Extensions: extensions }));
  const info = add(d({ Title: 'Reservoir inspection console', Creator: 'mokrew test1' }));
  return { bytes: finish(root, info, undefined, '1.7'), swf, flv };
}
