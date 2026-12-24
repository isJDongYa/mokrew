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
import { createHash } from 'node:crypto';
import { deflateSync } from 'node:zlib';
import { dict as d, name as n, modelFile, modelInputs } from './model-file.mjs';
import { sample, sha } from './runtime.mjs';

export const views = [
  ['baseline', 'Baseline', 'Original material and registration mark', {}],
  ['cut', 'Section', 'Open section through the model', { cut: [false, false] }],
  ['capped', 'Capped section', 'Solid cap at the cut plane', { cut: [false, true] }],
  ['clipped', 'Transparent section', 'Keep the clipped half translucent', { cut: [true, true] }],
  ['outline', 'Illustration', 'Face and edge colours at 35 degrees', { crease: 35 }],
  ['crease', 'Soft outline', 'A 170-degree threshold hides interior edges', { crease: 170 }],
  ['node', 'Node override', 'A translucent node over an empty background', { node: true, transparent: true }],
  ['transparent', 'Transparent render mode', 'Explicit render-mode opacity on all faces', { transparent: true }],
].map(([id, label, caption, options]) => ({ id, label, caption, ...options }));

export const geometryDigest = 'fab3ef05649e597abfb57e498963c3d11d7015bf2716724f226c75c58a3d5de9';
export const passive = creator => '/* ' + creator + ' passive-document fixture */\nvar gaugePresentationFixture = true;\n';
const transform = [.57357644, 0, .81915204, -.23949688, .95630476, .16769752, -.783359, -.2923717, .54851387,
  17.66717992, 6.64743409, -9.97027748];
const widths = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778,
  722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500,
  722, 500, 500, 500, 334, 260, 334, 584,
];
const color = (...rgb) => [n('DeviceRGB'), ...rgb];
const edge = color(.72, .16, .24);
const mode = (name, fields) => d({ Type: n('3DRenderMode'), Subtype: n(name), ...fields });

function definition(item, overlay) {
  const node = d({ Type: n('3DNode'), N: 'GaugePyramid', V: true, M: [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0] });
  if (item.node) Object.assign(node.entries, { O: .55, RM: mode('TransparentWireframe', { AC: edge, O: .4 }) });
  const view = {
    Type: n('3DView'), XN: item.label, IN: item.id, MS: n('M'), C2W: transform, CO: 20,
    P: d({ Subtype: n('O'), CS: n('XNF'), N: 1, F: 100, OS: 32, OB: n('Absolute') }), NA: [node], NR: true,
  };
  if (item.id === 'baseline') view.O = overlay;
  if (item.crease) view.RM = mode('Illustration', { AC: edge, FC: color(.42, .74, .59), CV: item.crease });
  if (item.id === 'transparent') view.RM = mode('Transparent', { O: .33 });
  if (item.cut) view.SA = [d({
    Type: n('3DCrossSection'), C: [1.1, 0, 0], O: [null, 0, 0], PV: false, PO: 0,
    PC: color(.92, .58, .18), IV: true, IC: color(.14, .72, .66), ST: item.cut[0], SC: item.cut[1],
  })];
  if (!item.transparent) view.BG = d({ Type: n('3DBG'), Subtype: n('SC'), CS: n('DeviceRGB'), C: [.18, .24, .31] });
  return d(view);
}

export function gaugeInputs() {
  const filename = 'pdf20-u3d-gauge-presentation.pdf', modelName = 'gauge-pyramid-translated-double-sided.u3d';
  const geometry = sample('arlington-classic-3d/' + modelName);
  assert.equal(sha(geometry), geometryDigest);
  const { add, replace, stream, finish } = modelFile();
  const root = add(null), pages = add(null), page = add(null), model = add(null);
  const font = add(d({
    Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding'),
    FirstChar: 32, LastChar: 126, Widths: widths, FontDescriptor: d({ Type: n('FontDescriptor'), FontName: n('Helvetica'),
      Flags: 32, FontBBox: [-166, -225, 1000, 931], ItalicAngle: 0, Ascent: 718, Descent: -207, CapHeight: 718, StemV: 88 }),
  }));
  const face = { Type: n('XObject'), Subtype: n('Form') };
  const poster = stream('0.88 0.93 0.95 rg 0 0 200 104 re f .17 .36 .42 rg 40 20 m 162 22 l 68 84 l h f\n'
    + '.28 .58 .62 rg 40 20 m 68 84 l 63 50 l h f .72 .79 .8 RG 1 w 40 20 m 162 22 l 68 84 l h S',
    { ...face, BBox: [0, 0, 200, 104], Resources: d({}) });
  const resource = add(d({ Type: n('3DView'), XN: 'Inspection reference', MS: n('M'), C2W: transform }));
  const overlay = stream('.96 .72 .23 rg -.34 -.042 .68 .084 re f -.042 -.34 .084 .68 re f',
    { ...face, FormType: 1, BBox: [-.35, -.35, .35, .35], Resources: d({}) });
  const init = stream(passive('mokrew'));
  const title = 'Gauge model presentation';
  const line = (tone, size, x, y, text) => tone + ' rg BT /F1 ' + size + ' Tf ' + x + ' ' + y + ' Td (' + text + ') Tj ET';
  const content = ['.96 .98 .99 rg 0 0 482 754 re f', line('.11 .24 .29', 28, 30, 712, title),
    line('.27 .43 .49', 10, 30, 691, 'Eight views of the same embedded Universal 3D model')];
  const key = ref => ref.objectNumber + ':' + ref.generationNumber;
  const cases = {}, VA = [];
  const Annots = views.map((item, i) => {
    const x = i % 2 ? 252 : 30, y = 528 - 160 * Math.floor(i / 2);
    const view = add(definition(item, overlay));
    VA.push(view);
    const activation = add(d({ Type: n('3DActivation'), A: n('XA'), AIS: n('I'), D: n('XD'), DIS: n('U'),
      Style: n('Embedded'), TB: false, NP: false, ...(item.transparent && { Transparent: true }) }));
    const annotation = add(d({ Type: n('Annot'), Subtype: n('3D'), P: page, Rect: [x, y, x + 200, y + 104],
      F: 4, NM: item.id, Contents: item.label, AP: d({ N: poster }), '3DD': model, '3DV': view, '3DA': activation, '3DI': true }));
    cases[item.id] = { annotation: key(annotation), view: key(view) };
    content.push(line('.11 .24 .29', 14, x, y + 126, item.label), line('.25 .41 .47', 9, x, y + 111, item.caption));
    return annotation;
  });
  replace(model, { kind: 'stream', data: deflateSync(geometry), dict: d({
    Type: n('3D'), Subtype: n('U3D'), Filter: n('FlateDecode'), ColorSpace: n('DeviceRGB'), VA, DV: n('F'),
    Resources: add(d({ Names: ['Inspection reference', resource] })), OnInstantiate: init,
  }) });
  replace(page, d({ Type: n('Page'), Parent: pages, MediaBox: [0, 0, 482, 754], Resources: d({ Font: d({ F1: font }) }),
    Contents: stream(content.join('\n')), Annots }));
  replace(pages, d({ Type: n('Pages'), Kids: [page], Count: 1 }));
  replace(root, d({ Type: n('Catalog'), Pages: pages, Lang: 'en-US' }));
  const id = { kind: 'hex-bytes', data: createHash('sha256').update(geometry).update(filename).digest().subarray(0, 16) };
  const bytes = finish(root, add(d({ Title: title, Creator: 'mokrew test1' })), id);
  return modelInputs('arlington-model-presentation', bytes, {
    filename, sha256: sha(bytes), modelName, donorHash: geometryDigest, assetRef: key(model), initRef: key(init),
    resourceRef: key(resource), overlayRef: key(overlay), cases,
  });
}
