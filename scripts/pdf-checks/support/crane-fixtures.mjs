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
import { dict as d, name as n, modelFile, modelInputs } from './model-file.mjs';
import { sha } from './runtime.mjs';

function geometry() {
  const zero = [0, 0, 0], one = [1, 1, 1], identity = [0, 0, 0, 1], half = Math.SQRT1_2;
  const slots = [
    [[-3, -3, 0], [3, -3, 0], [0, 3, 0]],
    [[0], [1], [2]],
    [[-10, 0, 0], [-4, 0, 0], [-2, 0, 0]],
    [[-10, 0, 0], zero, [10, 0, 0]],
    [zero, one, zero, zero, [1.4, 1.4, 1.4], zero, zero, one, zero],
    [identity, [0, 0, half, half], identity],
  ];
  const bufferViews = [], accessors = [], buffers = [];
  let offset = 0;
  for (const [i, tuples] of slots.entries()) {
    const values = tuples.flat(), bytes = Buffer.alloc(values.length * 4);
    values.forEach((value, j) => bytes.writeFloatLE(value, j * 4));
    buffers.push(bytes);
    bufferViews.push({ buffer: 0, byteOffset: offset, byteLength: bytes.length, ...(!i && { target: 34962 }) });
    const size = tuples[0].length;
    accessors.push({ bufferView: i, componentType: 5126, count: tuples.length, type: size === 1 ? 'SCALAR' : 'VEC' + size,
      ...(!i && { min: [-3, -3, 0], max: [3, 3, 0] }), ...(i === 1 && { min: [0], max: [2] }) });
    offset += bytes.length;
  }
  const clip = (name, channels) => ({
    name,
    samplers: channels.map(([output, interpolation]) => ({ input: 1, output, interpolation })),
    channels: channels.map(([, , node, path], sampler) => ({ sampler, target: { node, path } })),
  });
  const model = {
    asset: { version: '2.0', generator: 'mokrew authored crane demonstration' }, scene: 0, scenes: [{ nodes: [0, 1] }],
    nodes: [{ mesh: 0, name: 'Moving carrier', translation: [-10, 0, 0] }, { mesh: 1, name: 'Gauge', translation: [0, -7, 0] }],
    meshes: [0, 1].map(material => ({ primitives: [{ attributes: { POSITION: 0 }, material }] })),
    materials: [[.92, .04, .05, 1], [.04, .18, .91, 1]].map(baseColorFactor => ({
      doubleSided: true, pbrMetallicRoughness: { baseColorFactor, roughnessFactor: 1 },
    })),
    animations: [
      clip('Alignment', [[2, 'LINEAR', 0, 'translation']]),
      clip('Full travel', [[3, 'LINEAR', 0, 'translation'], [4, 'CUBICSPLINE', 0, 'scale'], [5, 'STEP', 1, 'rotation']]),
    ],
    buffers: [{ byteLength: offset }], bufferViews, accessors,
  };
  const text = JSON.stringify(model);
  const chunk = (type, bytes) => {
    const header = Buffer.alloc(8);
    header.writeUInt32LE(bytes.length);
    header.write(type, 4);
    return Buffer.concat([header, bytes]);
  };
  const json = chunk('JSON', Buffer.from(text.padEnd(Math.ceil(text.length / 4) * 4)));
  const binary = chunk('BIN', Buffer.concat(buffers));
  const header = Buffer.alloc(12);
  header.write('glTF');
  header.writeUInt32LE(2, 4);
  header.writeUInt32LE(header.length + json.length + binary.length, 8);
  return Buffer.concat([header, json, binary]);
}

const line = (text, x, y, size = 12) => 'BT /F1 ' + size + ' Tf ' + x + ' ' + y + ' Td (' + text + ') Tj ET\n';
const form = { Type: n('XObject'), Subtype: n('Form') };
function crane({ add, stream, page }) {
  const bytes = geometry(), name = 'inspection-crane.glb';
  const glb = stream(bytes, { Type: n('EmbeddedFile'), Subtype: n('model/gltf-binary'), Params: d({ Size: bytes.length }) }, true);
  const Asset = add(d({ Type: n('Filespec'), F: name, UF: name, EF: d({ F: glb, UF: glb }) }));
  const instance = d({ Type: n('RichMediaInstance'), Subtype: n('3D'), Asset, Scene: 0 });
  const Configuration = add(d({ Type: n('RichMediaConfiguration'), Subtype: n('3D'), Instances: [instance] }));
  const View = add(d({ Type: n('3DView'), XN: 'Crane inspection elevation', MS: n('M'),
    C2W: [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, -50], CO: 50,
    P: d({ Subtype: n('O'), CS: n('XNF'), N: 1, F: 250, OS: 6, OB: n('Absolute') }) }));
  const RichMediaContent = add(d({ Type: n('RichMediaContent'), Assets: d({ Names: [name, Asset] }),
    Configurations: [Configuration], Views: [View] }));
  const N = stream('.92 .95 .97 rg 0 0 230 130 re f .91 .04 .05 rg 36 82 m 66 82 l 51 107 l h f .04 .18 .91 rg 103 29 m 133 29 l 118 54 l h f\n',
    { ...form, BBox: [0, 0, 230, 130], Resources: d({}) });
  const Annots = ['Linear', 'Oscillating', 'None'].map((mode, i) => {
    const Animation = add(d({ Type: n('RichMediaAnimation'), Subtype: n(mode), AO: 1, Speed: 2, PlayCount: 2 }));
    const Activation = add(d({ Type: n('RichMediaActivation'), Condition: n('XA'), View, Configuration, Animation }));
    const RichMediaSettings = add(d({ Type: n('RichMediaSettings'), Activation }));
    const x = 20 + i * 250;
    return add(d({ Type: n('Annot'), Subtype: n('RichMedia'), P: page, Rect: [x, 35, x + 230, 165], F: 4,
      Contents: 'Crane motion: ' + mode, RichMediaContent, RichMediaSettings, AP: d({ N }) }));
  });
  const Contents = stream('.97 .98 .99 rg 0 0 770 238 re f .1 .19 .26 rg ' + line('Crane travel before inspection', 20, 200, 22)
    + line('Two full sweeps', 20, 176) + line('Forward and return', 270, 176) + line('Static inspection', 520, 176));
  const extension = d({ Type: n('DeveloperExtensions'), BaseVersion: n('2.0'), ExtensionLevel: 32007,
    ExtensionRevision: '1:2024', URL: 'https://www.iso.org/standard/45880.html' });
  return { Title: 'Crane motion drawings', MediaBox: [0, 0, 770, 238], Contents, fields: { Annots }, assetSha256: sha(bytes),
    catalog: { Extensions: d({ ISO_: [extension] }), Requirements: [d({ Type: n('Requirement'), S: n('glTF'), V: n('2.0') })] } };
}

function routing({ stream }) {
  const data = 'gsave .75 .04 .12 setrgbcolor newpath 54 92 moveto 226 92 lineto 226 156 lineto 54 156 lineto closepath fill grestore\n';
  const PS = stream(data);
  const PlateRoute = stream('', { ...form, Subtype2: n('PS'), FormType: 1, BBox: [0, 0, 0, 0], Matrix: [1, 0, 0, 1, 0, 0],
    PS, Resources: d({}) });
  const Contents = stream('.98 .98 .96 rg 0 0 476 247 re f .10 .16 .20 rg ' + line('Print routing card', 24, 206, 20)
    + line('Separate PostScript plate payload is present.', 24, 182) + 'q 1 0 0 1 0 0 cm /PlateRoute Do Q\n'
    + '.02 .48 .42 rg 252 92 170 64 re f 1 1 1 rg ' + line('PDF companion artwork', 265, 121, 13)
    + '.16 .25 .28 rg ' + line('PDF viewers display the companion patch.', 24, 53));
  return { Title: 'Dual-output prepress routing card', MediaBox: [0, 0, 476, 247], Contents, assetSha256: sha(data),
    resources: { XObject: d({ PlateRoute }) } };
}

function shadows({ add, stream }) {
  const style = d({ Type: n('Style'), Subtype: n('Shadow'), Offset: [12, -14], Radius: 10, ColorSpace: n('DeviceRGB'),
    Color: [.04, .1, .33, .8] });
  const [Applied, Cleared] = [style, n('None')].map(value => add(d({ Type: n('ExtGState'), 'AAPL:ST': value })));
  const Contents = stream('1 g 0 0 360 196 re f .1 .2 .22 rg ' + line('Quartz drop shadow samples', 18, 167, 18)
    + 'q /Applied gs .12 .69 .36 rg 18 89 75 36 re f q /Cleared gs 132 89 75 36 re f Q '
    + 'q 2 0 0 1 0 0 cm 123 89 37.5 36 re f Q Q .12 .69 .36 rg 18 29 75 31 re f\n'
    + '.1 .2 .22 rg ' + line('Inherited', 20, 7, 10) + line('Clear in nested state', 132, 138, 10) + line('Transformed', 246, 138, 10));
  return { Title: 'Quartz preview graphics checks', MediaBox: [0, 0, 360, 196], Contents,
    resources: { ExtGState: d({ Applied, Cleared }) } };
}

export function inputs(kind) {
  const [filename, version, make] = {
    motion: ['pdf20-crane-model-animation.pdf', '2.0', crane],
    print: ['pdf12-print-passthrough.pdf', '1.2', routing],
    shadow: ['pdf12-quartz-drop-shadow.pdf', '1.2', shadows],
  }[kind];
  const { add, replace, stream, finish } = modelFile();
  const root = add(null), pages = add(null), page = add(null);
  const FontDescriptor = version === '2.0' && add(d({ Type: n('FontDescriptor'), FontName: n('Courier'), Flags: 33,
    FontBBox: [-23, -250, 715, 805], ItalicAngle: 0, Ascent: 629, Descent: -157, CapHeight: 562, StemV: 51 }));
  const F1 = add(d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n(FontDescriptor ? 'Courier' : 'Helvetica'),
    Encoding: n('WinAnsiEncoding'), ...(FontDescriptor && { FontDescriptor, FirstChar: 32, LastChar: 126, Widths: Array(95).fill(600) }) }));
  const { Title, MediaBox, Contents, resources, fields, catalog, assetSha256 } = make({ add, stream, page });
  replace(page, d({ Type: n('Page'), Parent: pages, MediaBox, Contents, Resources: d({ Font: d({ F1 }), ...resources }), ...fields }));
  replace(pages, d({ Type: n('Pages'), Kids: [page], Count: 1 }));
  replace(root, d({ Type: n('Catalog'), Pages: pages, ...catalog }));
  const info = add(d({ Title, Creator: 'mokrew test1', ModDate: 'D:20261203000000Z' }));
  const id = FontDescriptor && { kind: 'hex-bytes', data: Buffer.from(sha(Title + '\n' + assetSha256).slice(0, 32), 'hex') };
  const bytes = finish(root, info, id, version);
  return modelInputs('arlington-authored-graphics', bytes, { filename, version, sha256: sha(bytes), assetSha256 });
}
