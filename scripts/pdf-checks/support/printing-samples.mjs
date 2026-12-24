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
import tiff from 'utif';
import { deflateSync } from 'node:zlib';
import { iccFixture } from '../../pdf-icc-intent-fixture.mjs';
import { dict as d, name as n, modelFile } from './model-file.mjs';
import { parse, sample } from './runtime.mjs';

export { tiff };
const date = 'D:20261203122500Z';
const label = (text, x, y, size, color = '.15 .22 .30') =>
  color + ' rg BT /Caption ' + size + ' Tf ' + x + ' ' + y + ' Td (' + text + ') Tj ET';
const image = (Width, Height) => ({ Type: n('XObject'), Subtype: n('Image'), Width, Height });
const form = { Type: n('XObject'), Subtype: n('Form') };
const rgb = n('DeviceRGB'), gray = n('DeviceGray');
const swatches = [[20, 120, 200], [227, 104, 37], [31, 156, 109], [166, 46, 104]];

function quadrants(width, height, alpha) {
  const channels = alpha ? 4 : 3;
  const data = Buffer.alloc(width * height * channels, 255);
  for (let pixel = 0; pixel < width * height; pixel++) {
    const section = (pixel % width < width / 2 ? 0 : 1) + (pixel < width * height / 2 ? 0 : 2);
    data.set(swatches[section], channels * pixel);
  }
  return data;
}

const sourceName = 'dockside-reference.tiff', tag = 'mokrew authored proof TIFF';
export function referenceSheet() {
  return Buffer.from(tiff.encodeImage(quadrants(240, 160, true), 240, 160, {
    t305: [tag], t282: [300], t283: [300], t296: [2],
  }));
}

function proxy({ stream }, version) {
  const common = { Type: n('OPI'), Version: version };
  const size = { Size: [240, 160], CropRect: [0, 0, 240, 160] }, Tags = [305, tag];
  const name = 'Dockside panel 01';
  const details = version === 1.3 ? d({
    ...common, F: sourceName, ID: name, Comments: 'Quadrant proof for plate alignment', ...size,
    CropFixed: size.CropRect, Position: [42, 67, 42, 174, 338, 174, 338, 67], Resolution: [300, 300],
    ColorType: n('Process'), Overprint: false, ImageType: [3, 8], Transparency: false, Tags,
  }) : d({ ...common, F: d({ Type: n('Filespec'), F: sourceName }), MainImage: name, ...size, Overprint: false,
    Inks: n('full_color'), IncludedImageDimensions: [24, 16], IncludedImageQuality: 1, Tags });
  const OPI = d({ [version.toFixed(1)]: details });
  const Preview = stream(quadrants(24, 16, false), { ...image(24, 16), ColorSpace: rgb, BitsPerComponent: 8,
    ...(version === 1.3 && { OPI }), Interpolate: false });
  const Proxy = version === 1.3 ? Preview : stream('q 1 0 0 1 0 0 cm /Preview Do Q\n', {
    ...form, FormType: 1, BBox: [0, 0, 1, 1], Resources: d({ XObject: d({ Preview }) }), OPI,
  });
  return { resources: { XObject: d({ Proxy }) }, lines: [
    label('Four quadrants of the embedded screen proxy', 40, 183, 12), 'q 296 0 0 107 42 67 cm /Proxy Do Q',
    label('The companion TIFF is the source for a prepress workflow.', 40, 45, 11),
  ] };
}

function letterpress({ add, stream }) {
  const Name = n('DockLetterpress'), FontBBox = [0, 0, 650, 730];
  const H = stream('750 0 0 0 650 730 d1\n0 0 135 730 re f\n515 0 135 730 re f\n135 310 380 110 re f\n');
  const FontDescriptor = add(d({
    Type: n('FontDescriptor'), FontName: Name, FontFamily: 'Dock Letterpress', FontStretch: n('Normal'), FontWeight: 700,
    Flags: 4, FontBBox, ItalicAngle: 0, Ascent: 730, Descent: 0, Leading: 90, CapHeight: 730,
    XHeight: 525, StemV: 135, StemH: 110, AvgWidth: 750, MaxWidth: 750, MissingWidth: 0,
  }));
  const ToUnicode = stream([
    '/CIDInit /ProcSet findresource begin', '12 dict begin', 'begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /DockLetterpress-UCS def', '/CMapType 2 def', '1 begincodespacerange', '<48> <48>',
    'endcodespacerange', '1 beginbfchar', '<48> <0048>', 'endbfchar', 'endcmap',
    'CMapName currentdict /CMap defineresource pop', 'end', 'end', '',
  ].join('\n'));
  const Letterpress = add(d({ Type: n('Font'), Subtype: n('Type3'), Name, FontBBox,
    FontMatrix: [.001, 0, 0, .001, 0, 0], CharProcs: d({ H }), Encoding: d({ Type: n('Encoding'), Differences: [72, n('H')] }),
    FirstChar: 72, LastChar: 72, Widths: [750], FontDescriptor, Resources: d({}), ToUnicode }));
  return { fonts: { Letterpress }, lines: [
    label('A vector letter H uses an authored Type 3 glyph and font descriptor.', 42, 182, 12),
    '.13 .45 .71 rg BT /Letterpress 140 Tf 72 62 Td (H) Tj ET', label('Searchable with its Unicode mapping', 217, 103, 12),
  ] };
}

function overlap({ add, compressed, page }) {
  const Neutral = compressed('0.23 0.11 0.27 rg 0 0 8 94 re f\n', {
    ...form, FormType: 1, Matrix: [1, 0, 0, 1, 0, 0], BBox: [0, 0, 8, 94], Resources: d({}), PCM: rgb,
    TrapStyles: 'Neutral overlap along the carton colour boundary',
  });
  const annotation = add(d({ Type: n('Annot'), Subtype: n('TrapNet'), P: page, Rect: [224, 65, 232, 159], F: 68,
    AS: n('Neutral'), NM: 'dock-ink-trap', M: date, Contents: 'Neutral overlap between the two ink rectangles',
    LastModified: date, AP: d({ N: d({ Neutral }) }) }));
  return { fields: { Annots: [annotation], LastModified: date }, lines: [
    label('Print appearance adds a narrow trap along the shared edge.', 42, 183, 12),
    '.12 .61 .67 rg 42 65 186 94 re f .90 .46 .16 rg 228 65 181 94 re f',
    label('Process colours and trap geometry remain separate in the file.', 42, 43, 11),
  ] };
}

function stencil({ compressed }) {
  const Stencil = compressed(Buffer.from([15, 15, 255, 255]), { ...image(8, 4), ImageMask: true, BitsPerComponent: 1,
    Decode: [0, 1], Interpolate: false, Name: n('Stencil') });
  const SMask = compressed(Buffer.from([64, 192, 64, 192]), { ...image(2, 2), ColorSpace: gray, BitsPerComponent: 8,
    Intent: n('RelativeColorimetric'), ImageMask: false, Name: n('AlphaWitness'), Interpolate: false });
  const Soft = compressed(Buffer.from(Array(4).fill([20, 90, 222]).flat()),
    { ...image(2, 2), ColorSpace: rgb, BitsPerComponent: 8, SMask, Interpolate: false });
  return { resources: { XObject: d({ Stencil, Soft }) }, lines: [
    label('Stencil: left of upper half', 42, 183, 12), label('Soft mask: alpha 25% and 75%', 259, 183, 12),
    '.92 g 43 60 177 99 re f 260 60 177 99 re f', 'q .07 .59 .46 rg 177 0 0 99 43 60 cm /Stencil Do Q',
    'q 177 0 0 99 260 60 cm /Soft Do Q',
  ] };
}

function colors({ add, compressed, stream }) {
  const DefaultRGB = [n('CalRGB'), d({ WhitePoint: [.9505, 1, 1.089], BlackPoint: [.012, .013, .014], Gamma: [1, 1, 1],
    Matrix: [.4124, .2126, .0193, .3576, .7152, .1192, .1805, .0722, .9505] })];
  const range = [0, 1, 0, 1, 0, 1];
  const fn = compressed(Buffer.from([24, 148, 215, 31, 180, 165, 220, 130, 51, 180, 42, 64]), {
    FunctionType: 0, Domain: [0, 1], Range: range, Size: [4], BitsPerSample: 8, Order: 1, Encode: [0, 3], Decode: range,
  });
  const Ramp = add(d({ ShadingType: 2, ColorSpace: rgb, Coords: [268, 0, 430, 0], Function: fn, Extend: [true, true] }));
  const Plot = stream('q 268 67 162 87 re W n /Ramp sh Q\n',
    { ...form, BBox: [268, 67, 430, 154], Resources: d({ Shading: d({ Ramp }) }) });
  return { resources: { ColorSpace: d({ DefaultRGB }), XObject: d({ Plot }) }, lines: [
    label('Default RGB uses calibrated primaries', 42, 183, 12), label('Sampled function with four colour knots', 254, 183, 12),
    '.12 .55 .25 rg 42 67 170 87 re f /Plot Do', label('Two colour mechanisms with an independent visual check', 42, 45, 11),
  ] };
}

function matte({ compressed, stream }) {
  const profile = parse(sample(iccFixture)).model.objects.get('7 0').value.data;
  const icc = compressed(profile, { N: 3, Alternate: rgb });
  const blue = [20, 90, 222], red = [255, 0, 0];
  const rows = [
    ['DeviceRGB', rgb, blue, red],
    ['DeviceCMYK', n('DeviceCMYK'), [119, 43, 22, 10], [0, 142, 102, 31]],
    ['Matrix ICC profile', [n('ICCBased'), icc], blue, red],
    ['Indexed gray palette', gray, [70], [225]],
  ];
  const data = {}, lines = [];
  const alpha = [0, 64, 192, 255], base = { ...image(4, 1), Interpolate: false };
  for (const [row, [title, space, source, background]] of rows.entries()) {
    const y = 168 - row * 43;
    const mask = Buffer.from(alpha.map(a => row === 1 ? 255 - a : a));
    for (const col of [0, 1]) {
      const x = 42 + 224 * col;
      const pixels = Buffer.from(alpha.flatMap(a => source.map((v, i) =>
        col ? Math.round(background[i] + (v - background[i]) * a / 255) : v)));
      const SMask = compressed(mask, { ...base, ColorSpace: gray, BitsPerComponent: 8,
        ...(row === 1 && { Decode: [1, 0] }), ...(col && { Matte: background.map(value => value / 255) }) });
      const ColorSpace = row === 3 ? [n('Indexed'), space, 3, stream(pixels)] : space;
      const key = 'Matte' + row + col;
      data[key] = compressed(row === 3 ? Buffer.from([0, 1, 2, 3]) : pixels, { ...base, ColorSpace, BitsPerComponent: 8, SMask });
      lines.push(label(title + (col ? ': stored with matte' : ': original colour'), x, y + 24, 10),
        'q .92 g ' + x + ' ' + y + ' 190 20 re f 190 0 0 20 ' + x + ' ' + y + ' cm /' + key + ' Do Q');
    }
  }
  return { resources: { XObject: d(data) }, lines };
}

const designs = {
  OPIVersion13: ctx => proxy(ctx, 1.3),
  OPIVersion20: ctx => proxy(ctx, 2),
  FontType3: letterpress,
  AnnotTrapNetwork: overlap,
  XObjectImageMask: stencil,
  CalRGBDict: colors,
  ICCBasedColorSpace: matte,
};

export function rebuild({ title, version, witnesses }) {
  const { add, replace, stream, finish } = modelFile();
  const root = add(null), pages = add(null), page = add(null);
  const Caption = add(d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') }));
  const compressed = (data, fields) => stream(deflateSync(data),
    { ...fields, Filter: n('FlateDecode'), DecodeParms: d({ Predictor: 1 }), DL: Buffer.byteLength(data) });
  const { fields, fonts, lines, resources } = designs[witnesses[0]]({ add, page, stream, compressed });
  const Contents = stream(['1 g 0 0 504 276 re f', '.08 .15 .23 rg 0 213 504 63 re f', label(title, 27, 237, 21, '1 1 1'),
    ...lines, label('mokrew PDF conformance specimen', 29, 18, 9), ''].join('\n'));
  replace(page, d({ Type: n('Page'), Parent: pages, MediaBox: [0, 0, 504, 276],
    Resources: d({ Font: d({ Caption, ...fonts }), ...resources }), Contents, ...fields }));
  replace(pages, d({ Type: n('Pages'), Count: 1, Kids: [page] }));
  replace(root, d({ Type: n('Catalog'), Pages: pages }));
  return finish(root, add(d({ Title: title, Producer: 'mokrew authored PDF graphics specimen', CreationDate: date })), undefined, version);
}
