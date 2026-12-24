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
import { parse, sha } from './runtime.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfName: name, pdfRef: ref, pdfDict: dict, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const stream = (bytes, entries) => pdfStream(Buffer.from(bytes, 'latin1'), entries);
const group = Name => dict({ Type: name('OCG'), Name });
const page = (width, height, contents, Resources, data = {}) => dict({
  Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, width, height], Resources, Contents: ref(contents), ...data,
});
const xobjects = objects => dict({ XObject: dict(objects) });
const image = (data, entries) => pdfStream(deflateSync(data), { Type: name('XObject'), Subtype: name('Image'), ...entries });
const option = (index, layer, print) => dict({
  Image: ref(index), ...(layer ? { OC: ref(layer) } : {}), ...(print ? { DefaultForPrinting: true } : {}),
});

function publish(version, values, identifier = false) {
  const objects = values.map((value, index) => ({ ref: ref(index + 1), value }));
  const bytes = createPdfFile(objects, ref(1), undefined, version);
  if (!identifier || version === '2.0') return bytes;
  // This PDF 1.7 sample also carries the same initial and current file ID.
  const end = parse(bytes).model.xref.revisions[0].startOffset;
  const id = Buffer.from(sha(bytes.subarray(0, end)).slice(0, 32), 'hex').toString('latin1');
  return createPdfFile(objects, ref(1), undefined, version, id);
}

function catalog(title, groups, off) {
  const layers = groups.map(ref);
  const config = dict({ Name: title, BaseState: name('ON'), ...(off ? { OFF: [ref(off)] } : {}), Order: layers });
  return dict({ Type: name('Catalog'), Pages: ref(2), OCProperties: dict({ OCGs: layers, D: config }) });
}

function square(rgb, size, attributes) {
  const data = Buffer.alloc(3 * size ** 2, Buffer.from(rgb));
  return image(data, {
    Width: size, Height: size, ColorSpace: name('DeviceRGB'), BitsPerComponent: 8,
    Filter: name('FlateDecode'), ...attributes,
  });
}

export function alternateImages(version) {
  const modern = version === '2.0';
  const primary = data => square([28, 89, 144], 12, { ...data, Alternates: ref(16) });
  const names = ['A', 'B', 'C', 'D'];
  const tiles = names.map((key, i) => 'q 52 0 0 58 ' + (12 + i * 62) + ' 12 cm /' + key + ' Do Q\n');
  const resources = xobjects(Object.fromEntries(names.map((key, i) => [key, ref(i + 5)])));
  return publish(version, [
    catalog('Atlas layers', [13, 14, 15], 15),
    dict({ Type: name('Pages'), Count: 1, Kids: [ref(3)] }),
    page(262, 82, 4, resources), stream(tiles.join('')),
    primary(), primary({ OC: ref(15) }), primary({ OC: ref(14) }),
    square([28, 89, 144], 12, { Alternates: [option(12), option(11, 15)] }),
    square([17, 141, 84], 24, modern ? { OC: ref(15) } : {}),
    square([231, 162, 21], 32), square([194, 39, 66], 48), square([135, 135, 135], 20),
    group('Green survey overlay'), group('Yellow fallback overlay'), group('Hidden image gate'),
    [option(12), option(9, 13), option(10, 14), option(11, modern ? 15 : undefined, true)],
  ], true);
}

export function alternateStencils() {
  const stencil = (top, bottom, Decode = [0, 1], attributes) => image(Buffer.alloc(8, top).fill(bottom, 4), {
    Width: 8, Height: 8, ImageMask: true, BitsPerComponent: 1, Decode, Filter: name('FlateDecode'), ...attributes,
  });
  const drawing = [
    '0.9 g 0 0 195 110 re f',
    'q 72 0 0 72 12 15 cm 0.75 0.25 0.125 rg /Stencil Do Q',
    'q 72 0 0 72 105 15 cm 0.125 0.50 0.75 rg /Stencil Do Q',
  ];
  return publish('2.0', [
    catalog('Stencil versions', [10, 11]),
    dict({ Type: name('Pages'), Count: 2, Kids: [ref(3), ref(12)] }),
    page(195, 110, 4, xobjects({ Stencil: ref(5) })), stream(drawing.join('\n') + '\n'),
    stencil(15, 15, [0, 1], { Alternates: ref(6) }),
    [option(7, 10), option(8, 11), option(9, undefined, true)],
    stencil(0, 255), stencil(0, 255, [1, 0]), stencil(15, 240),
    group('Stencil upper half'), group('Stencil lower half'),
    page(88, 60, 13, dict({})), stream('0.25 g 10 12 52 35 re f\n'),
  ]);
}

const font = family => dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name(family), Encoding: name('WinAnsiEncoding') });
const form = (width, height, body, Resources = dict({})) => stream(body, {
  Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, width, height], Resources,
});
const pattern = body => stream(body, {
  Type: name('Pattern'), PatternType: 1, PaintType: 1, TilingType: 1,
  BBox: [0, 0, 8, 8], XStep: 8, YStep: 8, Resources: dict({}),
});
const shading = (space, Coords, C0, C1, extend = false) => dict({
  ShadingType: 2, ColorSpace: name(space), Coords, ...(extend ? { Extend: [true, true] } : {}),
  Function: dict({ FunctionType: 2, Domain: [0, 1], C0, C1, N: 1 }),
});

function resourceTable() {
  return dict({
    Font: dict({ Heading: ref(6), Text: ref(7), Glyph: ref(11), DeadFont: ref(8) }),
    XObject: dict({ Panel: ref(12), GlyphInk: ref(9), DeadForm: ref(13) }),
    ExtGState: dict({ PaperTone: ref(14), DeadGraphics: ref(15) }),
    ColorSpace: dict({ TilePalette: [name('Indexed'), name('DeviceRGB'), 1, String.fromCharCode(230, 90, 60, 40, 180, 210)],
      DeadSpace: name('DeviceCMYK') }),
    Pattern: dict({ Stripes: ref(18), DeadPattern: ref(19) }),
    Shading: dict({ Ruler: ref(20), DeadShade: ref(21) }),
    Properties: dict({ Plate: dict({ Lang: 'en-US' }), DeadProps: dict({ Lang: 'xx' }) }),
    ProcSet: ['PDF', 'Text', 'ImageC'].map(name),
  });
}

function resourcePage(typeface, title, ...operators) {
  return stream([
    '0.1 0.21 0.36 rg 42 644 528 101 re f', '1 1 1 rg',
    'BT /' + typeface + ' 27 Tf 1 0 0 1 65 692 Tm (Resource cleanup / ' + title + ') Tj ET',
    ...operators, '',
  ].join('\n'));
}

export function sharedResources() {
  const inherited = (number, attributes) => dict({
    Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 612, 792], Contents: ref(number), ...attributes,
  });
  return publish('1.7', [
    dict({ Type: name('Catalog'), Pages: ref(2), MokrewUnverifiedScope: ref(23) }),
    dict({ Type: name('Pages'), Resources: ref(22), Count: 3, Kids: [ref(3), ref(4), ref(5)] }),
    inherited(24), inherited(25, { Annots: [ref(17)] }), inherited(26, { Resources: ref(23) }),
    font('Helvetica'), font('Courier'), font('Times-BoldItalic'),
    form(500, 600, '0.88 0.18 0.15 rg 0 0 420 550 re f\n'),
    stream('560 0 d0\n/GlyphInk Do\n'),
    dict({ Type: name('Font'), Subtype: name('Type3'), FontBBox: [0, 0, 550, 650], FontMatrix: [.001, 0, 0, .001, 0, 0],
      CharProcs: dict({ A: ref(10) }), Encoding: dict({ Type: name('Encoding'), Differences: [65, name('A')] }),
      FirstChar: 65, LastChar: 65, Widths: [560] }),
    form(220, 65, '0.68 0.8 0.96 rg 0 0 220 65 re f\nBT /LocalFont 16 Tf 1 0 0 1 12 28 Tm (Retained form type) Tj ET\n',
      dict({ Font: dict({ LocalFont: ref(7), UnusedFormFont: ref(8) }) })),
    form(100, 80, 'q 1 0 0 rg 0 0 100 80 re f Q\n% SYNTHETIC DEAD FORM PROGRAM\n'),
    dict({ Type: name('ExtGState'), ca: .92 }), dict({ Type: name('ExtGState'), CA: .57 }),
    form(84, 33, 'q /APLiveGS gs 0.98 0.55 0.14 rg 0 0 84 33 re f Q\n',
      dict({ ExtGState: dict({ APLiveGS: ref(14), UnusedAPGraphics: ref(15) }) })),
    dict({ Type: name('Annot'), Subtype: name('Square'), Rect: [398, 146, 482, 179], F: 4,
      Contents: 'Inspection mark', AP: dict({ N: ref(16) }) }),
    pattern('0.1 0.27 0.58 rg 0 0 3 8 re f\n'), pattern('0 g 0 0 7 7 re f\n% SYNTHETIC DEAD PATTERN PROGRAM\n'),
    shading('DeviceRGB', [78, 100, 190, 100], [.1, .55, .8], [.15, .8, .88], true),
    shading('DeviceGray', [0, 0, 40, 40], [.2], [.5]),
    resourceTable(), dict({ Font: dict({ Heading: ref(6), UnverifiedFont: ref(8) }) }),
    resourcePage('Heading', 'shared scope',
      'q /PaperTone gs 0.08 0.27 0.48 rg 78 420 460 140 re f Q',
      '/Span /Plate BDC BT /Heading 14 Tf 1 0 0 1 78 362 Tm (Shared inherited page resources.) Tj ET EMC',
      'q /Pattern cs /Stripes scn 78 259 460 32 re f Q', 'q 78 118 460 44 re W n /Ruler sh Q'),
    resourcePage('Text', 'nested scopes', 'q 1 0 0 1 78 450 cm /Panel Do Q', 'BT /Glyph 70 Tf 1 0 0 1 78 323 Tm (A) Tj ET',
      'q 80 0 0 55 290 268 cm BI /W 2 /H 1 /BPC 8 /CS /TilePalette ID \x00\x01\nEI Q'),
    resourcePage('Heading', 'retained scope',
      '0.07 0.2 0.3 rg BT /Heading 16 Tf 1 0 0 1 65 527 Tm (Shared with an unverified document consumer.) Tj ET'),
  ]);
}
