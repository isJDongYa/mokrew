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
import assert from 'node:assert/strict';
import { dict as d, name as n } from './model-file.mjs';
import { engine, parse, sample, sha } from './runtime.mjs';

const { pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const { parsePdfTrueTypeFont } = await engine('font/pdfTruetype');
const { pdfSfntTableSlice, readPdfSfntTables } = await engine('font/pdfTruetypeReader');
const { buildPdfEncodingMaps } = await engine('font/pdfEncodingMaps');
const { pdfGlyphWidth } = await engine('font/pdfFontMetrics');

export const proportional = { Leading: 120, AvgWidth: 600, MaxWidth: 600, MissingWidth: 600 };
export const metrics = { Leading: 125, StemH: 82, AvgWidth: 650 };
export const panose = [0, 0, 2, 0, 5, 0, 0, 0, 0, 0, 0, 0];
export const offsets = [100, [-840, 300, 710, -650, 325, 710]];
const style = data => d({ Panose: { kind: 'hex-bytes', data } });
const font = (subtype, BaseFont) => ({ Type: n('Font'), Subtype: n(subtype), BaseFont });

function caption(add) {
  const face = { ...font('Type1', n('Helvetica')), Encoding: n('WinAnsiEncoding') };
  const { glyphNames } = buildPdfEncodingMaps(new Map(), d(face));
  const description = { displayName: 'Helvetica', subtype: 'Type1', encodingGlyphNames: glyphNames,
    firstChar: 32, widths: [], cidWidths: new Map(), defaultWidth: 0 };
  const Widths = Array.from({ length: 95 }, (_, i) => pdfGlyphWidth(description, i + 32, String.fromCharCode(i + 32)));
  const FontDescriptor = add(d({ Type: n('FontDescriptor'), FontName: face.BaseFont, Flags: 32,
    FontBBox: [-166, -225, 1000, 931], ItalicAngle: 0, Ascent: 718, Descent: -207, CapHeight: 718, StemV: 88 }));
  return add(d({ ...face, FirstChar: 32, LastChar: 126, Widths, FontDescriptor }));
}

const unicode = [
  '/CIDInit /ProcSet findresource begin', '12 dict begin begincmap',
  '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
  '/CMapName /EchoAtlasJapan1UTF16 def /CMapType 2 def',
  '1 begincodespacerange <0000> <FFFF> endcodespacerange',
  '2 beginbfchar <0022> <0041> <0023> <0042> endbfchar',
  'endcmap CMapName currentdict /CMap defineresource pop end end',
].join('\n');

export function fontBook() {
  const values = [null, null], Kids = [], inputs = {};
  const add = value => ref(values.push(value));
  const stream = (data, entries = {}) => add(pdfStream(Buffer.from(data), entries));
  const Caption = caption(add);
  function page(text, F, art) {
    const Contents = stream('1 g 0 0 420 280 re f 0 g BT /Caption 13 Tf 30 245 Td (' + text + ') Tj ET\n' + art);
    Kids.push(add(d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 420, 280],
      Resources: d({ Font: d({ F, Caption }) }), Contents })));
  }
  function donor(file) {
    const bytes = sample(file), { model } = parse(bytes);
    inputs[file] = sha(bytes);
    // Allocate each indirect font dependency once per originating document.
    const mapping = new Map();
    function copy(value) {
      if (Array.isArray(value)) return value.map(copy);
      if (value?.kind === 'dict') return d(Object.fromEntries(Object.entries(value.entries).map(([k, v]) => [k, copy(v)])));
      if (value?.kind === 'stream') return { ...value, dict: copy(value.dict) };
      if (value?.kind !== 'ref') return value;
      const key = value.objectNumber + ':' + value.generationNumber;
      if (mapping.has(key)) return mapping.get(key);
      const pointer = add(null);
      mapping.set(key, pointer);
      values[pointer.objectNumber - 1] = copy(model.resolve(value));
      return pointer;
    }
    return { fields: pointer => model.resolve(pointer).entries, copy, data: pointer => decode(model.objects, model.resolve(pointer)),
      lengths: pointer => model.resolve(pointer).dict.entries };
  }

  const tt = donor('pdf-60-native-cid-vertical-and-cff-fonts.pdf');
  const { FontFile2, ...base } = tt.fields(ref(11));
  const bytes = tt.data(FontFile2), program = parsePdfTrueTypeFont(bytes);
  const os = pdfSfntTableSlice(bytes, readPdfSfntTables(bytes), 'OS/2');
  assert.ok(program && os);
  const glyphs = [65, 66].map(code => program.glyphIndexForCodePoint(code));
  const Widths = glyphs.map(id => Math.round(1000 * program.advanceWidth(id) / program.unitsPerEm));
  assert.ok(Widths.every(width => width > 0));
  const open = stream(bytes, { Subtype: n('OpenType'), Length1: bytes.length });
  const simple = add(d({ ...font('TrueType', base.FontName), FirstChar: 65, LastChar: 66, Widths,
    FontDescriptor: add(d({ ...base, Flags: 32, Leading: 125, FontFile3: open })), Encoding: n('WinAnsiEncoding') }));
  page('OpenType TrueType outlines', simple, '0 g BT /F 62 Tf 50 140 Td (AB) Tj ET');

  function vertical(source, pointer, descriptor, child, parent) {
    const top = source.fields(pointer);
    const sub = source.fields(top.DescendantFonts[0]);
    const FontDescriptor = add(d(descriptor(source.fields(sub.FontDescriptor))));
    const cid = add(d({ ...source.copy(d(sub)).entries, FontDescriptor, ...child }));
    const face = add(d({ ...source.copy(d(top)).entries, ...parent, DescendantFonts: [cid] }));
    return { face, cid };
  }
  const verticalTT = vertical(tt, ref(7), () => ({ ...base, FontFile2: tt.copy(FontFile2),
    StemH: 72, Lang: n('en'), Style: style(os.subarray(30, 42)) }));
  page('TrueType CID vertical metrics', verticalTT.face, '0 g BT /F 39 Tf 100 208 Td <4181018102> Tj ET');

  const cff = donor('arlington-stream-families/pdf17-cid-keyed-cff-font-file.pdf');
  const verticalCFF = vertical(cff, ref(11), original => ({ ...original, ...metrics,
    FontFile3: stream(cff.data(original.FontFile3), { Subtype: n('CIDFontType0C') }), Style: style(Buffer.from(panose)), Lang: n('en') }),
    { W: [100, [650, 650]], DW2: [880, -1000], W2: offsets }, { Encoding: n('Identity-V') });
  page('CID keyed CFF and W2 offsets', verticalCFF.face, '.1 .39 .68 rg BT /F 62 Tf 100 190 Td <00640065> Tj ET');

  const type1 = donor('arlington-stream-families/pdf17-type1-font-program-stream.pdf');
  const original = type1.fields(ref(5)), descriptor = type1.fields(original.FontDescriptor);
  const { Length1, Length2, Length3 } = type1.lengths(descriptor.FontFile);
  const FontFile = stream(type1.data(descriptor.FontFile), { Length1, Length2, Length3 });
  const FontDescriptor = add(d({ ...descriptor, Leading: 118, FontFile }));
  const classic = add(d({ ...type1.copy(d(original)).entries, FontDescriptor }));
  page('Type 1 program and leading', classic, '0 g BT /F 49 Tf 48 135 Td (TYPE ONE) Tj ET');

  const map = Buffer.alloc(72);
  glyphs.forEach((glyph, i) => map.writeUInt16BE(glyph, 2 * (i + 34)));
  const { FontName, ...defaults } = base;
  const Proportional = add(d({ ...defaults, FontName: n(FontName.value + '-Proportional'), ...proportional }));
  const subset = add(d({ ...base, FontFile2: tt.copy(FontFile2), FD: d({ Proportional }) }));
  const japanese = add(d({ ...font('CIDFontType2', FontName), CIDSystemInfo: d({ Registry: 'Adobe', Ordering: 'Japan1', Supplement: 0 }),
    FontDescriptor: subset, CIDToGIDMap: stream(map), DW: 600, W: [34, Widths] }));
  const classes = add(d({ ...font('Type0', FontName), Encoding: n('Identity-H'), DescendantFonts: [japanese], ToUnicode: stream(unicode) }));
  page('Adobe Japan1 proportional glyph metrics', classes, '0 g BT /F 62 Tf 50 140 Td <00220023> Tj ET');

  values[0] = d({ Type: n('Catalog'), Pages: ref(2) });
  values[1] = d({ Type: n('Pages'), Count: Kids.length, Kids });
  const info = add(d({ Title: 'Embedded font coverage atlas' }));
  const pdf = createPdfFile(values.map((value, i) => ({ ref: ref(i + 1), value })), ref(1), info, '2.0');
  return { pdf, inputs, cid: verticalCFF.cid };
}
