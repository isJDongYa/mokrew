import { deflateSync } from 'node:zlib';
import { canEmbedEditablePdfFont, inspectPdfFontEmbedding } from '@mokrew/contracts/pdf-font-embedding';
import { parsePdfTrueTypeFont } from '../font/pdfTruetype.js';
import { pdfSfntTableSlice, readPdfSfntTables } from '../font/pdfTruetypeReader.js';
import { pdfDict, pdfName, pdfRef, pdfStream } from './pdfSessionMutationValues.js';

type Ref = ReturnType<typeof pdfRef>;
type FontObject = { ref: Ref; value: unknown };

function postScriptName(data: Buffer, tables: ReturnType<typeof readPdfSfntTables>): string {
  const names = pdfSfntTableSlice(data, tables, 'name');
  if (!names || names.length < 6) throw new Error('PDF font has no PostScript name table.');
  const count = names.readUInt16BE(2), storage = names.readUInt16BE(4);
  if (6 + count * 12 > names.length || storage < 6 + count * 12) throw new Error('PDF font name table is malformed.');
  for (let index = 0; index < count; index++) {
    const record = 6 + index * 12;
    if (names.readUInt16BE(record + 6) !== 6) continue;
    const platform = names.readUInt16BE(record);
    const length = names.readUInt16BE(record + 8);
    const start = storage + names.readUInt16BE(record + 10);
    if (!length || start + length > names.length) continue;
    const raw = names.subarray(start, start + length);
    const name = platform === 0 || platform === 3
      ? length % 2 ? '' : Buffer.from(raw).swap16().toString('utf16le')
      : raw.toString('latin1');
    if (/^[A-Za-z0-9_.+-]{1,127}$/u.test(name)) return name;
  }
  throw new Error('PDF font has no valid PostScript name.');
}

const hex = (value: number) => value.toString(16).toUpperCase().padStart(4, '0');

export function planPdfEditableFont(base64: string, text: string, nextRef: () => Ref) {
  if (typeof base64 !== 'string' || base64.length > Math.ceil(20 * 1024 * 1024 / 3) * 4) {
    throw new RangeError('PDF replacement font must be a TrueType file of at most 20 MiB.');
  }
  if (!text || text.length > 4000 || /[\p{Control}\p{Mark}\p{Bidi_Control}\uD800-\uDFFF]/u.test(text)) {
    throw new Error('PDF replacement font requires up to 4,000 horizontal characters with individual glyphs.');
  }
  // Native cmap placement here does not perform complex script shaping.
  if (/[^\p{Script=Latin}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Cyrillic}\p{Script=Greek}\p{Script=Common}]/u.test(text)) {
    throw new Error('PDF replacement font does not support complex text shaping.');
  }
  const data = Buffer.from(base64, 'base64');
  const permission = inspectPdfFontEmbedding(data);
  if (!canEmbedEditablePdfFont(permission)) throw new Error('PDF font does not permit editable embedding (' + permission + ').');
  const font = parsePdfTrueTypeFont(data);
  const tables = readPdfSfntTables(data);
  const head = tables && pdfSfntTableSlice(data, tables, 'head');
  const os2 = tables && pdfSfntTableSlice(data, tables, 'OS/2');
  const hhea = tables && pdfSfntTableSlice(data, tables, 'hhea');
  if (!font || !head || head.length < 54 || !hhea || hhea.length < 36 || !os2) throw new Error('PDF font metrics are incomplete.');
  const family = pdfName(postScriptName(data, tables));
  const metrics = (value: number) => Math.round(value * 1000 / font.unitsPerEm);
  const chars = [...new Set(text)];
  const cids = new Map<string, number>();
  const gid = Buffer.alloc((chars.length + 1) * 2);
  const widths: number[] = [];
  const mappings = chars.map((char, index) => {
    const cid = index + 1;
    const glyph = font.glyphIndexForCodePoint(char.codePointAt(0)!);
    const width = glyph ? font.advanceWidth(glyph) : null;
    if (!glyph || width === null) throw new Error('PDF replacement font has no glyph for U+' + char.codePointAt(0)!.toString(16).toUpperCase() + '.');
    gid.writeUInt16BE(glyph, cid * 2);
    cids.set(char, cid);
    widths.push(metrics(width));
    const unicode = Buffer.from(char, 'utf16le').swap16().toString('hex').toUpperCase();
    return '<' + hex(cid) + '> <' + unicode + '>';
  });
  const blocks: string[] = [];
  for (let from = 0; from < mappings.length; from += 100) {
    const chunk = mappings.slice(from, from + 100);
    blocks.push(chunk.length + ' beginbfchar', ...chunk, 'endbfchar');
  }
  const unicode = ['/CIDInit /ProcSet findresource begin','12 dict begin','begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /MokrewUnicode def','/CMapType 2 def','1 begincodespacerange','<0000> <FFFF>','endcodespacerange',
    ...blocks,'endcmap','CMapName currentdict /CMap defineresource pop','end','end',''].join('\n');
  const objects: FontObject[] = [];
  const add = (value: unknown) => {
    const ref = nextRef();
    objects.push({ ref, value });
    return ref;
  };
  const embedded = add(pdfStream(deflateSync(data), { Filter: pdfName('FlateDecode'), Length1: data.length }));
  const descriptor = add(pdfDict({
    Type: pdfName('FontDescriptor'), FontName: family, Flags: 4,
    FontBBox: [36, 38, 40, 42].map(offset => metrics(head.readInt16BE(offset))),
    Ascent: metrics(hhea.readInt16BE(4)), Descent: metrics(hhea.readInt16BE(6)),
    CapHeight: metrics(os2.length >= 90 && os2.readUInt16BE(0) >= 2 ? os2.readInt16BE(88) : hhea.readInt16BE(4)),
    ItalicAngle: 0, StemV: 80, FontFile2: embedded,
  }));
  const descendant = add(pdfDict({
    Type: pdfName('Font'), Subtype: pdfName('CIDFontType2'), BaseFont: family,
    CIDSystemInfo: pdfDict({ Registry: 'Adobe', Ordering: 'Identity', Supplement: 0 }),
    FontDescriptor: descriptor, W: [1, widths], CIDToGIDMap: add(pdfStream(gid)),
  }));
  const fontRef = add(pdfDict({
    Type: pdfName('Font'), Subtype: pdfName('Type0'), BaseFont: family, Encoding: pdfName('Identity-H'),
    DescendantFonts: [descendant], ToUnicode: add(pdfStream(Buffer.from(unicode, 'ascii'))),
  }));
  return {
    objects, fontRef, advance:[...text].reduce((sum,char)=>sum+widths[cids.get(char)!-1]!,0),
    encoded: Buffer.from([...text].flatMap(char => {
      const cid = cids.get(char)!;
      return [cid >>> 8, cid & 255];
    })).toString('latin1'),
  };
}
