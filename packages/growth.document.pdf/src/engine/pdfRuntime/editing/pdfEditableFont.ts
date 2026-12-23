import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { isDeepStrictEqual } from 'node:util';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { deflateSync } from 'node:zlib';
import { canEmbedEditablePdfFont, inspectPdfFontEmbedding } from '@mokrew/contracts/pdf-font-embedding';
import { needsPdfShaping, shapePdfText } from './pdfTextShaping.js';
import { parsePdfTrueTypeFont } from '../font/pdfTruetype.js';
import { pdfSfntTableSlice, readPdfSfntTables } from '../font/pdfTruetypeReader.js';
import { pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Ref = ReturnType<typeof pdfRef>;
type FontObject = { ref: Ref; value: PdfValue };

function postScriptName(data: Buffer, tables: ReturnType<typeof readPdfSfntTables>): string {
  const names = pdfSfntTableSlice(data, tables!, 'name');
  if (!names || names.length < 6) throw new Error('PDF font has no PostScript name table.');
  const count = names.readUInt16BE(2), storage = names.readUInt16BE(4);
  if (6 + count * 12 > names.length || storage < 6 + count * 12) throw new Error('PDF font name table is malformed.');
  const family = new Map<number,string>();
  for (let index = 0; index < count; index++) {
    const record = 6 + index * 12;
    const id=names.readUInt16BE(record + 6);
    if (![1,2,6].includes(id)) continue;
    const platform = names.readUInt16BE(record);
    const length = names.readUInt16BE(record + 8);
    const start = storage + names.readUInt16BE(record + 10);
    if (!length || start + length > names.length) continue;
    const raw = names.subarray(start, start + length);
    const name = platform === 0 || platform === 3
      ? length % 2 ? '' : Buffer.from(raw).swap16().toString('utf16le')
      : raw.toString('latin1');
    if (id===6 && /^[A-Za-z0-9_.+-]{1,127}$/u.test(name)) return name;
    if (id!==6 && !family.has(id)) family.set(id,name);
  }
  // A few editable SFNTs only define family and subfamily (name IDs 1,2).
  // Use an ASCII resource name for these. Matching also verifies the metrics.
  if (family.has(1) && family.has(2)) {
    const synthesized=(family.get(1)+'-'+family.get(2)).replaceAll(' ','');
    if (/^[A-Za-z0-9_.+-]{1,127}$/u.test(synthesized)) return synthesized;
  }
  throw new Error('PDF font has no valid PostScript name.');
}

const hex = (value: number) => value.toString(16).toUpperCase().padStart(4, '0');

type Model=ReturnType<typeof parsePdfDocumentModel>;
type FontPart='program'|'descriptor'|'glyphs'|'descendant'|'unicode'|'type0';

// Only consider the corresponding part of an existing identity-encoded font.
// The name is an index hint. Actual program bytes, descriptor, widths, CID map,
// ToUnicode and all their references must match at the level being reused.
function existingParts(model: Model, name: string) {
  const parts=new Map<FontPart, Map<string,Ref>>();
  const remember=(part:FontPart,ref:Ref)=>{
    if (!isPdfRef(ref)) return;
    const indexed=parts.get(part)??new Map<string,Ref>();
    indexed.set(ref.objectNumber+' '+ref.generationNumber,ref);
    parts.set(part,indexed);
  };
  for (const {objectNumber,generationNumber,value} of model.objects.values()) {
    const top=(value as { kind?: string })?.kind==='dict' ? (value as PdfDictValue).entries : undefined;
    if ((top?.Subtype as { value?: string })?.value!=='Type0' || (top!.BaseFont as { value?: string })?.value!==name || (top!.Encoding as { value?: string })?.value!=='Identity-H'
      || !Array.isArray(top!.DescendantFonts) || top!.DescendantFonts.length!==1) continue;
    const child=top!.DescendantFonts[0];
    const cid=(model.resolve(child) as { entries: Record<string, any> })?.entries;
    if (cid?.Subtype?.value!=='CIDFontType2' || cid.BaseFont?.value!==name) continue;
    const descriptor=(model.resolve(cid.FontDescriptor) as { entries: Record<string, any> })?.entries;
    if (descriptor?.FontName?.value!==name || !isPdfRef(descriptor.FontFile2)) continue;
    remember('program',descriptor.FontFile2);
    remember('descriptor',cid.FontDescriptor);
    remember('glyphs',cid.CIDToGIDMap);
    remember('descendant',child as Parameters<typeof remember>[1]);
    remember('unicode',top!.ToUnicode as Parameters<typeof remember>[1]);
    remember('type0',{kind:'ref',objectNumber,generationNumber});
  }
  return (part:FontPart,value: PdfValue)=>{
    const entries=parts.get(part);
    if (!entries) return;
    for (const ref of entries.values()) {
      const old=model.resolve(ref);
      if ((old as { kind: string })?.kind==='stream') {
        if (part!=='program' && part!=='glyphs' && part!=='unicode') continue;
        const next=value as ReturnType<typeof pdfStream>;
        const {Length,...dict}=(old as { dict: any }).dict.entries;
        if (typeof Length==='number' && Length!==next.data.length) continue;
        if (isDeepStrictEqual(dict,next.dict.entries) && (old as { data: any }).data.equals(next.data)) return ref;
      } else if (isDeepStrictEqual(old,value)) return ref;
    }
  };
}

function faceSignature(data:Buffer) {
  const tables=readPdfSfntTables(data);
  const os=tables && pdfSfntTableSlice(data,tables,'OS/2');
  const head=tables && pdfSfntTableSlice(data,tables,'head');
  const hhea=tables && pdfSfntTableSlice(data,tables,'hhea');
  if (!os || os.length<64 || !head || head.length<54 || !hhea || hhea.length<36)
    throw new Error('原字体或本机字体的字重和基线数据不足，已保留草稿。');
  const units=head.readUInt16BE(18);
  if (!units) throw new Error('字体单位无效。');
  return [postScriptName(data,tables).replace(/^[A-Z]{6}\+/u,''),os.readUInt16BE(4),os.readUInt16BE(6),
    os.readUInt16BE(62)&33,head.readUInt16BE(44)&3,hhea.readInt16BE(4)/units,hhea.readInt16BE(6)/units];
}

export function planPdfEditableFont(base64: string, text: string, nextRef: () => Ref, model: Model, subset?:Buffer, allowShaping=false) {
  if (typeof base64 !== 'string' || base64.length > Math.ceil(20 * 1024 * 1024 / 3) * 4) {
    throw new RangeError('PDF replacement font must be a TrueType file of at most 20 MiB.');
  }
  if (!text || text.length > 4000 || /[\p{Control}\p{Bidi_Control}\p{Zl}\p{Zp}\uD800-\uDFFF]/u.test(text)) {
    throw new Error('PDF replacement font requires up to 4,000 horizontal characters with individual glyphs.');
  }
  const complex=needsPdfShaping(text);
  if ((complex && !allowShaping) || /[^\p{Script=Latin}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Cyrillic}\p{Script=Greek}\p{Script=Common}\p{Mark}\p{Script=Arabic}\p{Script=Devanagari}\p{Script=Hebrew}\u200c\u200d]/u.test(text)) {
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
  if (subset && !isDeepStrictEqual(faceSignature(subset),faceSignature(data))) {
    throw new Error('本机字体与原字体的字族、字重、字宽或基线不匹配。请另选同款可编辑字体，已保留草稿。');
  }
  const metrics = (value: number) => Math.round(value * 1000 / font.unitsPerEm);
  const reuse=existingParts(model,family.value);
  const shaped=complex ? shapePdfText(data,text) : undefined;
  const chars = shaped?.glyphs.map(g=>g.unicode) ?? [...new Set(text)].sort((a,b)=>a.codePointAt(0)!-b.codePointAt(0)!);
  const cids = new Map<string, number>();
  const gid = Buffer.alloc((chars.length + 1) * 2);
  const widths: number[] = [];
  const mappings = chars.map((char, index) => {
    const cid = index + 1;
    const placed=shaped?.glyphs[index];
    const glyph = placed?.gid ?? font.glyphIndexForCodePoint(char.codePointAt(0)!);
    const width = glyph ? font.advanceWidth!(glyph) : null;
    if (!glyph || width === null) throw new Error('PDF replacement font has no glyph for U+' + char.codePointAt(0)!.toString(16).toUpperCase() + '.');
    gid.writeUInt16BE(glyph, cid * 2);
    if(!shaped)cids.set(char,cid);
    widths.push(placed?.advance ?? metrics(width));
    // Continuation glyphs have no extra Unicode character. Their containing
    // marked span provides the logical cluster once through ActualText.
    if(!char)return '';
    const unicode = Buffer.from(char, 'utf16le').swap16().toString('hex').toUpperCase();
    return '<' + hex(cid) + '> <' + unicode + '>';
  }).filter(Boolean);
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
  const add = (part:FontPart,value: PdfValue) => {
    const match=reuse(part,value);
    if (match) return match;
    const ref = nextRef();
    objects.push({ ref, value });
    return ref;
  };
  const embedded = add('program',pdfStream(deflateSync(data), { Filter: pdfName('FlateDecode'), Length1: data.length }));
  const descriptor = add('descriptor',pdfDict({
    Type: pdfName('FontDescriptor'), FontName: family, Flags: 4,
    FontBBox: [36, 38, 40, 42].map(offset => metrics(head.readInt16BE(offset))),
    Ascent: metrics(hhea.readInt16BE(4)), Descent: metrics(hhea.readInt16BE(6)),
    CapHeight: metrics(os2.length >= 90 && os2.readUInt16BE(0) >= 2 ? os2.readInt16BE(88) : hhea.readInt16BE(4)),
    ItalicAngle: 0, StemV: 80, FontFile2: embedded,
  }));
  const descendant = add('descendant',pdfDict({
    Type: pdfName('Font'), Subtype: pdfName('CIDFontType2'), BaseFont: family,
    CIDSystemInfo: pdfDict({ Registry: 'Adobe', Ordering: 'Identity', Supplement: 0 }),
    FontDescriptor: descriptor, W: [1, widths], CIDToGIDMap: add('glyphs',pdfStream(gid)),
  }));
  const fontRef = add('type0',pdfDict({
    Type: pdfName('Font'), Subtype: pdfName('Type0'), BaseFont: family, Encoding: pdfName('Identity-H'),
    ...(shaped ? {MokrewShaped:1} : {}),
    DescendantFonts: [descendant], ToUnicode: add('unicode',pdfStream(Buffer.from(unicode, 'ascii'))),
  }));
  const ids=shaped ? shaped.glyphs.map((_,i)=>i+1) : [...text].map(char=>cids.get(char)!);
  const advances=ids.map(id=>widths[id-1]!);
  return {
    objects, fontRef, family:family.value, advances, shaped,
    advance:advances.reduce((sum,width)=>sum+width,0),
    encoded: Buffer.from(ids.flatMap(cid=>[cid>>>8,cid&255])).toString('latin1'),
  };
}
