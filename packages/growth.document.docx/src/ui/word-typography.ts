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
import { object, itemAt, records, optionalField } from '@mokrew/contracts/field-values';
import { wordLigatureSettings } from '@mokrew/docx-shared/open-type';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { isGenericOfficeFont, officeFontAvailable, officeFontFamily, readOfficeTypography,
  type OfficeTypography, type FontFields, type FontAsset } from '@mokrew/document/ui/office-typography';

// Unicode equivalents of the alphabet positions in Adobe Symbol encoding.
const symbolUppercase = 'ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ';
const symbolLowercase = 'αβχδεφγηιϕκλμνοπθρστυϖωξψζ';
const symbolOperators = new Map([[0x22, '∀'], [0x24, '∃'], [0x27, '∋'], [0x2a, '∗'], [0x2d, '−'],
  [0x40, '≅'], [0x5c, '∴'], [0x5e, '⊥'], [0x7e, '∼'], [0xa5, '∞'], [0xb4, '×'], [0xb7, '•'],
  [0xb8, '÷'], [0xb9, '≠'], [0xba, '≡'], [0xbb, '≈'], [0xd6, '√'], [0xe5, '∑'], [0xf2, '∫']]);

// Both w:sym and w:lvlText can contain legacy Symbol private-use code
// points. Convert only for display, keeping the original OOXML value intact.
export function wordSymbolGlyph(family: unknown, codePoint: unknown): string | undefined {
  if(typeof family==='string' && family.toLowerCase()==='wingdings 2' && typeof codePoint==='number'){
    const slot=codePoint>=0xf000&&codePoint<=0xf0ff?codePoint-0xf000:codePoint;
    return slot===0xa3?'☐':slot===0x52?'☑':slot===0x51?'☒':undefined;
  }
  if (typeof family !== 'string' || family.toLowerCase() !== 'symbol'
    || typeof codePoint !== 'number' || codePoint < 0xf020 || codePoint > 0xf0ff) return;
  const slot = codePoint - 0xf000;
  return symbolUppercase[slot - 0x41] ?? symbolLowercase[slot - 0x61] ?? symbolOperators.get(slot);
}

// Preserve each source sign. A generated ideographic space supplies the advance
// for hanging punctuation. WBR relaxes the break without splitting Latin words.
export function paintWordPunctuation(paragraph:HTMLElement, hang:boolean, trim:boolean, loose:boolean) {
  if (hang && CSS.supports('hanging-punctuation','allow-end')) {
    paragraph.style.setProperty('hanging-punctuation','allow-end');
    hang=false;
  }
  const signs=/([、。，．）】」』》〉〕（【「『《〈〔])/u;
  if (!(hang||trim||loose) || !signs.test(paragraph.textContent??'')) return;
  const walker=document.createTreeWalker(paragraph,NodeFilter.SHOW_TEXT);
  const sources:Text[]=[];
  while (walker.nextNode()) {
    const node=walker.currentNode;
    if(!(node instanceof Text))continue;
    if (signs.test(node.data)
      && !node.parentElement?.closest('button,rt,ruby,math,[hidden],[aria-hidden="true"],[data-word-inline-length]')) sources.push(node);
  }
  for (const node of sources) {
    const fragment=document.createDocumentFragment();
    for (const part of node.data.split(signs)) {
      if (!part) continue;
      if (!signs.test(part)) {fragment.append(part);continue}
      const opening='（【「『《〈〔'.includes(part);
      if (loose && !opening && !hang) fragment.append(document.createElement('wbr'));
      if (opening ? trim : hang) {
        const mark=document.createElement('span');
        mark.className=opening?'word-leading-punctuation':'word-hanging-punctuation';
        mark.textContent=part;
        fragment.append(mark);
      } else fragment.append(part);
      if (loose && opening) fragment.append(document.createElement('wbr'));
    }
    node.replaceWith(fragment);
  }
}

// Some desktop engines support only the combined CSS setting. In that case add
// spacing at each requested script boundary without changing any source characters.
export function paintWordAutospace(paragraph:HTMLElement, latin:boolean, numbers:boolean) {
  const setting=[latin && 'ideograph-alpha',numbers && 'ideograph-numeric'].filter(Boolean).join(' ');
  if (setting && CSS.supports('text-autospace',setting)) {
    paragraph.style.setProperty('text-autospace',setting);
    return;
  }
  paragraph.style.setProperty('text-autospace','no-autospace');
  if (!setting) return;
  let previous='';
  function visit(node:Node) {
    if (node instanceof Element && node.matches('br,button,rt,ruby,math,[hidden],[aria-hidden="true"],[data-word-inline-length]')) {
      previous='';
      return;
    }
    if (!(node instanceof Text)) {
      for (const child of [...node.childNodes]) visit(child);
      return;
    }
    const value=node.data;
    let start=0;
    let output:DocumentFragment|undefined;
    for (const {segment,index} of graphemes.segment(value)) {
      const kind=/^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(segment)?'east':
        latin && /^\p{Script=Latin}/u.test(segment)?'latin':numbers && /^[0-9]/u.test(segment)?'number':'';
      if (kind && previous && (kind==='east')!==(previous==='east')) {
        output??=document.createDocumentFragment();
        if (index>start) output.append(value.slice(start,index));
        const item=document.createElement('span');
        item.dataset.wordAutospace=kind==='east'?previous:kind;
        item.style.marginInlineStart='.125em';
        item.textContent=segment;
        output.append(item);
        start=index+segment.length;
      }
      previous=kind;
    }
    if (output) {
      if (start<value.length) output.append(value.slice(start));
      node.replaceWith(output);
    }
  }
  visit(paragraph);
}

export function paintWordEmphasis(node: HTMLElement, mark: unknown) {
  const style = mark === 'circle' ? 'open circle' : mark === 'comma' ? 'filled sesame'
    : mark === 'dot' || mark === 'underDot' ? 'filled dot' : 'none';
  node.style.textEmphasisStyle = style;
  node.style.textEmphasisPosition = mark === 'underDot' ? 'under right' : 'over right';
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
type WordFontRole = 'ascii' | 'highAnsi' | 'eastAsia' | 'complex';

const complexScripts = /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Devanagari}\p{Script=Thai}]/u;
const eastAsianScripts = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\p{Script=Yi}\u2F00-\u33FF\uFE30-\uFE6F\uFF00-\uFFEF]/u;
const eastAsianHint = /[\u00A1\u00A4\u00A7\u00A8\u00AA\u00AD\u00AF\u00B0-\u00B4\u00B6-\u00BA\u00BC-\u00BF\u00D7\u00F7\u02B0-\u04FF\u2000-\u27BF\u2E80-\u2EFF\uE000-\uF8FF\uFB00-\uFB1C]/u;
const eastAsianChinese = /[\u00E0-\u00E1\u00E8-\u00EA\u00EC-\u00ED\u00F2-\u00F3\u00F9-\u00FA\u00FC\u0100-\u02AF\u1E00-\u1EFF]/u;

function wordFontRole(value: string, run: FontFields, previous: WordFontRole): WordFontRole {
  if (run.complexScript === true || run.rightToLeft === true) return 'complex';
  const point = value.codePointAt(0);
  if (point === undefined) return previous;
  const character = String.fromCodePoint(point);
  if (/^[\p{Mark}\u200C\u200D]$/u.test(character)) return previous;
  if (point < 0x80) return 'ascii';
  if (complexScripts.test(character)) return 'complex';
  if (eastAsianScripts.test(character)) return 'eastAsia';
  // ISO/IEC 29500-1:2026 §17.18.41 adds a complex-script preference
  // for ambiguous signs. A font hint does not override an unambiguous script.
  if (run.fontHint === 'cs' && eastAsianHint.test(character) && /\p{Script=Common}/u.test(character)) return 'complex';
  if (run.fontHint === 'eastAsia' && (eastAsianHint.test(character)
    || /^zh(?:-|$)/iu.test(String(run.language ?? '')) && eastAsianChinese.test(character))) return 'eastAsia';
  return 'highAnsi';
}

function wordRoleFamily(run: FontFields, role: WordFontRole) {
  const eastAsiaFont = typeof run.eastAsiaFont === 'string' && run.eastAsiaFont.toLowerCase() === 'times new roman'
    && run.asciiFont && run.asciiFont === run.highAnsiFont ? run.asciiFont : run.eastAsiaFont;
  return role === 'complex' ? run.complexScriptFont : role === 'eastAsia' ? eastAsiaFont
    : role === 'ascii' ? run.asciiFont : run.highAnsiFont;
}

// Use the same script selection as the page. Spaces between Chinese words
// do not switch the font box to the Latin face. A mixed-script run keeps
// the declared base family unless all its characters resolve identically.
export function wordRangeFamily(run: FontFields, text: string) {
  const fallback = run.fontFamily;
  if (!text || !run.eastAsiaFont && !run.asciiFont && !run.highAnsiFont && !run.complexScriptFont) return fallback;
  let previous: WordFontRole = 'ascii';
  let family: unknown;
  for (const char of text) {
    if (/\s/u.test(char)) continue;
    const role = wordFontRole(char, run, previous);
    const next = wordRoleFamily(run, role) ?? fallback;
    if (family !== undefined && family !== next) return fallback;
    family = next;
    previous = role;
  }
  return family ?? fallback;
}

export function paintWordRunFonts(span: HTMLElement, run: FontFields, typography?: OfficeTypography): void {
  if (run.openType && typeof run.openType==='object') {
    const settings=wordLigatureSettings(object(run.openType).ligatures,run.openTypeEnabled===true);
    if (settings) span.style.fontFeatureSettings=settings;
  }
  if (typeof run.kerning==='number') {
    const size=Number(run.fontSize ?? run.fontSizePt);
    span.style.fontKerning=run.kerning>0 && size>=run.kerning ? 'normal' : 'none';
  }
  const value = span.textContent ?? '';
  const baseFamily = typeof run.fontFamily === 'string' ? run.fontFamily : '';
  const baseLanguage = typeof run.language === 'string' ? run.language : '';
  const symbol = run.symbol && typeof run.symbol === 'object' ? object(run.symbol) : undefined;
  const set = (element: HTMLElement, family: unknown, language: unknown, complex = false) => {
    if (typeof family === 'string' && family) {
      element.style.fontFamily = officeFontFamily(family, typography);
      element.dataset.wordDeclaredFont = family;
      const revision=typography&&measurements.get(typography)?.epochs.get(family);
      if(revision)element.dataset.wordFontRevision=String(revision);
      if (!span.hidden && element.textContent?.trim() && !isGenericOfficeFont(family)) typography?.used.add(family);
    }
    if (typeof language === 'string' && language) element.lang = language;
    if (!complex) return;
    if (typeof run.complexScriptFontSize === 'number') {
      const raised=run.verticalAlign==='superscript'||run.verticalAlign==='subscript';
      element.style.fontSize = run.complexScriptFontSize * (raised ? .75 : 1) + 'pt';
    }
    if (typeof run.complexBold === 'boolean') element.style.fontWeight = run.complexBold ? 'bold' : 'normal';
    if (typeof run.complexItalic === 'boolean') element.style.fontStyle = run.complexItalic ? 'italic' : 'normal';
  };
  if (symbol) {
    const glyph = wordSymbolGlyph(symbol.fontFamily, symbol.codePoint);
    if (glyph) span.textContent = glyph;
    set(span, symbol.fontFamily, baseLanguage);
    return;
  }
  set(span, baseFamily, baseLanguage);
  const groups: Array<{ text: string; role: WordFontRole }> = [];
  let previous: WordFontRole = 'ascii';
  for (const { segment } of graphemes.segment(value)) {
    const role = wordFontRole(segment, run, previous);
    const last = groups.at(-1);
    if (last?.role === role) last.text += segment;
    else groups.push({ text: segment, role });
    previous = role;
  }
  const selected = groups.map(group => ({ ...group,
    family: wordRoleFamily(run, group.role) ?? baseFamily,
    language: (group.role === 'complex' ? run.bidiLanguage : group.role === 'eastAsia' ? run.eastAsiaLanguage : undefined) ?? baseLanguage,
  }));
  if (selected.length === 1) {
    const selection = itemAt(selected, 0);
    span.dataset.wordFontRole=selection.role;
    set(span, selection.family, selection.language, selection.role === 'complex');
  } else if (selected.some(group => group.family !== baseFamily || group.language !== baseLanguage || group.role === 'complex')) {
    span.replaceChildren(...selected.map(group => {
      const segment = span.ownerDocument.createElement('span');
      segment.textContent = group.text;
      segment.dataset.wordFontRole = group.role;
      set(segment, group.family, group.language, group.role === 'complex');
      return segment;
    }));
  }
}

export async function readWordTypography(fonts:readonly FontFields[],read:(resource:string)=>Promise<FontAsset>,previous?:OfficeTypography){
  const key=JSON.stringify(fonts);
  const versioned=fonts.every(f=>records(f.embeddings).every(v=>v.sha256));
  if(versioned && previous?.fontKey===key && !previous.failedFaces?.length)return previous;
  const result=await readOfficeTypography(fonts,read,'Word');
  if(versioned)result.fontKey=key;
  return result;
}

// Legacy East Asian auto spacing in table cells treats an ideographic
// line as 1.30 em. Arial Unicode MS also contributes the face's full
// ascent and descent. Use the selected face for single and multiple spacing.
// Resolve the actual local face once, in em units, before CSS zoom.
const tableLineMetrics=new WeakMap<OfficeTypography,Map<string,number>>();
export function wordTableIdeographicLine(run:FontFields,typography?:OfficeTypography) {
  if (!typography || typeof run.eastAsiaFont!=='string' || typeof run.fontSize!=='number'
      || typeof run.text!=='string' || !/\p{Script=Han}/u.test(run.text)) return;
  const name=run.eastAsiaFont.toLowerCase();
  if ((name!=='arial unicode ms' && name!=='pingfang sc') || typography.embedded.has(name)) return;
  let metrics=tableLineMetrics.get(typography);
  if (!metrics) tableLineMetrics.set(typography,metrics=new Map<string, number>());
  let height=metrics.get(name);
  if (height===undefined) {
    if (!officeFontAvailable(name,typography.availability)) return;
    const ctx=document.createElement('canvas').getContext('2d');
    if (!ctx) return;
    ctx.font='2048px '+officeFontFamily(name,typography);
    const sample=ctx.measureText('中');
    const natural=(sample.fontBoundingBoxAscent+sample.fontBoundingBoxDescent)/2048;
    // PingFang SC includes 0.10 em of extra line gap in its native 1.40 em box.
    height=name==='arial unicode ms' ? natural*1.30 : natural-.10;
    if (!Number.isFinite(height) || natural<1 || natural>2) return;
    metrics.set(name,height);
  }
  return height*run.fontSize;
}

export function wordFontReplacement(name: string, typography?: OfficeTypography): string {
  const available = typography?.availability ?? new Map<string,boolean>();
  const families = officeFontFamily(name, typography).split(',').map(family => family.trim().replace(/^["']|["']$/gu, ''));
  return families.find(family => family.toLowerCase() !== name.toLowerCase() && officeFontAvailable(family, available)) ?? 'sans-serif';
}

// Snapshot actual local metrics as well as the requested family. A late
// font activation can change line breaks without a document revision.
const measurements=new WeakMap<OfficeTypography,{count:number; id:string; signatures:Map<string,string>; epochs:Map<string,number>}>();
export function wordFontMetricsId(typography?:OfficeTypography, refresh=false) {
  if(!typography)return '';
  const previous=measurements.get(typography);
  if (!refresh && previous?.count===typography.used.size)return previous.id;
  const ctx=document.createElement('canvas').getContext('2d');
  if(!ctx)return '';
  // Font programs can differ while all the probe glyphs have identical
  // metrics. Include the immutable source identities supplied by the parser.
  const keys:unknown[]=[typography.fontKey??typography.parts, typography.failedFaces];
  const signatures=new Map<string,string>();
  const epochs=new Map(previous?.epochs);
  for(const name of Array.from(typography.used).sort()) {
    const probes: (string | number)[][]=[];
    for(const variant of ['normal','bold','italic','italic bold']){
      ctx.font=variant+' 32px '+officeFontFamily(name,typography);
      const m=ctx.measureText('Mwi1文、𠮷あ한عא∫👩‍💻');
      const symbol=ctx.measureText('\uf041');
      probes.push([variant,m.width,m.actualBoundingBoxAscent,m.actualBoundingBoxDescent,
        symbol.width,symbol.actualBoundingBoxAscent,symbol.actualBoundingBoxDescent]);
    }
    const signature=JSON.stringify(probes);
    if(previous?.signatures.has(name)&&previous.signatures.get(name)!==signature)epochs.set(name,(epochs.get(name)??0)+1);
    signatures.set(name,signature);
    keys.push([name,signature]);
  }
  const id=sha256Hex(JSON.stringify(keys));
  if (refresh && previous?.id!==id) tableLineMetrics.delete(typography);
  measurements.set(typography,{count:typography.used.size,id,signatures,epochs});
  return id;
}

export function missingWordFonts(typography: OfficeTypography | undefined): string[] {
  if (!typography?.used.size) return [];
  const ignored = new Set<string>();
  const missing: string[] = [];
  for (const name of typography.used) {
    const key = name.toLowerCase().trim();
    if (!key || ignored.has(key) || typography.embedded.has(key)) continue;
    ignored.add(key);
    if (!officeFontAvailable(name,typography.availability)) missing.push(name);
  }
  return missing.sort((a,b) => a.localeCompare(b));
}

export function wordFontStatus(root: HTMLElement, typography?: OfficeTypography) {
  return {
    missing: missingWordFonts(typography),
    ...optionalField('failed', typography?.failedFaces),
    replacement(name: string) {
      const target = root.querySelector<HTMLElement>('[data-word-declared-font="' + CSS.escape(name) + '" i]');
      if (!target?.closest('[data-paragraph]')) return;
      return {
        label: wordFontReplacement(name, typography),
        reveal() {
          target.scrollIntoView({ block: 'center', inline: 'nearest' });
          const range = root.ownerDocument.createRange();
          range.selectNodeContents(target);
          const selection = root.ownerDocument.getSelection();
          selection?.removeAllRanges();
          selection?.addRange(range);
        },
      };
    },
  };
}
