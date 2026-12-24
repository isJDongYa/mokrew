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
import { omitUndefined, optionalField, itemAt } from '@mokrew/contracts/field-values';
import { fitMeasurement, measuredFit, jointAdvance, jointGrowthHeight, jointLineHeight } from '../compatibility/textFit.js';
import type { FitProfile } from '../compatibility/profiles.js';
import { solvePptxTextFit } from '@mokrew/pptx-shared/pptx-text-fit';
import { visualPositions, shapedClusters } from './shapedText.js';
import type { DrawingFrame } from '@mokrew/pptx-shared/drawing-frame';
import type { SKRSContext2D } from '@napi-rs/canvas';
import { drawMath, layoutMath } from './mathLayout.js';
import { effectivePptxRun } from '../ast/textCascade.js';
import { effectivePptxBodyProperties } from '../ast/textBody.js';
import { pptxGraphemes as graphemes } from '../ast/textBoundaries.js';
import { coversText } from './fontCoverage.js';
import type { PageFonts } from './pageFonts.js';
import { corners, envelope } from '../ast/frameGeometry.js';
import type { PresentationDrawing, PresentationCell, PresentationTheme } from '../presentationTypes.js';
import type { PresentationRun, PresentationParagraph, PresentationCharacterStyle as Style } from '../presentation/drawingModel.js';

const eastAsian = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff00-\uffef]/u;
const complex = /[\p{Script=Arabic}\p{Script=Hebrew}]/u;
// A theme collection can omit ea/cs and instead list script-specific
// typefaces. Use the same major/minor collection before falling back to Latin.
function scriptFor(text: string, language: string) {
  if (/\p{Script=Hiragana}|\p{Script=Katakana}/u.test(text)) return 'Jpan';
  if (/\p{Script=Hangul}/u.test(text)) return 'Hang';
  if (/\p{Script=Arabic}/u.test(text)) return 'Arab';
  if (/\p{Script=Hebrew}/u.test(text)) return 'Hebr';
  if (!eastAsian.test(text)) return;
  if (/^ja\b/iu.test(language)) return 'Jpan';
  if (/^ko\b/iu.test(language)) return 'Hang';
  return /^zh[-_](TW|HK|MO|Hant)\b/iu.test(language) ? 'Hant' : 'Hans';
}

export const EMU = 12700;
type Body = NonNullable<PresentationDrawing['textBody']>;
export type RenderCell = PresentationCell & { styleText?: Style; vertical?:string; anchor?:string };
type Face = NonNullable<ReturnType<PageFonts['resolve']>>;
type LayoutFont = {
  requested:string; family:string; role:string; script?:string; token:string; fallback:boolean; size:number;
  originalSize:number; variant:string; shift:number; tracking:number; kerning:string; source:'embedded'|'system';
  unroundedSize?:number; reason?:string; coverage:string; encoding?:string; digest?:string; face?:number;
  actualWeight?:number; actualItalic?:boolean; resourceId?:string; access?:Face['access'];
};
type FitAttempt = {
  scale:number; reduction:number; lineCount:number; maxWidth:number; usedHeight:number; lineEnds:number[];
  baselines:number[]; columns:number[]; fits:boolean; excessWidth:number; excessHeight:number;
};
type Equation = {
  id?:string; start:number; end:number; baseline:Point[];
  glyphs:{role:string;polygon:Point[]}[]; rules:{kind:string;polygon:Point[]}[];
};
export type Point = { x: number; y: number };
export type Frame = { x: number; y: number; width: number; height: number };
export type LayoutPage = { fitProfile?:FitProfile; frame:DrawingFrame; width: number; height: number; sx: number; sy: number; theme: PresentationTheme; remaining: number; typefaces: PageFonts };
type Piece = { pictureBullet?:string; math?: ReturnType<typeof layoutMath>; mathId?: string; text: string; start: number; end: number; font: string; size: number; color: string; width: number;
  shift: number; tracking: number; kerning: 'none' | 'normal' | 'auto'; index: number; gap?: number;
  ascent: number; descent: number; rtl: boolean; underline: boolean; strike: boolean };
type Line = { fontAlignment?:string; natural:number; column: number; prefix?: Piece; indent: number; pieces: Piece[]; x: number; y: number; height: number; width: number; ascent: number; paragraph: number; rtl: boolean };
type Glyph = { start: number; end: number; polygon: Point[]; visible: Point[]; clipped: boolean };
const spacing = (spec: PresentationParagraph['lineSpacing'], base: number, fallback: number) =>
  !spec ? fallback : spec.kind === 'points' ? spec.value : spec.value * base / 100;

// Segment the whole paragraph before wrapping, even when a combining mark
// or a variation selector is in the next formatted run. One cluster uses
// the leading run's metrics and remains a single selectable interval.
function* layoutTokens(runs: readonly PresentationRun[], limitations: Set<string>) {
  const text = runs.map(run => run.text ?? '').join('');
  let runIndex = 0, end = runs[0]?.text?.length ?? 0;
  let word = '', type: string | undefined, style: PresentationRun | undefined;
  for (const { index, segment } of graphemes.segment(text)) {
    while (index >= end && runIndex + 1 < runs.length) end += runs[++runIndex]?.text?.length ?? 0;
    const run = itemAt(runs, runIndex);
    if (run.math) {
      if (word && style) { yield { run: style, word }; word = ''; }
      if (index === end - run.text.length) yield { run, word: String(run.text) };
      continue;
    }
    if (index + segment.length > end) limitations.add('cross-run-grapheme');
    const next = eastAsian.test(segment) || nonBreaking.test(segment) || /^[\t\v\r\n]/u.test(segment) ? 'single'
      : /^\s/u.test(segment) ? 'space' : complex.test(segment) ? scriptFor(segment, '')
        : /^[\p{L}\p{M}\p{N}_’'-]/u.test(segment) ? 'word' : 'single';
    if (word && style && (next !== type || run !== style || next === 'single' || word.length >= 128)) {
      yield { run: style, word };
      word = '';
    }
    word += segment;
    type = next;
    style = run;
  }
  if (word && style) yield { run: style, word };
}

const nonBreaking = /[\u00a0\u202f\u2060\ufeff\u2011]/u;
const cannotEnd = /[（《「【〔〈『〖〘“‘(\[{]$/u;
const cannotStart = /^[，。、！？：；）》」】〕〉』〗〙”’…,.!?:;%％)\]}]/u;
const numberSeparator = /^[.,，．]$/u;
const digit = /^[0-9０-９]/u;
const eastLetter = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
function breakForbidden(tokens: Piece[], i: number, para: PresentationParagraph, language: string) {
  const a = tokens[i-1]?.text, b = tokens[i]?.text;
  if (!a || !b || /[\t\r\n\v]/u.test(a + b)) return false;
  if (nonBreaking.test(a) || nonBreaking.test(b) || cannotEnd.test(a)) return true;
  if (numberSeparator.test(a) && digit.test(b) && digit.test(tokens[i-2]?.text ?? '')) return true;
  if (cannotStart.test(b)) return !para.hangingPunctuation;
  if (/^ja\b/iu.test(language) && /^[ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮー]/u.test(b)) return true;
  if (para.eastAsianLineBreak === false && eastLetter.test(a) && eastLetter.test(b)) return true;
  return para.latinLineBreak === false && /[a-zA-Z0-9０-９]$/u.test(a) && /^[a-zA-Z0-9０-９]/u.test(b);
}

// Logical hit boxes must not round-trip through the device's float matrix.
// Compose in document units, rounding only the published EMU coordinates.
export function localToPage(frame:DrawingFrame, origin:Point = {x:0,y:0}, angle = 0,
  scale = 1, offset:Point = {x:0,y:0}) {
  if (!frame.toPage) throw new Error('Missing PPTX drawing frame');
  const [a,b,c,d,e,f] = frame.toPage;
  const cos = Math.cos(angle)*scale, sin = Math.sin(angle)*scale;
  return ({ x, y, width, height }: Frame) => corners({ width, height }).map(p => {
    const u = x+p.x+offset.x, v = y+p.y+offset.y;
    const dx = origin.x+cos*u-sin*v, dy = origin.y+sin*u+cos*v;
    return { x: Math.round(a*dx+c*dy+e), y: Math.round(b*dx+d*dy+f) };
  });
}

export function ranges(glyphs: Pick<Glyph, 'start' | 'end'>[]) {
  const spans: { start: number; end: number }[] = [];
  for (const glyph of glyphs) {
    const last = spans.at(-1);
    if (last && last.end === glyph.start) last.end = glyph.end;
    else spans.push({ start: glyph.start, end: glyph.end });
  }
  return spans;
}

// A list marker occupies the first-line indent. It is never part of the
// UTF-16 address space of the editable paragraph.
function marker(para: PresentationParagraph, counters: Map<number, { type: string; value: number }>, limitations: Set<string>) {
  const level = para.level ?? 0, bullet = para.bullet;
  for (const n of counters.keys()) if (n > level) counters.delete(n);
  if (bullet?.kind !== 'number') {
    counters.delete(level);
    if (bullet?.kind === 'picture' && !bullet.resourceId) limitations.add('picture-bullet');
    return bullet?.kind === 'character' ? String(bullet.character) : '';
  }
  const type = bullet.type ?? '', last = counters.get(level);
  const value = bullet.explicitStart ?? (last && last.type === type ? last.value + 1 : bullet.startAt ?? 1);
  if (!Number.isSafeInteger(value) || value < 1) { limitations.add('invalid-numbering'); return ''; }
  counters.set(level, { type, value });
  let label = String(value);
  if (/^alpha/u.test(type)) {
    label = '';
    for (let n = value; n > 0; n = Math.floor((n - 1) / 26)) label = String.fromCharCode(65 + (n - 1) % 26) + label;
    if (type.startsWith('alphaLc')) label = label.toLowerCase();
  } else if (!type.startsWith('arabic')) limitations.add('numbering-scheme');
  return type.endsWith('ParenBoth') ? '(' + label + ')' : label + (type.endsWith('ParenR') ? ')' : type.endsWith('Plain') ? '' : '.');
}

// Measurements are in typographic points, independent of output resolution.
// Emit page coordinates at the last step, after the shape/group transforms.
export function paintText(ctx: SKRSContext2D, page: LayoutPage, frame: Frame, body: Body, cell?: RenderCell,
  paintBullet?:(id:string,x:number,y:number,side:number)=>void) {
  return layoutText(ctx,page,frame,body,cell,true,paintBullet);
}

// Measurements produce the same bounds, hit geometry and clipping ranges as
// paint, without consuming the caller's page budget or drawing any pixels.
export function measurePptxText(ctx: SKRSContext2D, page: LayoutPage, frame: Frame, body: Body, cell?: RenderCell) {
  return layoutText(ctx,{...page},frame,body,cell,false);
}

function layoutText(ctx: SKRSContext2D, page: LayoutPage, frame: Frame, body: Body, cell: RenderCell | undefined,
  paint: boolean, paintBullet?:(id:string,x:number,y:number,side:number)=>void) {
  ctx.save();
  try { return layoutInContext(ctx,page,frame,body,cell,paint,paintBullet) }
  finally { ctx.restore() }
}

function layoutInContext(ctx: SKRSContext2D, page: LayoutPage, frame: Frame, body: Body, cell: RenderCell | undefined,
  paint: boolean, paintBullet?:(id:string,x:number,y:number,side:number)=>void) {
  const p = effectivePptxBodyProperties(body.properties);
  const top = cell?.marginTop ?? p.topInset, bottom = cell?.marginBottom ?? p.bottomInset;
  const left = cell?.marginLeft ?? p.leftInset, right = cell?.marginRight ?? p.rightInset;
  const vertical = cell?.vertical ?? p.vertical;
  const turned = vertical && vertical !== 'horizontal';
  const initialScale = p.overflow === 'text-autofit' ? Math.max(0.01, Math.min(1, (p.fontScale ?? 100) / 100)) : 1;
  const limitations = new Set<string>();
  const upright = vertical === 'east-asian-vertical';
  if (turned && !upright && !['vertical', 'vertical-270'].includes(vertical)) limitations.add('vertical-glyph-orientation');
  if (p.textWarp) limitations.add('text-warp');
  if (p.textRotation3d || p.textFormat3d) limitations.add('text-3d');
  for (const para of body.paragraphs ?? []) for (const run of para.runs ?? []) {
    if ((page.remaining -= run.text?.length ?? 0) < 0) throw new RangeError('单页文字超出本机排版上限。');
  }
  const origin = {x:frame.x + frame.width / 2,y:frame.y + frame.height / 2};
  const angle = ((p.rotation ?? 0) + (turned ? vertical === 'vertical-270' ? -90 : 90 : 0)) * Math.PI / 180;
  ctx.translate(origin.x,origin.y);
  ctx.rotate(angle);
  ctx.scale(EMU, EMU);
  const w = (turned ? frame.height : frame.width) / EMU, h = (turned ? frame.width : frame.height) / EMU;
  ctx.translate(-w / 2 + left, -h / 2 + top);
  const allWidth = Math.max(0, w - left - right), allHeight = Math.max(0, h - top - bottom);
  const columns = Number.isSafeInteger(p.columns) ? Math.min(16, Math.max(1, p.columns)) : 1;
  const gutter = Math.max(0, p.columnSpacing ?? 0);
  const width = turned ? allWidth : Math.max(0, (allWidth - (columns - 1) * gutter) / columns);
  const height = turned ? Math.max(0, (allHeight - (columns - 1) * gutter) / columns) : allHeight;
  const toPage = localToPage(page.frame,origin,angle,EMU,{x:-w/2+left,y:-h/2+top});
  const plain = !cell && !turned && !p.textWarp;
  const simpleBox = !page.fitProfile && plain && columns === 1;
  const method = fitMeasurement(page,body,p,plain,columns);
  const requestedJoint = method === 'joint-reflow';
  // Permit a twip of rounding in fractional advances at a line boundary.
  const allowance = method === 'measured-steps' || requestedJoint ||
    simpleBox && p.horizontalOverflow !== 'clip' && p.verticalOverflow !== 'clip' ? .05 : 0;
  const baseLimitations = [...limitations];
  function flow(scale: number, reduction = p.lineSpaceReduction ?? 0, joint = requestedJoint) {
    const limitations = new Set(baseLimitations);
    const lines: Line[] = [];
    const fonts: LayoutFont[] = [], cache = new Map<string, { font: string; index: number }>();
    const counters = new Map<number, { type: string; value: number }>();
    let offset = 0, cursor = 0, maxWidth = 0;
    function measure(style: Style, text: string, start: number): Piece {
      const cjk = eastAsian.test(text), rtl = complex.test(text);
      const role = cjk ? 'eastAsian' : rtl ? 'complexScript' : 'latin';
      const token = style.fontRoles?.[role] || style.fontFamily || '+mn-lt';
      const collection = token.startsWith('+mj') ? 'major' : 'minor';
      const key = collection + (cjk ? 'EastAsian' : rtl ? 'ComplexScript' : 'Latin');
      const script = scriptFor(text, style.language ?? style.alternativeLanguage ?? '');
      const supplemental = script && page.theme.supplementalFonts?.[collection]?.[script];
      const requested = token.startsWith('+') ? page.theme.fonts?.[key] || supplemental
        || page.theme.fonts?.[collection + 'Latin'] || 'Arial' : token;
      const originalSize = style.fontSize ?? 18;
      const base = Math.min(4096, Math.max(0.1, originalSize * scale));
      const shift = base * (style.baseline ?? 0) / 100;
      const size = joint ? Math.round(base) : shift ? base * 0.65 : base;
      const tracking = style.spacing ?? 0;
      const kerning = style.kerning === undefined ? 'auto' : base >= style.kerning ? 'normal' : 'none';
      const variant = style.bold ? style.italic ? 'boldItalic' : 'bold' : style.italic ? 'italic' : 'regular';
      const embedded = page.typefaces.resolve(requested, variant);
      const missing = embedded?.alias && coversText(embedded.covers,text) === false;
      const useEmbedded = embedded?.alias && !missing ? embedded : undefined;
      let family = requested, local: ReturnType<PageFonts['system']>, covered = coversText(useEmbedded?.covers,text);
      let substituted = false;
      if (!useEmbedded) {
        const cjkCandidates = script === 'Jpan' ? ['Hiragino Sans','Yu Gothic','Noto Sans CJK JP']
          : script === 'Hang' ? ['Apple SD Gothic Neo','Malgun Gothic','Noto Sans CJK KR']
          : script === 'Hant' ? ['PingFang TC','Heiti TC','Noto Sans CJK TC'] : [];
        const common = cjk ? [...cjkCandidates,'PingFang SC','Heiti SC','Noto Sans CJK SC','Microsoft YaHei','Arial Unicode MS']
          : ['Arial','Liberation Sans','DejaVu Sans','Arial Unicode MS','Apple Symbols','Noto Sans Symbols 2'];
        const candidates = [requested,...(/\p{Extended_Pictographic}/u.test(text) ?
          ['Apple Color Emoji','Segoe UI Emoji','Noto Color Emoji'] : []),...common];
        let unverified: string | undefined;
        family = 'sans-serif';
        for (const name of candidates) {
          if (!page.typefaces.has(name)) continue;
          const face = page.typefaces.system(name,variant);
          const coverage = coversText(face?.covers,text);
          if (coverage === false) {
            if (name === requested) substituted = true;
            continue;
          }
          if (!coverage && name !== requested) { unverified ??= name; continue }
          family = name;
          local = face;
          covered = coverage;
          break;
        }
        if (family === 'sans-serif' && unverified) family = unverified;
      }
      const reason = embedded?.reason ?? (missing || substituted ? 'missing-glyph'
        : requested !== family ? 'family-substitution' : undefined);
      const code = JSON.stringify([requested, family, role, script, token, originalSize, size, variant, shift, tracking, kerning, reason, covered]);
      let choice = cache.get(code);
      if (!choice) {
        if (family === 'sans-serif') limitations.add('unresolved-font');
        if (embedded?.reason) limitations.add(embedded.reason);
        const flags = useEmbedded ? '' : (style.italic ? 'italic ' : '') + (style.bold ? 'bold ' : '');
        const font = flags + size + 'px "' + (useEmbedded?.alias ?? family).replace(/["\\]/gu, '') + '"';
        choice = { font, index: fonts.length };
        fonts.push(omitUndefined({ requested, family, role, script, token, fallback: !!reason, size, originalSize, variant, shift, tracking, kerning,
          source: useEmbedded ? 'embedded' as const : 'system' as const, ...(joint && {unroundedSize:base}), reason, coverage: covered ? 'cmap' as const : 'unverified' as const,
          encoding: useEmbedded?.encoding, digest: useEmbedded?.digest ?? local?.digest, face:local?.face,
          actualWeight:local?.weight, actualItalic:local?.italic, resourceId: embedded?.resourceId, access: embedded?.access }));
        cache.set(code, choice);
      }
      ctx.font = choice.font;
      ctx.letterSpacing = tracking + 'px';
      ctx.fontKerning = kerning;
      ctx.direction = rtl ? 'rtl' : 'ltr';
      const m = ctx.measureText(text);
      let ascent = Math.max(m.fontBoundingBoxAscent, m.actualBoundingBoxAscent);
      let descent = Math.max(m.fontBoundingBoxDescent, m.actualBoundingBoxDescent);
      if (!Number.isFinite(ascent + descent + m.width) || ascent + descent <= 0) {
        limitations.add('metrics-unavailable');
        ascent = size; descent = 0;
      }
      if (joint) {
        const height=jointLineHeight(size,reduction);
        ascent=height*ascent/(ascent+descent);
        descent=height-ascent;
      }
      return { text, start, end: start + text.length, index: choice.index, font: choice.font, size, shift, tracking, kerning, width: joint ? jointAdvance(m.width) : m.width || 0, ascent, descent,
        rtl, color: style.color ?? (style.textPaint && 'color' in style.textPaint ? style.textPaint.color : undefined) ?? '#000000', underline: !!style.underline && style.underline !== 'none', strike: !!style.strike && style.strike !== 'none' };
    }
    for (const [paragraph, para] of (body.paragraphs ?? []).entries()) {
      // Keep inherited East Asian and complex-script slots when a run only
      // overrides its Latin face. Resolve once per run, not once per glyph.
      const styles = new Map<Style, Style>();
      function styleFor(run: Style) {
        let style = styles.get(run);
        if (!style) {
          style = { ...cell?.styleText, ...effectivePptxRun(para, run, page.theme.fonts).values };
          styles.set(run, style);
        }
        return style;
      }
      const sampleStyle = styleFor(para.runs?.[0] ?? {});
      const sample = measure(sampleStyle, 'M', offset);
      const label = marker(para, counters, limitations);
      const markerStyle=para.bulletFont?omitUndefined({...sampleStyle,fontRoles:undefined,fontFamily:para.bulletFont}):sampleStyle;
      const pictureBullet = para.bullet?.kind === 'picture' && para.bullet.resourceId;
      let prefix: Piece | undefined = pictureBullet ? {...sample, pictureBullet, text:'', width:sample.size*.8}
        : label ? measure(markerStyle, label, offset) : undefined;
      const margin = para.marginLeft ?? (prefix ? 20 + 18*(para.level ?? 0) : 0), endMargin = para.marginRight ?? 0;
      const indent = margin + (para.indent ?? (prefix ? -Math.min(20, margin) : 0));
      const textStart = prefix ? Math.max(margin, indent + prefix.width + sample.size * 0.25) : margin;
      let startX = prefix ? textStart : indent;
      let used = 0, pieces: Piece[] = [];
      cursor += spacing(para.spaceBefore, sample.size, 0);
      function finish(wrapped = false) {
        let ascent = 0, descent = 0;
        for (const part of pieces.length ? pieces : [sample]) {
          ascent = Math.max(ascent, part.ascent + part.shift);
          descent = Math.max(descent, part.descent - part.shift);
        }
        const natural = ascent + descent;
        const lineHeight = Math.max(0, spacing(para.lineSpacing, natural, natural) - natural * (joint ? 0 : reduction) / 100);
        let space = width - startX - endMargin - used;
        if (space > 0 && (para.alignment === 'distributed' || wrapped && para.alignment === 'justify')) {
          const gaps = pieces.slice(0, -1).filter(piece => para.alignment === 'distributed' || /^ +$/u.test(piece.text) || eastAsian.test(piece.text));
          if (gaps.length) {
            for (const gap of gaps) gap.gap = space / gaps.length;
            used += space;
            space = 0;
          }
        } else if (!['left', 'center', 'right', 'justify', 'distributed'].includes(para.alignment ?? 'left')) limitations.add('justification');
        const x = startX + (para.alignment === 'right' ? space : para.alignment === 'center' ? space / 2 : 0);
        // Line spacing reduces the distance to the following baseline.
        // The glyphs on the last line of each column still need their full
        // ascent and descent when fitting text and computing overflow.
        lines.push({ pieces, ...optionalField('fontAlignment', para.fontAlignment), natural, x, y: cursor, height: Math.max(natural, lineHeight), width: used, ascent, paragraph, rtl: !!para.rightToLeft,
          ...optionalField('prefix', prefix), indent: indent + x - startX, column: 0 });
        // Hanging punctuation retains its glyph box and hit area but may
        // extend outside the text margin without forcing the whole title to shrink.
        const last = pieces.at(-1);
        const overhang = para.hangingPunctuation && last && pieces.length > 1 && cannotStart.test(last.text)
          ? Math.min(last.width, Math.max(0, startX + used + endMargin - width)) : 0;
        maxWidth = Math.max(maxWidth, startX + used + endMargin - overhang);
        cursor += lineHeight;
        prefix = undefined;
        pieces = []; used = 0; startX = textStart;
      }
      const wrap = p.wrap !== 'none';
      const tokens: Piece[] = [];
      for (const { run, word } of layoutTokens(para.runs ?? [], limitations)) {
        const style = styleFor(run);
        const part = measure(style, word, offset);
        if (run.math) {
          const box = layoutMath(ctx,run.math,part.font,part.size,limitations);
          if (box.width > 0) {
            part.math=box;
            part.mathId=run.math.id;
            part.width=box.width;
            part.ascent=box.ascent;
            part.descent=box.descent;
          } else limitations.add('math-unavailable');
          tokens.push(part);
          offset+=word.length;
          continue;
        }
        const splitFallback = fonts[part.index]?.reason === 'missing-glyph' && word.length > 1;
        if (joint || splitFallback || word.length > 128 || wrap && para.latinLineBreak && /^[a-zA-Z0-9]/u.test(word)
            || wrap && part.width > width - margin - endMargin && !/^[\t\r\n\v]/u.test(word)) {
          for (const { segment, index } of graphemes.segment(word)) tokens.push(measure(style, segment, offset + index));
        } else tokens.push(part);
        offset += word.length;
      }
      // Plan the next legal break only once, including punctuation and
      // unbreakable spans across runs. A long span must not cause quadratic
      // backtracking. Explicit breaks take precedence over paragraph options.
      const language = para.defaultRunProperties?.language ?? para.runs?.find(r => r.language)?.language ?? '';
      const span = new Float64Array(tokens.length);
      for (let i=tokens.length-1; i>=0; --i) {
        span[i] = itemAt(tokens, i).width + (i+1 < span.length && breakForbidden(tokens,i+1,para,language) ? itemAt(span, i+1) : 0);
      }
      for (const [i, part] of tokens.entries()) {
        if (/^[\r\n\v]/u.test(part.text)) { finish(); continue }
        if (part.text === '\t') {
          const step = para.defaultTabSize !== undefined && para.defaultTabSize > 0 ? para.defaultTabSize : 36;
          const pen = startX + used;
          const tab = para.tabStops?.find(tab => tab.position !== undefined && tab.position > pen);
          let advance = (tab?.position ?? (Math.floor(pen / step) + 1) * step) - pen;
          if (tab && tab.alignment !== 'left') {
            let runWidth = 0;
            for (let j = i + 1; j < tokens.length; j++) {
              const field = itemAt(tokens, j);
              if (/^[\t\r\n\v]/u.test(field.text) || tab.alignment === 'decimal' && /^[.,．]/u.test(field.text)) break;
              runWidth += field.width;
            }
            advance -= tab.alignment === 'center' ? runWidth / 2 : runWidth;
          }
          part.width = Math.max(0, advance);
        }
        const space = !part.text.trim() && !nonBreaking.test(part.text);
        if (wrap && pieces.length && !space && used + itemAt(span, i) > width + allowance - startX - endMargin
            && !breakForbidden(tokens,i,para,language) && !(para.hangingPunctuation && cannotStart.test(part.text))) finish(true);
        if (space && part.text !== '\t' && wrap && used + part.width > width - startX - endMargin) part.width = 0;
        pieces.push(part);
        used += part.width;
      }
      finish();
      cursor += spacing(para.spaceAfter, sample.size, 0);
      offset++;
    }

    if(joint && reduction && lines.length) {
      const last=itemAt(lines, lines.length - 1);
      const size=last.pieces[0]?.size;
      if(size) {
        const end=jointLineHeight(size,reduction,true);
        const extra=end-last.height;
        last.height=end;
        for(const piece of last.pieces)piece.descent+=extra;
        cursor+=extra;
      }
    }
    // Keep logical order independent of the physical direction of the columns.
    const extents = Array<number>(columns).fill(0);
    let column = 0, origin = 0;
    for (const line of lines) {
      if (column + 1 < columns && itemAt(extents, column) > 0 && line.y - origin + line.height > height) {
        column++;
        origin = line.y;
      }
      line.column = column;
      line.y -= origin;
      extents[column] = Math.max(itemAt(extents, column), line.y + line.height);
    }
    extents[column] = Math.max(itemAt(extents, column), cursor - origin);
    return { limitations, fonts, lines, extents, scale, reduction, maxWidth, usedHeight: Math.max(...extents) };
  }

  const attempts:FitAttempt[] = [];
  // An unwrapped box may intentionally extend beyond its width. Report that
  // extent without shrinking to fit unless horizontal clipping is requested.
  const horizontalFit = !(simpleBox || requestedJoint) || p.wrap!=='none' || p.horizontalOverflow==='clip';
  const fits = (t:ReturnType<typeof flow>)=> (!horizontalFit || t.maxWidth <= width + allowance + 1e-6) &&
    t.usedHeight <= height + allowance + 1e-6;
  const measureStep = (ratio:number, reduction?:number, joint = requestedJoint) => {
    const trial=flow(ratio,reduction,joint);
    const sample=trial.lines.slice(0,256);
    attempts.push({scale:ratio, reduction:trial.reduction, lineCount:trial.lines.length, maxWidth:trial.maxWidth,
      usedHeight:trial.usedHeight, lineEnds:sample.map(line=>line.pieces.at(-1)?.end ?? 0),
      baselines:sample.map(line=>line.y+line.ascent), columns:sample.map(line=>line.column),
      fits:fits(trial), excessWidth:Math.max(0,trial.maxWidth-width),excessHeight:Math.max(0,trial.usedHeight-height)});
    return trial;
  };
  const shrink = p.overflow === 'text-autofit';
  const trial = shrink && method ? measuredFit(method,p,measureStep,fits) : undefined;
  if (!trial && attempts.length) attempts.length = 0;
  const fit = shrink ? trial ?? solvePptxTextFit(initialScale,measureStep,fits,columns > 1 || !!turned) : undefined;
  const result = fit?.layout ?? flow(initialScale);
  for (const item of result.limitations) limitations.add(item);
  const { lines, fonts, scale, maxWidth, usedHeight } = result;
  const anchor = cell?.anchor ?? p.anchor ?? 'top';
  const requiredHeight = requestedJoint && p.overflow==='shape-autofit' && fonts.length && columns===1
    ? Math.max(usedHeight,jointGrowthHeight(itemAt(fonts, 0).size,lines.length)) : usedHeight;
  const grownHeight = p.overflow === 'shape-autofit' && !cell && columns === 1 ? Math.max(height, requiredHeight) : height;
  if (p.overflow === 'shape-autofit' && columns > 1) limitations.add('multicolumn-autogrow');
  const visualHeight = allHeight + grownHeight - height;
  const clipX = p.horizontalOverflow === 'clip' || !width;
  const clipY = ['clip', 'ellipsis'].includes(p.verticalOverflow) || !grownHeight;
  if (p.verticalOverflow === 'ellipsis') limitations.add('ellipsis');
  const mask = { x: clipX ? 0 : -1e6, y: clipY ? 0 : -1e6, width: clipX ? allWidth : 2e6, height: clipY ? visualHeight : 2e6 };
  if (paint && (clipX || clipY)) {
    ctx.beginPath();
    ctx.rect(mask.x, mask.y, mask.width, mask.height);
    ctx.clip();
  }
  const lineCounts = Array<number>(columns).fill(0), indices = lineCounts.slice();
  for (const line of lines) lineCounts[line.column] = (lineCounts[line.column] ?? 0) + 1;
  for (const line of lines) {
    const reverse = turned && vertical !== 'vertical-270' ? !p.rightToLeftColumns : !!p.rightToLeftColumns;
    const col = reverse ? columns - 1 - line.column : line.column;
    const x = turned ? 0 : col * (width + gutter);
    const y = turned ? col * (height + gutter) : 0;
    const extra = Math.max(0, grownHeight - itemAt(result.extents, line.column));
    const index = indices[line.column] ?? 0, count = itemAt(lineCounts, line.column);
    indices[line.column] = index + 1;
    const factor = anchor === 'middle' ? 0.5 : anchor === 'bottom' ? 1 : anchor === 'distributed' ? (index + 1) / (count + 1)
      : anchor === 'justified' && count > 1 ? index / (count - 1) : 0;
    line.x += x;
    line.indent += x;
    line.y += y + extra * factor;
  }
  const glyphs: Glyph[] = [];
  ctx.textBaseline = 'alphabetic';
  ctx.textAlign = 'left';
  const fontRanges: { start: number; end: number; font: number; direction:string }[] = [];
  const outside: Glyph[] = [];
  const boxes = lines.map(line => {
    let x = line.rtl ? line.x + line.width : line.x;
    const y = line.y, baseline = y + line.ascent;
    const equations: Equation[] = [];
    const tabs: { offset: number; start: Point; end: Point }[] = [];
    if (paint && line.prefix) {
      ctx.font = line.prefix.font;
      ctx.fillStyle = line.prefix.color;
      ctx.letterSpacing = line.prefix.tracking + 'px';
      ctx.direction = 'ltr';
      if (line.prefix.pictureBullet) {
        if (paintBullet) paintBullet(line.prefix.pictureBullet,line.indent,baseline-line.prefix.width,line.prefix.width);
        else limitations.add('picture-bullet');
      } else ctx.fillText(line.prefix.text, line.indent, baseline);
    }
    const mixed=line.rtl||line.pieces.some(piece=>piece.rtl);
    const positions=mixed?visualPositions(ctx,line):undefined;
    if(mixed&&!positions)limitations.add('bidi-selection');
    for (const [pieceIndex,piece] of line.pieces.entries()) {
      if(positions)x=itemAt(positions, pieceIndex);
      else if (line.rtl) x -= piece.width + (piece.gap ?? 0);
      const lastRange = fontRanges.at(-1);
      if (lastRange && lastRange.font === piece.index && lastRange.direction === (piece.rtl?'rtl':'ltr') && lastRange.end === piece.start) lastRange.end = piece.end;
      else fontRanges.push({ start: piece.start, end: piece.end, font: piece.index, direction:piece.rtl ? 'rtl' : 'ltr' });
      const gap=line.natural-piece.ascent-piece.descent;
      const aligned=line.fontAlignment==='t'?0:line.fontAlignment==='ctr'?gap/2:line.fontAlignment==='b'?gap:undefined;
      const pen = (aligned===undefined?baseline:y+piece.ascent+aligned)-piece.shift;
      if (piece.text === '\t' && tabs.length < 32) {
        const [start, end] = toPage({ x, y: pen, width: piece.width, height: 0 });
        if (start && end) tabs.push({ offset: piece.start, start, end });
      }
      ctx.letterSpacing = piece.tracking + 'px';
      ctx.fontKerning = piece.kerning;
      ctx.font = piece.font;
      ctx.direction = piece.rtl ? 'rtl' : 'ltr';
      ctx.fillStyle = piece.color;
      if (piece.text.trim()) {
        if (piece.math) {
          if (paint) drawMath(ctx,piece.math,x,pen);
          equations.push({ ...optionalField('id', piece.mathId), start:piece.start, end:piece.end,
            baseline:toPage({x,y:pen,width:piece.width,height:0}).slice(0,2),
            glyphs:piece.math.text.map(atom=>({role:atom.role??'body',
              polygon:toPage({x:x+atom.x,y:pen+atom.y-atom.ascent,width:atom.advance,height:atom.ascent+atom.descent})})),
            rules:piece.math.rules.map(rule=>({kind:rule.kind,polygon:toPage({...rule,x:x+rule.x,y:pen+rule.y})})) });
        } else if (paint && upright && eastAsian.test(piece.text)) {
          ctx.save();
          try {
            ctx.translate(x + piece.width / 2, pen + (piece.descent - piece.ascent) / 2);
            ctx.rotate(-Math.PI / 2);
            ctx.fillText(piece.text, -piece.width / 2, (piece.ascent - piece.descent) / 2);
          } finally { ctx.restore() }
        } else if (paint) ctx.fillText(piece.text, x, pen);
        if (paint && piece.underline) ctx.fillRect(x, pen + 1, piece.width, piece.size / 16);
        if (paint && piece.strike) ctx.fillRect(x, pen - piece.size / 3, piece.width, piece.size / 16);
      }
      // Joining scripts and ligatures can make an isolated prefix wider
      // than the complete shaped run. In that case partition the measured
      // advance by grapheme weights, retaining monotonic selection edges.
      const clusters = piece.math ? [{segment:piece.text,index:0}] : [...graphemes.segment(piece.text)];
      const actual=(mixed||fonts[piece.index]?.reason==='missing-font-resource')&&!piece.math?shapedClusters(ctx,piece):undefined;
      if(mixed&&!actual&&!piece.math&&piece.width>0)limitations.add('bidi-selection');
      const edges = actual?[]:clusters.map(({segment,index}) => index+segment.length === piece.text.length
        ? piece.width : ctx.measureText(piece.text.slice(0,index+segment.length)).width);
      if (piece.width > 0 && edges.some((value,i)=>value <= (edges[i-1] ?? 0))) {
        const weights = clusters.map(({segment})=>Math.max(0.01,ctx.measureText(segment).width));
        const total = weights.reduce((sum,n)=>sum+n,0);
        let advanced = 0;
        weights.forEach((n,i)=>{ advanced += n; edges[i] = piece.width * advanced / total; });
        limitations.add('estimated-cluster-advances');
      }
      let last = 0;
      for (let i=0;i<(actual?.length??clusters.length);i++) {
        const atom=actual?.[i],cluster=itemAt(clusters, i);
        const index=atom?.index??cluster.index;
        const end=atom?.end??(index+cluster.segment.length);
        const right=edges[i]??last;
        const gx=x+(atom?.left??(piece.rtl?piece.width-right:last));
        const box = { x: gx, y: pen - piece.ascent, width: atom?.width??Math.max(0,right-last), height: piece.ascent + piece.descent };
        const polygon = toPage(box);
        // Intersect in the shared, unrounded local coordinate system. An
        // EMU-rounded rotated edge can otherwise cut off part of a glyph that
        // sits exactly on the edge of the original column.
        const leftEdge = clipX ? Math.max(0, box.x) : box.x;
        const topEdge = clipY ? Math.max(0, box.y) : box.y;
        const rightEdge = clipX ? Math.min(allWidth, box.x+box.width) : box.x+box.width;
        const bottomEdge = clipY ? Math.min(visualHeight, box.y+box.height) : box.y+box.height;
        const clipped = rightEdge-leftEdge < box.width-1e-8 || bottomEdge-topEdge < box.height-1e-8;
        const visible = !clipped ? polygon : rightEdge<=leftEdge || bottomEdge<=topEdge ? [] :
          toPage({x:leftEdge,y:topEdge,width:rightEdge-leftEdge,height:bottomEdge-topEdge});
        glyphs.push({ start: piece.start + index, end: piece.start + end, polygon, visible, clipped,
          ...(atom?{glyphIds:atom.glyphIds,family:atom.family}:{}) });
        if (box.x < -allowance || box.y < -allowance || box.x+box.width > allWidth+allowance ||
            box.y+box.height > visualHeight+allowance) outside.push(itemAt(glyphs, glyphs.length - 1));
        last = right;
      }
      if (!line.rtl) x += piece.width + (piece.gap ?? 0);
    }
    const polygon = toPage({ x: line.x, y, width: line.width, height: line.height });
    return { paragraph: line.paragraph, ...(equations.length ? {equations} : {}), tabs: tabs.length ? tabs : undefined, column: line.column, marker: line.prefix?.text, ...optionalField('start', line.pieces[0]?.start), ...optionalField('end', line.pieces.at(-1)?.end),
      bounds: envelope(polygon), polygon, baseline: toPage({ x: line.x, y: baseline, width: line.width, height: 0 }).slice(0, 2) };
  });
  return { lines: boxes, lineCount: lines.length, lastBaseline: boxes.at(-1)?.baseline, glyphs, scale,
    fonts, fontRanges: fontRanges.slice(0, 1024), fontRangesTruncated: fontRanges.length > 1024, columns, anchor,
    fit: p.overflow ?? 'none', initialScale, fitProbes: fit?.probes, fitExhausted: fit?.exhausted, lineSpaceReduction: result.reduction,
    fitMethod: trial?.method ?? (fit ? 'measure-and-reflow' : p.overflow ?? 'none'),
    localFrame:{units:'pt',width:w,height:h,insets:{top,right,bottom,left},columnWidth:width,columnHeight:height,gutter},
    authoredFit:{fontScale:p.fontScale, lineSpaceReduction:p.lineSpaceReduction},
    usedHeight,displaySizes:fonts.map(f=>Math.round(f.size)),
    expansion: { axis: turned ? 'x' : 'y', amount: Math.max(0, Math.ceil((grownHeight - height) * EMU - 1e-7)) },
    limitations: [...limitations], measured: !limitations.has('metrics-unavailable') && !limitations.has('unresolved-font'),
    uncontainedRanges: ranges(outside), fitAttempts: attempts,
    clippedRanges: ranges(glyphs.filter(g => g.clipped)), overflow: { x: maxWidth <= width + allowance ? 0 : Math.ceil((maxWidth - width) * EMU),
      y: usedHeight <= grownHeight + allowance ? 0 : Math.ceil((usedHeight - grownHeight) * EMU) }, requiredHeight: Math.ceil((requiredHeight + top + bottom) * EMU - 1e-7),
    requiredWidth: Math.ceil((maxWidth + left + right) * EMU),
    rotated: !!turned || !!p.rotation };
}
