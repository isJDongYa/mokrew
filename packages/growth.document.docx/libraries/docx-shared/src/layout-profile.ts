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
import { isList } from './fields.js';
import { docxLayoutProfiles, implicitDigitWrap, type DocxLayoutProfile } from './compatibility/layout.js';

type Fields = Record<string,unknown>;
function isObject(value: unknown): value is Fields {
  return value !== null && typeof value === 'object' && !isList(value);
}
function items(value: unknown): readonly unknown[] {
  return isList(value) ? value : [];
}


export function docxLineRules(style:Fields, compatibility:Fields, text:string,
  profile:DocxLayoutProfile=docxLayoutProfiles.standard) {
  const eastAsian = style.kinsoku !== false && /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text);
  const explicit = typeof style.wordWrap==='boolean';
  let lineBreak = eastAsian ? 'strict' : style.kinsoku===false ? 'loose' : undefined;
  let overflowWrap = eastAsian ? 'normal' : undefined;
  const wordBreak = explicit ? (style.wordWrap ? 'break-all' : 'normal') : undefined;
  if (style.kinsoku===undefined) {
    if (compatibility.doNotUseEastAsianBreakRules) lineBreak='auto';
    else if (compatibility.doNotWrapTextWithPunct || compatibility.applyBreakingRules) lineBreak='strict';
    else if (compatibility.useWord97LineBreakRules) lineBreak='normal';
  }
  if (compatibility.lineWrapLikeWord6 && !explicit) overflowWrap='anywhere';
  const source = explicit ? 'wordWrap' : compatibility.lineWrapLikeWord6!==undefined ? 'lineWrapLikeWord6' : 'standard';
  return {
    eastAsian, lineBreak, overflowWrap, wordBreak, source,
    ...(source==='standard' ? implicitDigitWrap(profile,text) : undefined),
  };
}

export function docxOrphanLines(style:Fields, profile:DocxLayoutProfile=docxLayoutProfiles.standard) {
  return style.widowControl===false ? 1 : style.widowControl===true ? 2 : profile.orphanLines ?? 2;
}

// Every keep relation is directional. A break before the target ends
// the chain even if the previous paragraph still requests keep-with-next.
export function docxConstraintOrigins(flow: readonly {block:Fields; before?:unknown}[]) {
  return flow.map(({block},i) => {
    const flags=block.paragraphFormat;
    return isObject(flags) && flags.keepWithNext===true && !flow[i+1]?.before;
  }).reduce<number[]>((result,_,i,flags)=>{
    result.push(i && flags[i-1] ? result[i-1] ?? i : i);
    return result;
  },[]);
}

const verticalParagraphs = new Map<string, { mode: 'vertical-lr' | 'vertical-rl'; orientation: 'mixed' | 'upright'; reverse?: true }>([
  ['tbRl', { mode: 'vertical-rl', orientation: 'mixed' }], ['rl', { mode: 'vertical-rl', orientation: 'mixed' }],
  ['tbRlV', { mode: 'vertical-rl', orientation: 'upright' }], ['rlV', { mode: 'vertical-rl', orientation: 'upright' }],
  ['tbLrV', { mode: 'vertical-lr', orientation: 'upright' }], ['lrV', { mode: 'vertical-lr', orientation: 'upright' }],
  ['btLr', { mode: 'vertical-lr', orientation: 'mixed', reverse: true }], ['lr', { mode: 'vertical-lr', orientation: 'mixed', reverse: true }],
]);

export function docxVerticalParagraph(flow: string) { return verticalParagraphs.get(flow) }

// A cursor for a preceding section must never splice into a direction
// change or a paragraph pair whose first letter has its own wrapping box.
export function docxContinuationLimit(word:Fields):'vertical'|'drop-cap'|undefined {
  const vertical=(layout:unknown)=>isObject(layout) && typeof layout.textDirection==='string' && docxVerticalParagraph(layout.textDirection);
  if(vertical(word.pageLayout) || items(word.sections).some(s=>isObject(s) && vertical(s.pageLayout)))return 'vertical';
  for(const block of items(word.blocks)){
    if (!isObject(block) || !isObject(block.paragraphFormat)) continue;
    const style=block.paragraphFormat;
    if(vertical(style))return 'vertical';
    const cap = style.dropCap;
    if(isObject(cap) && (cap.variant==='margin'||cap.variant==='drop'))return 'drop-cap';
  }
  return undefined;
}

// A leading, authored hard break is an exact checkpoint. Its first logical
// position belongs to the new sheet. Multi-section or page-sensitive flows
// require the full pass until all upstream state can be resumed exactly.
export function initialDocxExtent(word:Fields, sheets=3):number|undefined {
  const blocks=items(word.blocks), sections=items(word.sections);
  if (blocks.length<80 || !Number.isSafeInteger(sheets) || sheets<1) return;
  if (sections.length!==1 || docxContinuationLimit(word)) return;
  const section=sections[0];
  if (!isObject(section)) return;
  const layout=section.pageLayout;
  if (isObject(layout) && ((isObject(layout.columns) && Number(layout.columns.count)>1) || layout.textDirection)) return;
  if (['fields','footnotes','endnotes','revisions','contentsTables'].some(key=>items(word[key]).length))return;
  if (['headers','footers'].some(key=>items(section[key]).some(story=>JSON.stringify(story)?.includes('"NUMPAGES'))))return;
  let remaining=sheets;
  for (let i=1;i<blocks.length;i++) {
    const item=blocks[i];
    if (!isObject(item) || item.type!=='paragraph') continue;
    const first=items(item.runs)[0];
    const hardBreak=isObject(first) && isObject(first.break) && first.break.kind==='page';
    if (((isObject(item.paragraphFormat) && item.paragraphFormat.pageBreakBefore) || hardBreak) && !--remaining)
      return i;
  }
  return undefined;
}
