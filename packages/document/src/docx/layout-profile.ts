// Local layout preferences supply missing rules only. Authored settings
// always precede target defaults, even when the explicit value is false.
type Fields = Record<string,unknown>;
export type DocxLayoutProfile = Readonly<{
  id:string; version:string;
  digits?:'whole-then-split';
  orphanLines?:1|2;
}>;

export const docxLayoutProfiles = {
  standard: Object.freeze({id:'standard',version:'1'}),
  desktop: Object.freeze({id:'desktop',version:'12.1.29182',digits:'whole-then-split',orphanLines:2}),
} as const satisfies Record<string,DocxLayoutProfile>;

export function docxLineRules(style:Fields, compatibility:Fields, text:string,
  profile:DocxLayoutProfile=docxLayoutProfiles.standard) {
  const eastAsian = style.kinsoku !== false && /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text);
  const explicit = typeof style.wordWrap==='boolean';
  let lineBreak = eastAsian ? 'strict' : style.kinsoku===false ? 'loose' : undefined;
  let overflowWrap = eastAsian ? 'normal' : undefined;
  let wordBreak = explicit ? (style.wordWrap ? 'break-all' : 'normal') : undefined;
  const targetDigits = !explicit && profile.digits==='whole-then-split' && /[0-9]{2}/u.test(text)
    && compatibility.lineWrapLikeWord6===undefined;
  if (style.kinsoku===undefined) {
    if (compatibility.doNotUseEastAsianBreakRules) lineBreak='auto';
    else if (compatibility.doNotWrapTextWithPunct || compatibility.applyBreakingRules) lineBreak='strict';
    else if (compatibility.useWord97LineBreakRules) lineBreak='normal';
  }
  if (compatibility.lineWrapLikeWord6 && !explicit) overflowWrap='anywhere';
  if (targetDigits) {
    wordBreak='normal';
    overflowWrap='anywhere';
  }
  return {
    eastAsian, lineBreak, overflowWrap, wordBreak,
    source:explicit ? 'wordWrap' : compatibility.lineWrapLikeWord6!==undefined ? 'lineWrapLikeWord6'
      : targetDigits ? 'consecutive-digits' : 'standard',
  };
}

export function docxOrphanLines(style:Fields, profile:DocxLayoutProfile=docxLayoutProfiles.standard) {
  return style.widowControl===false ? 1 : style.widowControl===true ? 2 : profile.orphanLines ?? 2;
}

// Every keep relation is directional. A break before the target ends
// the chain even if the previous paragraph still requests keep-with-next.
export function docxConstraintOrigins(flow: readonly {block:Fields; before?:unknown}[]) {
  return flow.map(({block},i) => {
    const flags=block.paragraphFormat as Fields|undefined;
    return flags?.keepWithNext===true && !flow[i+1]?.before;
  }).reduce<number[]>((result,_,i,flags)=>{
    result.push(i && flags[i-1] ? result[i-1]! : i);
    return result;
  },[]);
}

export function docxLayoutTarget(target:{product:string;version:string;platform:string;purpose:string;language?:string;fonts?:string}) {
  return target.product==='desktop-word' && target.platform==='macos'
    && target.language==='zh-CN' && (target.fonts==='device'||target.fonts==='local')
    && target.version===docxLayoutProfiles.desktop.version && target.purpose!=='compatible-copy'
    ? docxLayoutProfiles.desktop : docxLayoutProfiles.standard;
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
  const vertical=(layout:Fields|undefined)=>typeof layout?.textDirection==='string'&&docxVerticalParagraph(layout.textDirection);
  if(vertical(word.pageLayout as Fields|undefined) ||
    Array.isArray(word.sections)&&word.sections.some(s=>vertical(s?.pageLayout)))return 'vertical';
  if(Array.isArray(word.blocks))for(const block of word.blocks){
    const style=block?.paragraphFormat;
    if(vertical(style))return 'vertical';
    if(style?.dropCap?.variant==='margin'||style?.dropCap?.variant==='drop')return 'drop-cap';
  }
}

// A leading, authored hard break is an exact checkpoint. Its first logical
// position belongs to the new sheet. Multi-section or page-sensitive flows
// require the full pass until all upstream state can be resumed exactly.
export function initialDocxExtent(word:Fields, sheets=3):number|undefined {
  if (!Array.isArray(word.blocks) || word.blocks.length<80 || !Number.isSafeInteger(sheets) || sheets<1) return;
  if (!Array.isArray(word.sections) || word.sections.length!==1 || docxContinuationLimit(word)) return;
  const section=word.sections[0];
  if (!section || section.pageLayout?.columns?.count>1 || section.pageLayout?.textDirection) return;
  if (['fields','footnotes','endnotes','revisions','contentsTables'].some(key=>Array.isArray(word[key]) && word[key].length))return;
  if (['headers','footers'].some(key=>section[key]?.some((story:Fields)=>JSON.stringify(story).includes('"NUMPAGES'))))return;
  let remaining=sheets;
  for (let i=1;i<word.blocks.length;i++) {
    const item=word.blocks[i];
    if (item?.type!=='paragraph') continue;
    if ((item.paragraphFormat?.pageBreakBefore || item.runs?.[0]?.break?.kind==='page') && !--remaining)
      return i;
  }
}
