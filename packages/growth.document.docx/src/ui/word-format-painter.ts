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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { optionalField, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { wordRunFormatting, type WordFormatRange } from './word-format-controls.js';

export type WordFormatSample = { format: Fields; paragraph?: Fields };

const paragraphKeys = [
  'styleId','alignment','textAlignment','bidi','contextualSpacing','lineSpacing','lineRule',
  'spaceBefore','spaceAfter','spaceBeforeAuto','spaceAfterAuto','spaceBeforeLines','spaceAfterLines',
  'startIndent','endIndent','leftIndent','rightIndent','firstLineIndent','hangingIndent',
  'leftChars','rightChars','startChars','endChars','firstLineChars','hangingChars',
  'keepWithNext','keepLines','widowControl','snapToGrid','tabStops',
];

// Copy appearance only. A run's text, links, revisions, control IDs and list identity belong to the target.
export function wordFormatSample(paragraph: Fields, start: number, end: number): WordFormatSample | undefined {
  const { formats } = wordRunFormatting([{paragraph,start,end}]);
  const format:Fields = {};
  const uniform = (key:string, fallback?:unknown) => {
    const value = formats[0]?.[key] ?? fallback;
    if (value!==undefined && formats.length && formats.every(run=>(run[key]??fallback)===value)) return value;
    return undefined;
  };
  for (const key of ['fontFamily','asciiFont','eastAsiaFont','complexScriptFont']) {
    const name=uniform(key);
    if (typeof name==='string' && name.trim() && name.length<=255) format[key]=name;
  }
  for (const key of ['bold','italic','strike','doubleStrike']) {
    const value=uniform(key,false);
    if (typeof value==='boolean') format[key]=value;
  }
  for (const key of ['complexBold','complexItalic','snapToGrid']) {
    const value=uniform(key);
    if (typeof value==='boolean') format[key]=value;
  }
  for (const [key,min,max] of [
    ['fontSize',1,1638],['complexScriptFontSize',1,1638],['kerning',0,400],
    ['characterSpacing',-1584,1584],['position',-1584,1584],['scaling',1,600],
  ] as const) {
    const value=uniform(key);
    if (typeof value==='number' && value>=min && value<=max) format[key]=value;
  }
  for (const [key,fallback] of [['color','auto'],['underlineColor',undefined]] as const) {
    const value=uniform(key,fallback);
    if (typeof value==='string' && (value==='auto' || /^#?[\da-f]{6}$/iu.test(value))) format[key]=value;
  }
  const theme=uniform('themeColor');
  if (typeof theme==='string' && format.color && format.color!=='auto' &&
    /^(?:dark[12]|light[12]|accent[1-6]|hyperlink|followedHyperlink)$/u.test(theme)) format.themeColor=theme;
  for (const [key,options] of [
    ['underlineStyle','none single words double thick dotted dottedHeavy dash dashedHeavy dashLong dashLongHeavy dotDash dashDotHeavy dotDotDash dashDotDotHeavy wave wavyHeavy wavyDouble'],
    ['highlightName','none black blue cyan green magenta red yellow white darkBlue darkCyan darkGreen darkMagenta darkRed darkYellow darkGray lightGray'],
    ['verticalAlign','baseline superscript subscript'],['capitalization','none uppercase small-caps'],['emphasis','none dot comma circle underDot'],
  ] as const) {
    const allowed=options.split(' ');
    const value=uniform(key,allowed[0]);
    if (typeof value==='string' && allowed.includes(value)) format[key]=value;
  }
  // A caret or a complete source paragraph includes its paragraph mark.
  const whole=start===end || start===0 && end===stringValue(paragraph.text).length;
  if (!whole && !Object.keys(format).length) return;
  return {format,...optionalField('paragraph', whole ? object(paragraph.directParagraphFormat) : undefined)};
}

export function wordPaintFormat(sample:WordFormatSample, targets:WordFormatRange[]): WordDocumentEditCommand | undefined {
  const commands:WordDocumentEditCommand[]=[];
  for (const {paragraph,start,end} of targets) {
    if (!paragraph?.id || paragraph.wordPlainTextControl) return;
    const full=start===0 && end===stringValue(paragraph.text).length;
    if (sample.paragraph && full) {
      const current=object(paragraph.directParagraphFormat), patch:Fields={};
      for (const key of paragraphKeys) {
        if (sample.paragraph[key]===current[key]) continue;
        patch[key]=sample.paragraph[key]??null;
      }
      if (Object.keys(patch).length) commands.push({kind:'word.setParagraphFormat',paragraphId:stringValue(paragraph.id),paragraphFormat:patch});
    }
    if (start===end || !Object.keys(sample.format).length) continue;
    const command=wordRunFormatting([{paragraph,start,end}]).patch(sample.format);
    if (!command||command.kind==='word.setTypingFormat') return;
    commands.push(command);
  }
  return commands.length>1 ? {kind:'document.batch',commands} : commands[0];
}
