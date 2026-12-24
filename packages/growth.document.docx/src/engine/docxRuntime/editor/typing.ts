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
import { isList } from '@mokrew/contracts/field-values';
const keyboard = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
function singleGrapheme(text: string) {
  return keyboard.segment(text).containing(0)?.segment === text;
}

type Fields = {kind?:string;startOffset?:number;endOffset?:number;paragraphId?:string;beforeInlinePictureId?:string;expectedLength?:number; text?:string; runs?:readonly import('../wordTypes.js').WordTextRunEdit[]};

export type TypingRun = {
  id:string; key:string; end:number; revision:number; output:number; count:number;
};

// Only adjacent, plain text insertions or insertions with an unchanged explicit
// format may share an undo step. Navigation, composition and paste are fenced by
// the caller. The engine independently checks revisions, shape and offsets.
export function typingRun(command:Fields, id:unknown, revision:number, output:number, typingCount?:number):TypingRun|undefined {
  if (typeof id !== 'string' || !id || id.length>160) return;
  if (!['word.editTextSelection','word.editTextBoxParagraph','word.editPageStory','word.editNoteRange'].includes(String(command.kind))) return;
  const {startOffset,endOffset,text,runs,...details}=command;
  if (typeof startOffset!=='number' || endOffset!==startOffset || !Number.isSafeInteger(startOffset)
    || !command.paragraphId || command.beforeInlinePictureId || command.expectedLength !== undefined) return;
  const run = runs?.length===1 ? runs[0] : undefined;
  if (runs !== undefined && !isList(runs)) return;
  const value=run?.text ?? text;
  const burst=typingCount && typingCount > 1 && typeof value === 'string' && value.length === typingCount
    && /^[\p{L}\p{N}]{2,64}$/u.test(value) && command.kind === 'word.editTextSelection' && !run;
  if (typeof value !== 'string' || !value || (value.length > 1 && !burst && !singleGrapheme(value)) || /[\r\n\t\u2028\u2029]/u.test(value) ||
    (runs!==undefined && (!run || Object.keys(run).some(key=>key!=='text' && key!=='format')))) return;
  return {id,key:JSON.stringify([details,run?.format]),end:startOffset+value.length,revision,output,count:burst ? value.length : 1};
}

export function joinsTyping(previous:TypingRun|undefined, next:TypingRun|undefined, start:unknown):boolean {
  return !!previous && !!next && previous.id===next.id && previous.key===next.key && previous.end===start
    && next.revision===previous.revision+1 && next.output===previous.output && previous.count+next.count<=1000;
}
