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
import { itemAt } from '@mokrew/contracts/field-values';
export type SpellingRun={text:string;preserveSpace?:boolean;properties?:Record<string,unknown>};
type Replacement={start:number;word:string;replacement:string};

// Offsets from the dictionary are UTF-16 offsets into the original cell. Map
// each formatting boundary once, even when earlier corrections change length.
export function spellingRichValue(runs:readonly SpellingRun[],edits:readonly Replacement[]){
  const source=runs.map(run=>run.text).join('');
  if(!runs.length||!source)throw Error('找不到要更正的富文本。');
  const ordered=[...edits].sort((a,b)=>a.start-b.start);
  let offset=0,corrected='';
  const changes=ordered.map(({start,word,replacement})=>{
    if(!Number.isSafeInteger(start)||start<offset||!word||!source.startsWith(word,start)||
       typeof replacement!=='string'||!replacement.trim())
      throw Error('拼写更正与单元格中的文字不符，请重新检查。');
    corrected+=source.slice(offset,start);
    const target=corrected.length;
    corrected+=replacement;
    offset=start+word.length;
    return {start,end:offset,target,replacement};
  });
  corrected+=source.slice(offset);
  if(corrected.length>32767)throw Error('更正后的文字超过单元格长度限制。');
  let original=0,position=0,index=0,shift=0;
  const output=runs.map(run=>{
    original+=run.text.length;
    while(index<changes.length&&itemAt(changes, index).end<=original){
      const change=itemAt(changes, index++);
      shift=change.target+change.replacement.length-change.end;
    }
    const current=changes[index];
    let end=original+shift;
    if(current&&original>current.start){
      // The editor keeps formatting at the same character within a corrected
      // word. A longer ending belongs to its last run. Never split a glyph.
      const segmenter=new Intl.Segmenter(undefined,{granularity:'grapheme'});
      const count=Array.from(segmenter.segment(source.slice(current.start,original))).length;
      const next=Array.from(segmenter.segment(current.replacement))[count]?.index;
      end=current.target+(next??current.replacement.length);
    }
    const text=corrected.slice(position,end);
    position=end;
    return {...run,text,...(/^\s|\s$/u.test(text)?{preserveSpace:true}:{})};
  });
  return {kind:'rich' as const,runs:output};
}
