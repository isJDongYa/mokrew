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
import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';
import type { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { encodePdfTextForFont } from './pdfPageTextEditing.js';

type Font = ReturnType<typeof createPdfFontDefinition>;
type TextState = {
  fontSize: number;
  charSpacing: number;
  wordSpacing: number;
  horizontalScale: number;
};

export type PdfTextBlockOptions = {
  text: string;
  width: number;
  height: number;
  lineHeight: number;
  spacing?: number;
  indent: number;
  hanging?:number;
  before?:number;
  after?:number;
  paragraphs?:ParagraphOptions[];
  align: 'left' | 'center' | 'right' | 'justify';
};
type ParagraphOptions=Partial<Pick<PdfTextBlockOptions,'indent'|'hanging'|'before'|'after'|'lineHeight'|'align'>>;
type Line = {
  paragraph:number;
  start:number;
  end:number;
  guard:string;
  text: string;
  codes: string;
  width: number;
  dividedWord: boolean;
  final: boolean;
  x: number;
  y: number;
  justified?: (number | string)[];
};

const clusters = new Intl.Segmenter('und',{ granularity:'grapheme' });
const nonStarter = /^[、。，．：；？！％‰°）］｝〉》」』】〕’”!?%),.:;\]}]/u;
const nonEnder = /[（［｛〈《「『【〔‘“([{￥¥$£€]$/u;
const nonBreaking = /[\u00a0\u202f\u2060]/u;
const numberOrCode = /(?:[￥¥$£€]?[+-]?[0-9０-９]+(?:[.,:/，．－-][0-9０-９]+)*(?:[%％‰]|kg|cm|mm|km|mL|元|件|年|月|日|万元|千克|公斤|米)?|[A-Za-z]+(?:[-_/]?[A-Za-z0-9]+)*|[.…—]{2,})/uy;

// Each unit is either a grapheme, a word/number, or a sequence joined by
// line-start / line-end restrictions. Oversize units report overflow.
export function pdfLineBreakUnits(text:string):string[] {
  const units:string[]=[];
  const segments=Array.from(clusters.segment(text));
  for (let i=0; i<segments.length; i++) {
    const {segment,index}=itemAt(segments, i);
    let token=segment;
    numberOrCode.lastIndex=index;
    const found=numberOrCode.exec(text);
    if (found && found[0].length>segment.length) {
      const end=index+found[0].length;
      while (i+1<segments.length && itemAt(segments, i+1).index<end) token+=itemAt(segments, ++i).segment;
    }
    const last=units.at(-1);
    if (last && (nonEnder.test(last) || nonStarter.test(token)
      || nonBreaking.test(last.slice(-1)) || nonBreaking.test(itemAt(token, 0)))) units[units.length-1]+=token;
    else units.push(token);
  }
  return units;
}


type Memo={key:string;text:string;rows:Line[][]};
const layouts=new WeakMap<object,Memo>();

function paragraphSettings(layout:PdfTextBlockOptions,n:number) {
  const entry=layout.paragraphs?.[n];
  if(entry!==undefined && (!entry || typeof entry!=='object' || Array.isArray(entry)
    || Object.keys(entry).some(k=>!['indent','hanging','before','after','lineHeight','align'].includes(k))))
    throw new Error('PDF 段落参数无效。');
  const gap=(key:'indent'|'hanging'|'before'|'after')=>{
    const value=entry?.[key]??layout[key]??0;
    if(!Number.isFinite(value)||value<0||value>14400)throw new Error('PDF 段落间距或缩进无效。');
    return value;
  };
  const align=entry?.align??layout.align,lineHeight=entry?.lineHeight??layout.lineHeight;
  const indent=gap('indent'),hanging=gap('hanging');
  if (!['left','right','center','justify'].includes(align) || !Number.isFinite(lineHeight) || lineHeight<1 || lineHeight>720
      || Math.max(indent,hanging)>=layout.width) throw new Error('PDF 段落宽度或对齐参数无效。');
  return {align,lineHeight,indent,hanging,before:gap('before'),after:gap('after')};
}

// A memo belongs exclusively to the immutable document model used by a
// layout preview. The full path has no memo. No caller-supplied glyphs,
// widths or cached AST nodes are accepted as input.
export function measurePdfTextBlock(font:Font,state:TextState,layout:PdfTextBlockOptions,
    owner?:{model:object;target:string}) {
  if (!layout || !Number.isFinite(layout.indent) || !Number.isFinite(layout.lineHeight) || !['left','center','right','justify'].includes(layout.align)
    || typeof layout.text!=='string' || !layout.text.trim() || layout.text.length>4000 ||
    !Number.isFinite(layout.width)||layout.width<1||layout.width>14400||
    !Number.isFinite(layout.height)||layout.height<1||layout.height>14400||
    !(state.horizontalScale>0)||!(state.fontSize>0)) throw new Error('PDF 文字块的范围或排版参数无效。');
  if(layout.spacing!==undefined) {
    if (!Number.isFinite(layout.spacing) || layout.spacing< -state.fontSize*.5 || layout.spacing>300)
      throw new RangeError('字距不能小于负半个字号或超过 300 pt。');
    state={...state,charSpacing:layout.spacing};
  }
  const normalized=layout.text.replace(/\r\n?/gu,'\n').replace(/\t/gu,'    ');
  const paragraphs=normalized.split('\n');
  if (normalized.length>4000 || layout.paragraphs!==undefined &&
      (!Array.isArray(layout.paragraphs)||layout.paragraphs.length!==paragraphs.length))
    throw new Error('PDF 段落数量与内容不一致。');
  const params=paragraphs.map((_,i)=>paragraphSettings(layout,i));
  const key=owner ? JSON.stringify([owner.target,font.resourceId,font.displayName,font.fingerprint?.(),
    state.fontSize,state.horizontalScale,state.charSpacing,state.wordSpacing,layout.width,layout.height,params]) : '';
  const memo=owner && layouts.get(owner.model);
  const prior=memo?.key===key ? memo : undefined;
  const sources=prior?.text.split('\n');
  const lines:Line[]=[],rows:Line[][]=[];
  let cursor=0,y=0,processed=0,firstChanged=0,stop=0;
  const widthOf=(text:string)=>{
    const codes=encodePdfTextForFont(text,font);
    const width=decodeAndMeasurePdfText(codes,font,state).advance;
    // Tc advances the final pen too. The alignment box ends at the last glyph.
    return {codes,width:Math.max(0,width-(text && layout.spacing!==undefined ? state.charSpacing*state.horizontalScale/100 : 0))};
  };
  for(const [n,paragraph] of paragraphs.entries()) {
    const settings=itemAt(params,n);
    const {lineHeight,align,indent,hanging}=settings;
    y+=settings.before;
    const local:Line[]=[];
    rows.push(local);
    const inset=()=>local.length?hanging:indent;
    const limit=()=>layout.width-inset();
    const priorLines=prior?.rows[n];
    const old=sources?.[n];
    let offset=0;
    const place=(row:Line)=>{
      const current={...row,start:cursor+offset,end:cursor+offset+row.text.length,y:-y};
      lines.push(current);local.push(current);
      offset+=row.text.length;
      y+=lineHeight;
    };
    function add(text:string,final:boolean,guard='') {
      if(!processed)firstChanged=lines.length+1;
      processed++;stop=lines.length+1;
      const {codes,width}=widthOf(text);
      const space=Math.max(0,limit()-width);
      const x=inset()+(align==='right'?space:align==='center'?space/2:0);
      const row:Line={paragraph:n,start:0,end:0,guard,text,codes,width,final,dividedWord:false,x,y:0};
      if(align==='justify'&&!final&&space>.02){
        // Kern only between intact line-break units. Never write alignment
        // spaces into the strings, stretch punctuation clusters or split words.
        const fragments=text.includes(' ')?text.split(/(?<=[ ])(?=[^ ])/u):
          /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text)?pdfLineBreakUnits(text):[];
        if(fragments.length>1) {
          const delta=-space/(fragments.length-1)*1000/state.fontSize/(state.horizontalScale/100);
          row.justified=fragments.flatMap((piece,i)=>i?[delta,widthOf(piece).codes]:[widthOf(piece).codes]);
          row.width=limit();
        }
      }
      place(row);
    }
    if(old===paragraph && priorLines) {
      priorLines.forEach(place);
    } else {
      const units=pdfLineBreakUnits(paragraph);
      let end=0;
      const boundaries=new Set(units.map(token=>end+=token.length));
      // A previous wrap also depends on the first unit that did not fit.
      // Check that unit, including its boundary, before skipping a prefix.
      if(priorLines)for(const row of priorLines) {
        const proof=row.text+row.guard;
        if(row.final || !row.guard || !paragraph.startsWith(proof,offset) || !boundaries.has(offset+proof.length))break;
        place(row);
      }
      const tail=new Map<number,number>();
      if(old!==undefined && priorLines) {
        let left=paragraph.length;
        for(let i=priorLines.length-1;i>=1;i--){
          left-=itemAt(priorLines, i).text.length;
          tail.set(left,i);
        }
      }
      const reuseTail=()=>{
        const index=tail.get(offset);
        if(index===undefined||!old||!priorLines||!local.length||!old.endsWith(paragraph.slice(offset)))return false;
        priorLines.slice(index).forEach(place);
        return true;
      };
      let line='',spaces='',stable=false;
      for (const unit of pdfLineBreakUnits(paragraph.slice(offset))) {
        if (/^ +$/u.test(unit)) {spaces+=unit;continue;}
        const joined=line+spaces+unit;
        if(line && widthOf(joined).width>limit()+.001){
          let keep=spaces.length;
          if(keep&&widthOf(line+spaces).width>limit()+.001) {
            let from=0,to=keep;
            while(from<to) {
              const mid=Math.ceil((from+to)/2);
              if(widthOf(line+spaces.slice(0,mid)).width<=limit()+.001)from=mid;
              else to=mid-1;
            }
            keep=from;
          }
          const rest=spaces.slice(keep)+unit;
          add(line+spaces.slice(0,keep),false,rest);
          if(reuseTail()){stable=true;break;}
          line=rest;
        } else line=joined;
        spaces='';
      }
      if(!stable)add(line+spaces,true);
    }
    cursor+=paragraph.length+1;
    y+=settings.after;
  }
  const usedWidth=Math.max(...lines.map(l=>l.x+l.width));
  const usedHeight=y-itemAt(params,params.length-1).lineHeight+state.fontSize;
  const work={strategy:prior?'incremental':'full',firstChanged,processed,stop,reused:lines.length-processed,
    stableAfter:processed && stop<lines.length?stop:undefined};
  if(owner)layouts.set(owner.model,{key,text:normalized,rows:structuredClone(rows)});
  // Offsets share the normalized UTF-16 coordinates used by line selection.
  // Report entire line-break units: clipping midway through a glyph is not a
  // legal partial fit. Preserve empty trailing paragraphs as caret ranges.
  const unfitted=lines.flatMap((line,index)=>{
    const across=line.x+line.width>layout.width+.01;
    const below=-line.y+state.fontSize>layout.height+.01;
    const trailing=index===lines.length-1 && usedHeight>layout.height+.01;
    if(!across&&!below&&!trailing)return [];
    return [{start:line.start,end:line.end,line:index,
      reason:across&&below?'both':across?'width':below?'height':'spacing'}];
  });
  return {lines,params,work,usedWidth,usedHeight,overflow:unfitted.length>0,unfitted};
}
