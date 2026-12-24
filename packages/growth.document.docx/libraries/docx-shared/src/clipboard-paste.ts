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
import { allowedFormat, clipboardHref, type ClipboardRun } from '@mokrew/document/clipboard';

// Pure DOCX fragment planning. The editor supplies random paragraph IDs;
// command sessions supply snapshot-scoped IDs. Never import the source OPC IDs.
type Fields = Record<string, unknown>;
const isObject = (value: unknown): value is Fields => value !== null && typeof value === 'object' && !isList(value);
const object = (value: unknown): Fields => isObject(value) ? value : {};
const stringValue = (value: unknown): string => ['number', 'boolean', 'string'].includes(typeof value) ? String(value) : '';

export type SelectedWordRange = { paragraphId: string; startOffset: number; endOffset: number };
const styleKey = (name: string) => name.normalize('NFKC').toLowerCase();

// Use logical list membership, never source document relationship IDs, when
// rebuilding copied paragraphs in a second document.
export type ClipboardList = {
  group: string;
  level: number;
  definition: {
    format: string; pattern: string; start: number; restart: number; suffix: string;
    indent: number; hanging: number; font?: string;
  };
};
type ListCommand = {
  kind:'word.editList'; action:'set'; scope:'selected'; startParagraphId:string; endParagraphId:string;
  listType:'bullet'|'number'; levels: ClipboardList['definition'][]; paragraphLevels:number[];
};
type StyleCommand = {
  kind:'word.createStyle'; styleId:string; name:string; styleType:'paragraph'|'character';
  quickFormat:boolean; runFormat: Fields; paragraphFormat?: Fields;
};
type SplitCommand = SelectedWordRange & { kind:'word.splitAtSelection'; newParagraphId:string };
type PasteCommand = ListCommand | StyleCommand | SplitCommand
  | SelectedWordRange & {kind:'word.editTextSelection'; styleMode:'source'|'destination'; runs:ClipboardRun[]}
  | {kind:'word.setParagraphFormat'; paragraphId:string; paragraphFormat:{styleId:string}}
  | {kind:'word.pasteTable'; afterParagraphId:string; text:string}
  | {kind:'word.insertImage'; paragraphId:string; offset:number; fileName:string; mimeType:'image/png'|'image/jpeg'|'image/gif';
      base64:string; width:number; height:number; alt?:string}
  | {kind:'word.insertBookmark'; name:string; startParagraphId:string; endParagraphId:string; startOffset:number; endOffset:number};
type Commands<T> = { push(...commands: T[]): number };

function paragraphAt(ids: string[], index: number) {
  const id = ids[index];
  if (!id) throw new TypeError('Invalid DOCX clipboard paragraph');
  return id;
}
export function serializeList(block:Fields | undefined) {
  if (!block?.numberingId || !block.numberingDefinition) return;
  const level = object(block.numberingDefinition);
  const format = object(level.paragraphFormat);
  const raw = object(block.listMarker).fieldCounters;
  const counters: readonly unknown[] = isList(raw) ? raw : [];
  const visible = block.listValue ?? counters[Number(block.numberingLevel??0)];
  return JSON.stringify({group:block.numberingId, level:block.numberingLevel ?? 0,
    format:level.format, pattern:level.levelText, start:visible??level.start, suffix:level.suffix,
    restart:level.restartAfterLevel === null ? 0 : typeof level.restartAfterLevel === 'number' ? level.restartAfterLevel+1 : undefined,
    indent:format.leftIndent, hanging:format.hangingIndent, font:object(level.textStyle).fontFamily});
}
export function clipboardList(value:string|null):ClipboardList | undefined {
  if (!value || value.length>2048) return;
  let data:Fields;
  try { const parsed: unknown = JSON.parse(value); data=object(parsed) } catch { return }
  const group=stringValue(data.group), level=Number(data.level);
  if (!/^\d{1,12}$/u.test(group) || !Number.isInteger(level) || level<0 || level>8) return;
  const within=(n:unknown,max:number,fallback:number)=>typeof n==='number' && Number.isFinite(n) && n>=0 && n<=max ? n : fallback;
  const indent=within(data.indent,720,(level+1)*24);
  const format=stringValue(data.format), suffix=stringValue(data.suffix);
  const clean=(v:unknown,max:number)=>stringValue(v).replace(/[\u0000-\u001f\u007f]/gu,'').slice(0,max);
  if (!['decimal','bullet','decimalEnclosedCircle','lowerLetter','upperLetter','lowerRoman','upperRoman','chineseCounting','chineseLegalSimplified'].includes(format)) return;
  const pattern=clean(data.pattern,80);
  if (!pattern) return;
  return {group,level,definition:{format,pattern,indent,hanging:within(data.hanging,indent,Math.min(18,indent)),
    font:clean(data.font,100), suffix:['space','nothing'].includes(suffix)?suffix:'tab',
    restart:Math.floor(within(data.restart,level,level)), start:Math.floor(within(data.start,2147483647,1))}};
}

export function pasteLists(commands:Commands<ListCommand>,ids:string[],lists:(ClipboardList|undefined)[],hasPrefix:boolean,hasSuffix:boolean) {
  if (ids.length!==lists.length) return;
  // A paragraph containing the existing start or end of the destination keeps its list.
  const end = ids.length - Number(hasSuffix);
  for (let i=Number(hasPrefix);i<end;) {
    const first=lists[i];
    if (!first) { i++; continue }
    const start=i, paragraphLevels:number[]=[];
    const levels:ClipboardList['definition'][]=Array.from({length:9},(_,k)=>({format:'decimal',pattern:'%'+(k+1)+'.',indent:(k+1)*24,
      hanging:18,start:1,restart:k,suffix:'tab'}));
    while (i<end) {
      const item=lists[i];
      if (!item || item.group !== first.group) break;
      i++;
      // The first copied item can be a continuation, e.g. 7/8 out of 1…10.
      if (!paragraphLevels.includes(item.level)) levels[item.level]=item.definition;
      paragraphLevels.push(item.level);
    }
    commands.push({kind:'word.editList',action:'set',scope:'selected',startParagraphId:paragraphAt(ids,start),endParagraphId:paragraphAt(ids,i-1),
      listType:first.definition.format==='bullet'?'bullet':'number',levels,paragraphLevels});
  }
}

function paragraphProperties(values:Fields = {}) {
  const clean:Fields = {};
  for(const [key,val] of Object.entries(values)) {
    if (['spaceBefore','spaceAfter','leftIndent','rightIndent','firstLineIndent','hangingIndent','lineSpacing'].includes(key)
        && typeof val==='number' && Number.isFinite(val) && Math.abs(val)<=1584) clean[key]=val;
    if (['bidi','keepWithNext','keepLines','widowControl','pageBreakBefore'].includes(key)
        && typeof val==='boolean') clean[key]=val;
    if (key==='alignment' && typeof val==='string' && ['left','right','center','justify','distribute','start','end'].includes(val)) clean[key]=val;
    if (key==='lineRule' && typeof val==='string' && ['auto','exact','atLeast'].includes(val)) clean[key]=val;
    if (key==='outlineLevel' && typeof val==='number' && Number.isInteger(val) && val>=0 && val<=9) clean[key]=val;
  }
  return clean;
}

function styleImporter(styles: WordClipboardStyle[], commands: Commands<StyleCommand>) {
  const lookup = new Map(styles.map(item => [item.type+':'+styleKey(item.name || item.id), item]));
  const used = new Set(styles.map(item => styleKey(item.id)));
  const normalized = (value:Fields) => Object.entries(value).sort(([first],[last]) => first.localeCompare(last));
  const signature = (run?:Fields,paragraph?:Fields) => JSON.stringify([normalized(allowedFormat(run??{})),normalized(paragraphProperties(paragraph))]);
  return (type:'paragraph'|'character', source:string, format:Fields, paragraphFormat?:Fields) => {
    let name = source.trim();
    if (!name || name.length>253 || /[\u0000-\u001f\u007f]/u.test(name)) throw new TypeError('Invalid pasted DOCX style name');
    const baseName = name, key = signature(format,paragraphFormat);
    let index = 1;
    let candidate = lookup.get(type+':'+styleKey(name));
    while (candidate && signature(candidate.runFormat,candidate.paragraphFormat)!==key) {
      name = baseName.slice(0,240) + ' (' + ++index + ')';
      candidate = lookup.get(type+':'+styleKey(name));
    }
    if (candidate) return candidate.id;
    const base = name.normalize('NFKC').replace(/[^\p{L}\p{N}_-]/gu,'').slice(0,120) || 'PastedStyle';
    let id = base, suffix = 1;
    while (used.has(styleKey(id))) id = base + ++suffix;
    used.add(styleKey(id));
    lookup.set(type+':'+styleKey(name), { id, name, type, runFormat: format, ...(paragraphFormat ? {paragraphFormat} : {}) });
    const runFormat = { ...format };
    // fontFamily is also the parser's display alias for a single rFonts
    // slot. Writing that alias sets the East Asian and complex slots too.
    if (runFormat.asciiFont || runFormat.eastAsiaFont || runFormat.complexScriptFont) delete runFormat.fontFamily;
    // Leave the complex-script size inherited when only w:sz was authored.
    if (runFormat.fontSize !== undefined && runFormat.complexScriptFontSize === undefined) runFormat.complexScriptFontSize = null;
    commands.push({ kind: 'word.createStyle', styleId: id, name, styleType: type, quickFormat: true, runFormat, ...(paragraphFormat ? {paragraphFormat} : {}) });
    return id;
  };
}

export function importedRuns(runs:ClipboardRun[],styles:WordClipboardStyle[],commands:Commands<StyleCommand>,
  importStyle=styleImporter(styles,commands)): ClipboardRun[] {
  return runs.map(({ named, format, text, href, symbol }) => {
    const run: ClipboardRun = { text, ...(symbol?{symbol}:{}), ...(format && Object.keys(format).length ? {format} : {}), ...(href ? { href } : {}) };
    if (!named) return run;
    // Do not bake CSS inherited from a named style into direct formatting.
    // Preserve explicit overrides, even if equal to the current style.
    const direct = { ...format, ...named.direct };
    for (const key of Object.keys(direct)) {
      if (direct[key] === named.format[key] && named.direct?.[key] === undefined) delete direct[key];
    }
    if (direct.asciiFont || direct.eastAsiaFont || direct.complexScriptFont) delete direct.fontFamily;
    if(Object.keys(direct).length)run.format=direct;
    else delete run.format;
    return { ...run, styleId: importStyle('character', named.name, named.format) };
  });
}

export type WordClipboardStyle = { id: string; type: string; name: string; runFormat?: Fields; paragraphFormat?: Fields };
export type Fragment = {
  completeList?:boolean;
  paragraphs:(Fields & {runs:ClipboardRun[]; paragraphStyle?: {name:string;runFormat?:Fields;paragraphFormat?:Fields}})[];
  tables:{after:number;rows:string[][]}[];
  images:{index:number;offset:number;mimeType:string;base64:string;width:number;height:number;alt?:string}[];
  marks:{begin:number;finish:number;start:number;end:number;name:string}[];
};
function imageType(value: string): value is 'image/png'|'image/jpeg'|'image/gif' {
  return value === 'image/png' || value === 'image/jpeg' || value === 'image/gif';
}

export function planWordFragment(fragment:Fragment,mode:'source'|'destination',selection:SelectedWordRange,
  styles:WordClipboardStyle[],hasSuffix:boolean,bookmarkNames:string[],paragraphId:()=>string,numberedTarget=false){
  const {paragraphs,tables,images,marks}=fragment;
  if(!isList(paragraphs)||!paragraphs.length||paragraphs.length>129||!isList(images)||!isList(marks)
      ||!isList(tables)||images.length+marks.length+tables.length>1000) throw new TypeError('Invalid DOCX clipboard fragment');
  const lengths=paragraphs.map(p=>{
    if(!isList(p.runs)) throw new TypeError('Missing DOCX clipboard runs');
    return p.runs.reduce((sum,r)=>{
      if(typeof r.text!=='string') throw new TypeError('Invalid DOCX clipboard text');
      return sum+r.text.length;
    },0);
  });
  const position=(index:number,offset:number)=>Number.isInteger(index)&&Number.isInteger(offset)
    && index>=0 && index<lengths.length && offset>=0 && offset<=(lengths[index]??-1);
  const commands:PasteCommand[]=[],items:ClipboardRun[]=[],ids=[selection.paragraphId];
  const used=new Set(bookmarkNames.map(name=>name.toLowerCase()));
  const names=new Map<string,string>();
  for(const {name,begin,finish,start,end} of marks){
    if(!position(begin,start)||!position(finish,end)||begin>finish||begin===finish && start>end
        ||typeof name!=='string'||!name||names.has(name.toLowerCase())) throw new TypeError('Invalid DOCX clipboard bookmark');
    let next=name,counter=1;
    while(used.has(next.toLowerCase()))next=name.slice(0,30)+'_'+counter++;
    used.add(next.toLowerCase());
    names.set(name.toLowerCase(),next);
  }
  const splits:SplitCommand[]=[];
  let prefix=selection.startOffset;
  const lists=paragraphs.map(p=>clipboardList(serializeList(p)??null));
  // Pasting entire list items at a numbered paragraph's end creates siblings.
  // Partial text selections still join the two endpoint paragraphs.
  if (numberedTarget && fragment.completeList===true && paragraphs.length>1 && lists.every(Boolean)
      && prefix>0 && prefix===selection.endOffset && !hasSuffix) {
    ids[0]=paragraphId();
    items.push({text:'\n'});
    splits.push({kind:'word.splitAtSelection',paragraphId:selection.paragraphId,
      startOffset:prefix,endOffset:prefix+1,newParagraphId:paragraphAt(ids,0)});
    prefix=0;
  }
  for(const [i,block] of paragraphs.entries()){
    let length=i?0:prefix;
    for(const run of block.runs){
      let href=clipboardHref(run.href??null);
      if(href?.startsWith('#'))href='#'+(names.get(href.slice(1).toLowerCase())??href.slice(1));
      const named = run.named;
      const symbol=run.symbol;
      if(symbol && (typeof symbol.fontFamily!=='string'||!symbol.fontFamily.trim()||symbol.fontFamily.length>255 ||
        /\p{Cc}/u.test(symbol.fontFamily)||!Number.isInteger(symbol.codePoint)||symbol.codePoint<0||symbol.codePoint>0x10ffff ||
        symbol.codePoint>=0xd800 && symbol.codePoint<=0xdfff || run.text!==String.fromCodePoint(symbol.codePoint)))
        throw new TypeError('Invalid DOCX clipboard symbol');
      items.push({ text:run.text, ...(href===undefined?{}:{href}), ...(symbol?{symbol:{fontFamily:symbol.fontFamily,codePoint:symbol.codePoint,
        ...(symbol.extended===true?{extended:true}:{})}}:{}), ...mode==='source' ? {
        format:allowedFormat(run.format??{}),
        ...(named?.name ? {named:{ name:named.name, format:allowedFormat(named.format??{}), direct:allowedFormat(named.direct??{}) }} : {}),
      } : {} });
      length+=run.text.length;
    }
    if(i<paragraphs.length-1){
      items.push({text:'\n'});
      const next=paragraphId();
      splits.push({kind:'word.splitAtSelection',paragraphId:paragraphAt(ids,i),startOffset:length,endOffset:length+1,newParagraphId:next});
      ids.push(next);
    }
  }
  const importStyle=styleImporter(styles,commands);
  const runs=importedRuns(items,styles,commands,importStyle);
  commands.push({kind:'word.editTextSelection',...selection,styleMode:mode,runs},...splits);
  // Preserve the destination paragraph style around partially replaced text.
  if(mode==='source') for (const [i,{paragraphStyle:style}] of paragraphs.entries()) {
    if(!style?.name || i===0 && prefix>0 || i===paragraphs.length-1 && hasSuffix) continue;
    const styleId=importStyle('paragraph',style.name,allowedFormat(style.runFormat??{}),paragraphProperties(style.paragraphFormat));
    commands.push({kind:'word.setParagraphFormat',paragraphId:paragraphAt(ids,i),paragraphFormat:{styleId}});
  }
  // Destination formatting continues an existing list when possible. An
  // unnumbered target still needs the list structure of copied paragraphs.
  if(mode==='source'||!numberedTarget)pasteLists(commands,ids,lists,prefix>0,hasSuffix);
  for(const {after,rows} of tables){
    if(!position(after,0)) throw new TypeError('Invalid DOCX clipboard table');
    commands.push({kind:'word.pasteTable',afterParagraphId:paragraphAt(ids,after),
      text:rows.map(row=>row.join('\t')).join('\n')});
  }
  for(const [i,{index,offset,mimeType,base64,width,height,alt}] of images.entries()){
    if(!position(index,offset)||!imageType(mimeType)||typeof base64!=='string'||base64.length%4!==0||!/^[A-Za-z0-9+/]+={0,2}$/u.test(base64)
        ||!(mimeType==='image/png'?base64.startsWith('iVBORw0KGgo'):mimeType==='image/jpeg'?base64.startsWith('/9j/')
          :mimeType==='image/gif' && /^R0lGOD[ld]h/u.test(base64))) {
      throw new TypeError('Invalid DOCX clipboard picture');
    }
    const ext=mimeType==='image/jpeg'?'jpg':mimeType.slice(6);
    commands.push({kind:'word.insertImage',paragraphId:paragraphAt(ids,index),offset:offset+(index===0?prefix:0),
      fileName:'Clipboard image '+(i+1)+'.'+ext,mimeType,base64,width,height,...(alt!==undefined?{alt}:{})});
  }
  for(const mark of marks) {
    const name = names.get(mark.name.toLowerCase());
    if (!name) throw new TypeError('Invalid DOCX clipboard bookmark');
    commands.push({kind:'word.insertBookmark',name,
    startParagraphId:paragraphAt(ids,mark.begin),endParagraphId:paragraphAt(ids,mark.finish),
    startOffset:mark.start+(mark.begin===0?prefix:0),endOffset:mark.end+(mark.finish===0?prefix:0)});
  }
  return commands;
}
