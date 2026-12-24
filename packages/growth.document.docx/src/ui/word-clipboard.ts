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
import { finite, flag, isObject, list, optional, shape, text } from '@mokrew/contracts/response-checks';
import { cloneWordElement } from './word-dom.js';
import { newWordParagraphId } from './word-paragraphs.js';
import { type ClipboardRun, allowedFormat } from '@mokrew/document/clipboard';
import { officeClipboardRuns, normalizeNewlines, qualifiedImages, type OfficePasteMode, type OfficeClipboardData } from '@mokrew/document/ui/office-clipboard';
import { clipboardList, serializeList, pasteLists, importedRuns, planWordFragment,
  type ClipboardList, type Fragment, type SelectedWordRange, type WordClipboardStyle } from '@mokrew/docx-shared/clipboard-paste';
import type { Fields } from '@mokrew/contracts/field-values';
import { decodeBase64, officeLabel } from '@mokrew/workbench/ui/values';
import { optionalField, itemAt, object } from '@mokrew/contracts/field-values';
import { countWordText, plainWordRange } from './word-reading-tools.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function wordClipboardEvent(source: DataTransfer): OfficeClipboardData {
  return { plain: source.getData('text/plain'), html: source.getData('text/html'),
    images: [...source.files].filter(file => qualifiedImages.has(file.type)) };
}

// Chromium supports this permission although it is absent from PermissionName.
declare global {
  interface Permissions {
    query(permission: {name:'clipboard-read'}): Promise<PermissionStatus>;
  }
}

// Right-click must not request access or decode clipboard contents.
// Unknown availability retains the normal user-initiated Paste action.
export async function wordPasteFormats(allowImages: boolean) {
  try {
    if (!navigator.clipboard?.read || !navigator.permissions?.query) return;
    const access = await navigator.permissions.query({ name: 'clipboard-read' });
    if (access.state !== 'granted') return;
    const items = await navigator.clipboard.read();
    const types = new Set(items.flatMap(item => [...item.types]));
    const plain = types.has('text/plain'), rich = types.has('text/html');
    const image=allowImages && [...types].some(type=>qualifiedImages.has(type));
    return {plain,rich,image,any:plain || rich || image};
  } catch { return undefined }
}

// Public clipboard data is an ordinary PNG. A local opaque marker lets a
// second DOCX tab recover the authored metrics without trusting HTML fields.
let pictureCopy:{token:string;properties:Fields}|undefined;
export async function copyWordPicture(picture:Fields,asset:{mime:string;base64:string},workspace:string|undefined){
  const bytes=decodeBase64(asset.base64);
  let png=new Blob([bytes],{type:asset.mime});
  if(png.type!=='image/png'){
    const image=await createImageBitmap(png);
    try{
      const canvas=new OffscreenCanvas(image.width,image.height);
      const ctx=canvas.getContext('2d');
      if(!ctx)throw new Error('Could not prepare the copied picture');
      ctx.drawImage(image,0,0);
      png=await canvas.convertToBlob({type:'image/png'});
    }finally{image.close()}
  }
  if(png.size>10_000_000)throw new RangeError('Clipboard image exceeds the DOCX image limit');
  const token=crypto.randomUUID(),properties:Fields={lockAspect:picture.lockAspect===true};
  for(const key of ['width','height','rotation','alt','crop','pictureStyle','cropShape','flipH','flipV']){
    if(picture[key]!==undefined)properties[key]=picture[key];
  }
  const html='<div data-mokrew-image="'+token+'"></div>';
  const marker=new Blob([html],{type:'text/html'});
  await navigator.clipboard.write([new ClipboardItem({'image/png':png,'text/html':marker})]);
  pictureCopy={token,properties};
  captureWordCopy(workspace,{plain:'',html,images:[png]})();
}

export async function clipboardPictureData(image:Blob){
  if((image.type!=='image/jpeg' && image.type!=='image/png' && image.type!=='image/gif')||!image.size||image.size>10_000_000)throw new Error('Unsupported clipboard image');
  const base64=await new Promise<string>((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve(String(reader.result).split(',',2)[1]??'');
    reader.onerror=()=>reject(reader.error);
    reader.readAsDataURL(image);
  });
  return {base64,mimeType:image.type} as const;
}

export function setWordClipboardStyle(node: HTMLElement, styles: WordClipboardStyle[], id: string, appearance: Fields): void {
  const style = styles.find(item => item.id === id && item.type === 'character');
  if (!style) return;
  const format = allowedFormat(style.runFormat ?? {});
  const direct = allowedFormat(object(appearance.directFormat));
  node.dataset.echoWordStyle = JSON.stringify({ name: style.name || style.id, format, direct });
}

export function wordClipboardMarkup(selection: Selection | null, nodes?:ReadonlyMap<string,Fields>): string {
  if (!selection?.rangeCount || selection.isCollapsed) return '';
  const range = selection.getRangeAt(0);
  const owner = (node: Node) => (node instanceof Element ? node : node.parentElement)?.closest('p[data-paragraph]');
  const first = owner(range.startContainer), last = owner(range.endContainer);
  const root = first?.closest<HTMLElement>('.document-body');
  if (first && last && root?.contains(last) && first !== last) {
    return '<div data-echo-word-selection>' + bodyMarkup(root, range, nodes) + '</div>';
  }
  return wordClipboardRangeMarkup(range);
}

function wordClipboardRangeMarkup(range: Range): string {
  const wrapper = document.createElement('div');
  wrapper.append(range.cloneContents());
  for (const decoration of wrapper.querySelectorAll('button,textarea,input,select,rt,[hidden],[aria-hidden="true"],[data-word-story],.word-page-story,.word-page-notes,[data-word-repeated-header]')) {
    decoration.remove();
  }
  if (range.commonAncestorContainer instanceof Text && range.commonAncestorContainer.parentElement) {
    const parent = range.commonAncestorContainer.parentElement;
    const inserted = cloneWordElement(parent, Element);
    inserted.append(...wrapper.childNodes);
    wrapper.append(inserted);
  }
  const ancestor = range.commonAncestorContainer;
  const link = (ancestor instanceof Element ? ancestor : ancestor.parentElement)?.closest('a.office-word-link');
  if (link && !wrapper.querySelector('a')) {
    const copy = cloneWordElement(link, Element);
    copy.append(...wrapper.childNodes);
    return copy.outerHTML;
  }
  return wrapper.innerHTML;
}

function bodyMarkup(documentBody: HTMLElement, range: Range, nodes?:ReadonlyMap<string,Fields>): string {
  const parts: { id?: string; html: string }[] = [];
  for (const paragraph of documentBody.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
    if (paragraph.closest('[data-word-story], .word-page-story, .word-page-notes, [hidden], [data-word-repeated-header]') || !range.intersectsNode(paragraph)) continue;
    const fragment = document.createRange();
    fragment.selectNodeContents(paragraph);
    if (paragraph.contains(range.startContainer)) fragment.setStart(range.startContainer, range.startOffset);
    if (paragraph.contains(range.endContainer)) fragment.setEnd(range.endContainer, range.endOffset);
    const prior = parts.at(-1);
    const id = paragraph.dataset.paragraph;
    const markup = wordClipboardRangeMarkup(fragment);
    if (prior && id && prior.id === id && paragraph.dataset.wordFragmentStart) prior.html += markup;
    else if (!fragment.collapsed || !paragraph.textContent) parts.push({ ...optionalField('id', id), html: markup });
  }
  return parts.map(part => {
    const list = part.id && serializeList(nodes?.get(part.id));
    if (!list) return '<div>'+part.html+'</div>';
    const paragraph = document.createElement('div');
    paragraph.dataset.echoWordList = list;
    return paragraph.outerHTML.replace('</div>',()=>part.html+'</div>');
  }).join('');
}

export function createWordCopySelection(app: Workbench, documentBody: HTMLElement, options: {
  edit: (ranges: readonly Range[], action: 'delete' | 'bold' | 'italic' | 'font' | 'replace', value?:string) => (() => Promise<void>) | undefined;
  locked: (ranges:readonly Range[])=>number;
  notify: (description:string) => void;
}) {
  const label = (chinese: string, english: string) => officeLabel(app, [chinese, english]);
  const key = 'word-copy-selection';
  const ranges: Range[] = [];
  const backwards=new WeakSet<Range>();
  let activeRange:Range|undefined;
  let additive=false;
  let highlight: Highlight | undefined;
  const isBodyPosition = (node: Node) => documentBody.contains(node)
    && !(node instanceof Element ? node : node.parentElement)?.closest('[data-word-story], .word-page-story, .word-page-notes, [hidden], [data-word-repeated-header]');
  const validRange = (range: Range) => !range.collapsed && isBodyPosition(range.startContainer) && isBodyPosition(range.endContainer);

  const summary = () => {
    if (!ranges.length) return '';
    const count=ranges.reduce((sum,r)=>sum+countWordText(plainWordRange(documentBody,r)),0);
    const locked=options.locked(ranges);
    return label('已收集选区','Collected selections')+' · '+ranges.length+' · '+label('字数 ','Words ')+count+
      (locked?' · '+label('只读 ','Read-only ')+locked:'');
  };
  function paint(): void {
    options.notify(summary());
    if (!CSS.highlights) return;
    if (ranges.length) {
      highlight = new Highlight(...ranges);
      CSS.highlights.set(key, highlight);
    } else if (highlight && CSS.highlights.get(key) === highlight) CSS.highlights.delete(key);
  }

  function clear(): void {
    ranges.length = 0;
    activeRange=undefined;
    additive=false;
    paint();
    highlight = undefined;
  }

  function collect(range: Range,backward=false): void {
    activeRange=range.cloneRange();
    if(backward)backwards.add(activeRange);
    ranges.push(activeRange);
    ranges.sort((first, second) => first.compareBoundaryPoints(Range.START_TO_START, second));
    let next = 1;
    while (next < ranges.length) {
      const previous = itemAt(ranges, next - 1);
      const current = itemAt(ranges, next);
      if (previous.comparePoint(current.startContainer, current.startOffset) > 0) next++;
      else {
        if (previous.comparePoint(current.endContainer, current.endOffset) > 0) previous.setEnd(current.endContainer, current.endOffset);
        if(activeRange===current)activeRange=previous;
        if(activeRange===previous){
          if(backward)backwards.add(previous);else backwards.delete(previous);
        }
        ranges.splice(next, 1);
      }
    }
    paint();
  }

  // The collection menu intentionally survives clicks elsewhere. A modifier
  // drag instead binds format commands to the live selection until it changes.
  function formattingRanges() {
    if (!additive || !activeRange || !ranges.every(validRange)) return;
    const live = documentBody.ownerDocument.getSelection();
    if (!live?.rangeCount || live.isCollapsed) return;
    const current = live.getRangeAt(0);
    if (activeRange.compareBoundaryPoints(Range.START_TO_START,current)===0 &&
        activeRange.compareBoundaryPoints(Range.END_TO_END,current)===0) return ranges;
    return undefined;
  }

  function extend(start:PointerEvent, allowed:(ranges:readonly Range[])=>boolean) {
    const modifier=navigator.platform.startsWith('Mac') ? start.metaKey&&!start.ctrlKey : start.ctrlKey&&!start.metaKey;
    if (!modifier || start.altKey || start.shiftKey || start.pointerType!=='mouse') {
      if (additive) clear();
      return;
    }
    const live=documentBody.ownerDocument.getSelection();
    if (!live?.rangeCount || live.isCollapsed || !(start.target instanceof Element) ||
        !start.target.closest('p[data-word-paper-text]') || start.target.closest('button,a,input,textarea,select,[data-word-cell]')) return;
    const prior=live.getRangeAt(0).cloneRange(), backward=live.direction==='backward';
    if (!validRange(prior)) return;
    const previous=formattingRanges();
    return (end:PointerEvent)=>{
      if (end.pointerId!==start.pointerId || Math.hypot(end.clientX-start.clientX,end.clientY-start.clientY)<4
          || !live.rangeCount || live.isCollapsed || !validRange(prior)) return;
      const next=live.getRangeAt(0);
      if (!validRange(next) || !allowed([...(previous??[prior]),next])) return;
      if (!previous) { clear(); collect(prior,backward) }
      collect(next,live.direction==='backward');
      additive=ranges.length>1;
    };
  }

  async function copy(selected: readonly Range[]): Promise<void> {
    const whole = selected.filter(validRange).map(range => ({
      text: plainWordRange(documentBody, range),
      html: bodyMarkup(documentBody, range),
    })).filter(part => part.text);
    if (!whole.length) return;
    const plain = whole.map(part => part.text).join('\n');
    const html = '<div data-echo-word-selection>' + whole.map(part => part.html).join('') + '</div>';
    await navigator.clipboard.write([new ClipboardItem({
      'text/plain': new Blob([plain], { type: 'text/plain' }),
      'text/html': new Blob([html], { type: 'text/html' }),
    })]);
  }

  function open(anchor: HTMLElement): void {
    const selection = document.getSelection();
    const selected = selection?.rangeCount ? selection.getRangeAt(0) : undefined;
    const active = document.activeElement;
    const separateEditor = active !== documentBody && active?.matches('textarea, input, [contenteditable]')
      && !(documentBody.contains(active) && active.matches('[data-word-paper-text]'));
    const backward=!!selected && (selection?.anchorNode!==selected.startContainer||selection.anchorOffset!==selected.startOffset);
    const current = !separateEditor && selected
      && validRange(selected) && plainWordRange(documentBody, selected) ? selected.cloneRange() : undefined;
    for (let index = ranges.length - 1; index >= 0; index--) if (!validRange(itemAt(ranges, index))) ranges.splice(index, 1);
    paint();
    const edit = (action: 'delete' | 'bold' | 'italic') => options.edit(ranges, action);
    const erase = edit('delete'), emphasize = edit('bold'), slant = edit('italic');
    const unavailable = options.locked(ranges) ? label('已收集选区包含只读文字。可复制，不能批量修改。','Collected ranges include read-only text. Copying is available, editing is disabled.')
      : label('收集同一段内可编辑的文字范围。', 'Collect editable text ranges contained within individual paragraphs.');
    app.popups.menu(anchor, [
      { label: label('复制当前正文选区', 'Copy current body selection'), icon: 'copy', disabled: !current,
        run: () => { if (current) app.act(() => copy([current])) } },
      { label: label('收集当前选区', 'Collect current selection'), icon: 'plus', disabled: !current,
        run: () => { if (current && validRange(current)) collect(current,backward) } },
      { label: label('复制已收集选区', 'Copy collected selections'), icon: 'copy', disabled: !ranges.length,
        run: () => app.act(async () => { await copy(ranges); clear() }) },
      ...(ranges.length ? [
        { label: label('加粗已收集选区', 'Bold collected selections'), icon: 'bold', disabled: !emphasize,
          disabledReason: unavailable, separated: true, run: () => { if (emphasize) app.act(emphasize) } },
        { label: label('已收集选区字体','Font for collected selections'), icon:'type',disabled:!emphasize,disabledReason:unavailable,
          run:()=>app.form(anchor,[{id:'font',label:label('字体','Font')}],async values=>{
            const font=values.font?.trim();
            if (!font || font.length>255 || /[\r\n\0]/u.test(font)) throw new Error(label('请输入有效字体名称。','Enter a valid font name.'));
            const apply=options.edit(ranges,'font',font);
            if (apply) await apply();
          }) },
        { label: label('倾斜已收集选区', 'Italicize collected selections'), icon:'italic', disabled: !slant,
          disabledReason: unavailable, run: () => { if (slant) app.act(slant) } },
        { label: label('替换已收集选区','Replace collected selections'),icon:'replace',disabled:!erase,disabledReason:unavailable,
          run:()=>app.form(anchor,[{id:'replacement',label:label('替换为','Replace with')}],async values=>{
            const replace=options.edit(ranges,'replace',values.replacement??'');
            if(replace)await replace();
          }) },
        { label: label('删除已收集选区', 'Delete collected selections'), icon: 'trash-2', disabled: !erase,
          disabledReason: unavailable, run: () => { if (erase) app.act(erase) } },
      ] : []),
      { label: label('矩形文本选区', 'Rectangular text selection'), icon: 'box-select', disabled: true,
        disabledReason: label('纸面当前按连续文字范围选取，多个位置可逐段收集。', 'The paper selects text in reading order. Collect separate ranges to act on multiple locations.'),
        run: () => {} },
      { label: label('清空已收集选区', 'Clear collected selections'), icon: 'x', disabled: !ranges.length, run: clear },
    ], { caption: summary() || label('已收集选区','Collected selections')+' · 0' });
  }

  function restore(items:readonly {range:Range;backward?:boolean;active:boolean}[],joined=false){
    if(items.some(item=>!validRange(item.range)))return;
    ranges.length=0;
    additive=joined;
    for(const {range,backward,active} of items){
      ranges.push(range);
      if(backward)backwards.add(range);
      if(active)activeRange=range;
    }
    paint();
  }
  return { open, clear, summary, restore, extend, formattingRanges, backward:(range:Range)=>backwards.has(range), active:(range:Range)=>range===activeRange };
}

// Ordinary paste can only resolve the most recent clipboard marker.
// History keeps older fragments private to the original in-memory entry.
let transfer:{key:string;data:Promise<Fragment|undefined>}|undefined;
type CopyEntry = {workspace?:string; value:OfficeClipboardData; size:number;
  fragment?:NonNullable<typeof transfer>; picture?:NonNullable<typeof pictureCopy>};
const copies:CopyEntry[] = [];
const maxCopySize = 16_000_000;

export function wordCopyHistory(workspace?:string) {
  return copies.filter(entry=>entry.workspace===workspace).map(entry=>entry.value);
}

export function clearWordCopies(workspace?:string) {
  for (let i=copies.length-1;i>=0;i--) if (itemAt(copies, i).workspace===workspace) copies.splice(i,1);
}

function trimCopies() {
  let size=0;
  const end=copies.findIndex((entry,index)=>index>=12 || (size+=entry.size)>maxCopySize);
  if (end>=0) copies.length=end;
}

// Capture the marker before an asynchronous write. A rejected system copy
// must not be displayed as a successful history entry.
export function captureWordCopy(workspace:string|undefined, value:OfficeClipboardData) {
  const {plain,html='',images=[]}=value;
  const size=(plain.length+html.length)*2+images.reduce((total,blob)=>total+blob.size,0);
  const fragment=transfer && html.includes('data-mokrew-clip="'+transfer.key+'"') ? transfer : undefined;
  const picture=pictureCopy && html.includes('data-mokrew-image="'+pictureCopy.token+'"') ? pictureCopy : undefined;
  return ()=>{
    if (!size || size>maxCopySize) return;
    const entry:CopyEntry={...optionalField('workspace', workspace),value,size,...optionalField('fragment', fragment),...optionalField('picture', picture)};
    copies.unshift(entry);
    trimCopies();
    if (fragment) void fragment.data.then(data=>{
      if (!data || !copies.includes(entry)) return;
      entry.size+=JSON.stringify(data).length*2;
      if (entry.size>maxCopySize) copies.splice(copies.indexOf(entry),1);
      else trimCopies();
    });
  };
}

// Only the locally captured transfer token carries this structured payload.
// Validate the engine response before letting any tab reuse the fragment.
const clipboardRun=shape<ClipboardRun>({
  text, href:optional(text), styleId:optional(text), paragraphBreak:optional(flag),
  symbol:optional(shape({codePoint:finite,fontFamily:text,extended:optional(flag)})), format:optional(isObject),
  named:optional(shape({name:text,format:isObject,direct:optional(isObject)})),
});
const clipboardParagraph=shape({
  runs:list(clipboardRun),
  paragraphStyle:optional(shape({name:text,runFormat:optional(isObject),paragraphFormat:optional(isObject)})),
});
const isFragment=shape<Fragment>({
  completeList:optional(flag), paragraphs:list(clipboardParagraph),
  tables:list(shape({after:finite,rows:list(list(text))})),
  images:list(shape({index:finite,offset:finite,mimeType:text,base64:text,width:finite,height:finite,alt:optional(text)})),
  marks:list(shape({begin:finite,finish:finite,start:finite,end:finite,name:text})),
});
export function rememberWordFragment(html:string, read?:()=>Promise<unknown>):string {
  transfer=undefined;
  if(!read||!html)return html;
  const key=crypto.randomUUID();
  transfer={key,data:read().then(data=>isFragment(data) ? data : undefined).catch(()=>undefined)};
  // Preserve the top-level selection marker for HTML-only transfers, including
  // numbered paragraphs pasted after the source document has closed.
  const marker = '<div data-mokrew-clip="'+key+'"';
  return html.startsWith('<div data-echo-word-selection>')
    ? marker + html.slice(4) : marker + '>' + html + '</div>';
}

async function fragmentCommands(clipboard:OfficeClipboardData,mode:OfficePasteMode,selection:SelectedWordRange,
  styles:WordClipboardStyle[],hasSuffix:boolean,bookmarkNames:string[],numberedTarget:boolean){
  const current=()=>copies.find(entry=>entry.value===clipboard)?.fragment ?? transfer;
  const item=current();
  if(mode==='plain'||!item||!clipboard.html?.includes('data-mokrew-clip="'+item.key+'"'))return;
  const fragment=await item.data;
  if(!fragment||item!==current())return;
  return planWordFragment(fragment,mode,selection,styles,hasSuffix,bookmarkNames,newWordParagraphId,numberedTarget);
}

export async function wordPasteCommands(clipboard: OfficeClipboardData, mode: OfficePasteMode, selection: SelectedWordRange,
  styles: WordClipboardStyle[], hasSuffix=false, bookmarkNames?:string[], numberedTarget=false): Promise<WordDocumentEditCommand[]> {
  if(bookmarkNames){
    const batch=await fragmentCommands(clipboard,mode,selection,styles,hasSuffix,bookmarkNames,numberedTarget);
    if(batch)return batch;
  }
  const commands: WordDocumentEditCommand[] = [];
  let offset = selection.startOffset;
  let consumed = false;
  const lists:(ClipboardList|undefined)[]=[];
  const formatted = mode !== 'plain' && clipboard.html ? officeClipboardRuns(clipboard.html, mode,
    node => lists.push(clipboardList(node.getAttribute('data-echo-word-list')))) : [];
  const plain = normalizeNewlines(clipboard.plain);
  if (formatted.length) {
    const runs = importedRuns(formatted, styles, commands);
    commands.push({ kind: 'word.editTextSelection', ...selection, styleMode: mode, runs });
    if (!clipboard.images?.length) {
      let at = selection.startOffset;
      let paragraphId = selection.paragraphId;
      const ids = [paragraphId];
      for (const run of formatted) {
        if (run.paragraphBreak) {
          const newParagraphId = newWordParagraphId();
          commands.push({ kind: 'word.splitAtSelection', paragraphId, startOffset: at, endOffset: at + 1, newParagraphId });
          paragraphId = newParagraphId;
          ids.push(paragraphId);
          at = 0;
        } else at += run.text.length;
      }
      if (lists.some(Boolean)) pasteLists(commands,ids,lists,selection.startOffset>0,hasSuffix);
    }
    offset += runs.reduce((total, item) => total + item.text.length, 0);
    consumed = true;
  } else if (plain) {
    commands.push({ kind: 'word.editTextSelection', ...selection, text: plain });
    if (mode === 'plain' || !clipboard.images?.length) {
      const lines = plain.split('\n');
      let paragraphId = selection.paragraphId;
      for (const [index, line] of lines.slice(0, -1).entries()) {
        const at = line.length + (index ? 0 : selection.startOffset);
        const newParagraphId = newWordParagraphId();
        commands.push({ kind:'word.splitAtSelection', paragraphId, startOffset:at, endOffset:at+1, newParagraphId });
        paragraphId = newParagraphId;
      }
    }
    offset += plain.length;
    consumed = true;
  }
  if (mode === 'plain') return commands;
  for (const [index, image] of (clipboard.images ?? []).entries()) {
    if ((image.type !== 'image/jpeg' && image.type !== 'image/png' && image.type !== 'image/gif') || image.size <= 0 || image.size > 10_000_000) continue;
    const picture = await createImageBitmap(image);
    const scale = Math.min(1, 420 / Math.max(picture.width, picture.height));
    const width = Math.max(1, Math.round(picture.width * scale)) * .75;
    const height = Math.max(1, Math.round(picture.height * scale)) * .75;
    picture.close();
    if (!consumed && selection.endOffset > selection.startOffset) {
      commands.push({ kind: 'word.editTextSelection', ...selection, text: '' });
      consumed = true;
    }
    const {base64}=await clipboardPictureData(image);
    const copied=copies.find(entry=>entry.value===clipboard)?.picture ?? pictureCopy;
    const original=mode==='source'&&index===0&&copied&&clipboard.html?.includes('data-mokrew-image="'+copied.token+'"')
      ? copied.properties : {};
    const suffix = image.type === 'image/jpeg' ? 'jpg' : image.type.slice(6);
    commands.push({ kind: 'word.insertImage', paragraphId: selection.paragraphId, offset, mimeType: image.type,
      fileName: 'Clipboard image ' + (index + 1) + '.' + suffix, base64, width, height, ...original });
  }
  return commands;
}
