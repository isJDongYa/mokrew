import { allowedFormat, clipboardHref, clipboardList, serializeList, pasteLists, importedRuns, planWordFragment,
  type ClipboardList, type ClipboardRun, type Fragment, type SelectedWordRange, type WordClipboardStyle } from '@mokrew/document/docx/clipboard-paste';
export type { WordClipboardStyle } from '@mokrew/document/docx/clipboard-paste';
import type { Fields } from './office-ribbon.js';
import { officeLabel, object } from './office-ribbon.js';
import { countWordText, plainWordRange } from './word-reading-tools.js';
import type { Workbench } from './web.js';

export type WordPasteMode = 'source' | 'destination' | 'plain';
export type WordClipboardData = { plain: string; html?: string; images?: Blob[] };

const qualifiedImages = new Set(['image/png', 'image/jpeg', 'image/gif']);
const blocks = new Set(['P', 'DIV', 'PRE', 'LI', 'BLOCKQUOTE', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'TR']);
const ignored = new Set(['SCRIPT', 'STYLE', 'META', 'LINK', 'HEAD', 'TEMPLATE', 'IFRAME', 'OBJECT', 'EMBED', 'SVG']);
const normalizeNewlines = (text: string) => text.replace(/\r\n?/gu, '\n');
export function wordClipboardEvent(source: DataTransfer): WordClipboardData {
  return { plain: source.getData('text/plain'), html: source.getData('text/html'),
    images: [...source.files].filter(file => qualifiedImages.has(file.type)) };
}

// Right-click must not request access or decode clipboard contents.
// Unknown availability retains the normal user-initiated Paste action.
export async function wordPasteFormats(allowImages: boolean) {
  try {
    if (!navigator.clipboard?.read || !navigator.permissions?.query) return;
    const access = await navigator.permissions.query({ name: 'clipboard-read' as PermissionName });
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
export async function copyWordPicture(picture:Fields,asset:{mime:string;base64:string}){
  const bytes=Uint8Array.from(atob(asset.base64),ch=>ch.charCodeAt(0));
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
  const marker=new Blob(['<div data-mokrew-image="'+token+'"></div>'],{type:'text/html'});
  await navigator.clipboard.write([new ClipboardItem({'image/png':png,'text/html':marker})]);
  pictureCopy={token,properties};
  return {plain:'',html:await marker.text(),images:[png]};
}

export async function clipboardPictureData(image:Blob){
  if(!qualifiedImages.has(image.type)||!image.size||image.size>10_000_000)throw new Error('Unsupported clipboard image');
  const base64=await new Promise<string>((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve(String(reader.result).split(',',2)[1]??'');
    reader.onerror=()=>reject(reader.error);
    reader.readAsDataURL(image);
  });
  return {base64,mimeType:image.type};
}

export async function readWordClipboard(mode: WordPasteMode): Promise<WordClipboardData> {
  if (mode === 'plain') return { plain: await navigator.clipboard.readText() };
  const result: WordClipboardData = { plain: '', images: [] };
  let clipboard: ClipboardItems;
  try { clipboard = await navigator.clipboard.read() }
  catch { return { plain: await navigator.clipboard.readText() } }
  for (const item of clipboard) {
    if (item.types.includes('text/plain') && !result.plain) result.plain = await (await item.getType('text/plain')).text();
    if (item.types.includes('text/html') && !result.html) result.html = await (await item.getType('text/html')).text();
    const type = item.types.find(value => qualifiedImages.has(value));
    if (type) result.images!.push(await item.getType(type));
  }
  return result;
}

function formatCss(color: string): string | undefined {
  if (!color || !CSS.supports('color',color)) return undefined;
  const context = document.createElement('canvas').getContext('2d');
  if (!context) return undefined;
  context.fillStyle = color;
  const serialized = context.fillStyle;
  if (/^#[\da-f]{6}$/iu.test(serialized)) return serialized.slice(1).toUpperCase();
}

function directClipboardFormat(node: HTMLElement, maxFontSize?: number): Fields {
  const style = node.style;
  const tag = node.tagName;
  const format: Fields = {};
  if (tag === 'STRONG' || tag === 'B' || style.fontWeight) format.bold = tag === 'STRONG' || tag === 'B'
    || style.fontWeight === 'bold' || Number(style.fontWeight) >= 600;
  if (tag === 'I' || tag === 'EM' || style.fontStyle) format.italic = tag === 'I' || tag === 'EM'
    || style.fontStyle.startsWith('italic') || style.fontStyle.startsWith('oblique');
  const decoration = style.textDecorationLine || style.textDecoration;
  if (tag === 'U' || decoration.includes('underline')) format.underlineStyle = style.textDecorationStyle === 'double' ? 'double' : 'single';
  if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL' || decoration.includes('line-through')) format.strike = true;
  if (tag === 'SUP' || style.verticalAlign === 'super') format.verticalAlign = 'superscript';
  if (tag === 'SUB' || style.verticalAlign === 'sub') format.verticalAlign = 'subscript';
  const size = /^(\d+(?:\.\d+)?)(px|pt)$/u.exec(style.fontSize || style.getPropertyValue('--run-size'));
  if (size) format.fontSize = Number(size[1]) * (size[2] === 'px' ? .75 : 1);
  const family = (style.fontFamily || node.getAttribute('face') || '').split(',')[0]?.trim().replace(/^["']|["']$/gu,'');
  if (family && !['inherit','initial','serif','sans-serif','monospace','unset'].includes(family)) format.fontFamily = family;
  const ink = formatCss(style.color || node.getAttribute('color') || '');
  if (ink) format.color = ink;
  return allowedFormat(format, maxFontSize);
}

function namedStyle(value: string | undefined): ClipboardRun['named'] {
  if (!value || value.length > 2048) return undefined;
  try {
    const source = JSON.parse(value) as { name: unknown; format: Fields; direct?: Fields };
    if (typeof source.name === 'string' && source.name.trim() && source.name.length <= 224
      && !/[\u0000-\u001f\u007f]/u.test(source.name) && source.format && typeof source.format === 'object') {
      return { name: source.name.trim(), format: allowedFormat(source.format),
        direct: allowedFormat(object(source.direct)) };
    }
  } catch { /* Clipboard markup may come from another application. */ }
}

export function officeClipboardRuns(html: string, mode: WordPasteMode, maxFontSize?: number, lists:(ClipboardList|undefined)[] = []): ClipboardRun[] {
  if (!html || html.length > 3_000_000) return [];
  const template = document.createElement('template');
  template.innerHTML = html;
  const independentParagraphs = Array.from(template.content.children).find(node => node.hasAttribute('data-echo-word-selection'));
  const output: ClipboardRun[] = [];
  let separateBlock = false, budget = 5000;
  const append = (text: string, format?: Fields, named?: ClipboardRun['named'], href?: string) => {
    if (!text) return;
    if (separateBlock && output.length && !output.at(-1)!.text.endsWith('\n')) output.push({ text: '\n', paragraphBreak: true });
    separateBlock = false;
    output.push({ text: normalizeNewlines(text), ...(href ? { href } : {}), ...(format && Object.keys(format).length ? { format } : {}), ...(named ? { named } : {}) });
  };
  function walk(node: Node, format: Fields, named: ClipboardRun['named'], depth: number, link?: string): void {
    if (--budget < 0 || depth > 48) return;
    if (node.nodeType === Node.TEXT_NODE) {
      const value = node.textContent ?? '';
      if ((!value.trim() && separateBlock) || !value) return;
      append(value, format, named, link);
      return;
    }
    if (!(node instanceof HTMLElement) || ignored.has(node.tagName) || node.hidden || node.getAttribute('aria-hidden') === 'true'
      || node.style.display === 'none' || node.style.visibility === 'hidden' || node.style.visibility === 'collapse') return;
    if (node.tagName === 'BR') { append('\n'); return }
    const block = blocks.has(node.tagName);
    if (block && output.length) separateBlock = true;
    const style = { ...format, ...directClipboardFormat(node, maxFontSize) };
    if (mode === 'destination') for (const key of ['fontFamily', 'fontSize', 'color', 'characterSpacing']) delete style[key];
    const inherited = mode === 'source' ? namedStyle(node.dataset.echoWordStyle) ?? named : undefined;
    const href = node.tagName === 'A' ? clipboardHref(node.getAttribute('href')) : link;
    for (const child of node.childNodes) walk(child, style, inherited, depth + 1, href);
    if (block) separateBlock = true;
  }
  if (independentParagraphs?.childElementCount) {
    for (const [index, paragraph] of Array.from(independentParagraphs.children).entries()) {
      if (mode==='source') lists.push(clipboardList(paragraph.getAttribute('data-echo-word-list')));
      if (index) output.push({ text: '\n', paragraphBreak: true });
      separateBlock = false;
      for (const child of paragraph.childNodes) walk(child, {}, undefined, 0);
    }
  } else {
    for (const child of template.content.childNodes) walk(child, {}, undefined, 0);
  }
  return output;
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
    const inserted = range.commonAncestorContainer.parentElement.cloneNode(false) as HTMLElement;
    inserted.append(...wrapper.childNodes);
    wrapper.append(inserted);
  }
  const ancestor = range.commonAncestorContainer;
  const link = (ancestor instanceof Element ? ancestor : ancestor.parentElement)?.closest('a.office-word-link');
  if (link && !wrapper.querySelector('a')) {
    const copy = link.cloneNode(false) as HTMLElement;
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
    else if (!fragment.collapsed || !paragraph.textContent) parts.push({ id, html: markup });
  }
  return parts.map(part => {
    const list = part.id && serializeList(nodes?.get(part.id));
    if (!list) return '<div>'+part.html+'</div>';
    const paragraph = document.createElement('div');
    paragraph.dataset.echoWordList = list;
    return paragraph.outerHTML.replace('</div>',()=>part.html+'</div>');
  }).join('');
}

export function createWordCopySelection(app: Workbench, documentBody: HTMLElement, options?: {
  edit: (ranges: readonly Range[], action: 'delete' | 'bold' | 'italic' | 'font' | 'replace', value?:string) => (() => Promise<void>) | undefined;
  locked?: (ranges:readonly Range[])=>number;
  notify?: (description:string) => void;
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
    const locked=options?.locked?.(ranges)??0;
    return label('已收集选区','Collected selections')+' · '+ranges.length+' · '+label('字数 ','Words ')+count+
      (locked?' · '+label('只读 ','Read-only ')+locked:'');
  };
  function paint(): void {
    options?.notify?.(summary());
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
      const previous = ranges[next - 1]!;
      const current = ranges[next]!;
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
    for (let index = ranges.length - 1; index >= 0; index--) if (!validRange(ranges[index]!)) ranges.splice(index, 1);
    paint();
    const edit = (action: 'delete' | 'bold' | 'italic') => options?.edit(ranges, action);
    const erase = edit('delete'), emphasize = edit('bold'), slant = edit('italic');
    const unavailable = options?.locked?.(ranges) ? label('已收集选区包含只读文字。可复制，不能批量修改。','Collected ranges include read-only text. Copying is available, editing is disabled.')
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
            const apply=options?.edit(ranges,'font',font);
            if (apply) await apply();
          }) },
        { label: label('倾斜已收集选区', 'Italicize collected selections'), icon:'italic', disabled: !slant,
          disabledReason: unavailable, run: () => { if (slant) app.act(slant) } },
        { label: label('替换已收集选区','Replace collected selections'),icon:'replace',disabled:!erase,disabledReason:unavailable,
          run:()=>app.form(anchor,[{id:'replacement',label:label('替换为','Replace with')}],async values=>{
            const replace=options?.edit(ranges,'replace',values.replacement??'');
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
type CopyEntry = {workspace?:string; value:WordClipboardData; size:number;
  fragment?:NonNullable<typeof transfer>; picture?:NonNullable<typeof pictureCopy>};
const copies:CopyEntry[] = [];
const maxCopySize = 16_000_000;

export function wordCopyHistory(workspace?:string) {
  return copies.filter(entry=>entry.workspace===workspace).map(entry=>entry.value);
}

export function clearWordCopies(workspace?:string) {
  for (let i=copies.length-1;i>=0;i--) if (copies[i]!.workspace===workspace) copies.splice(i,1);
}

function trimCopies() {
  let size=0;
  const end=copies.findIndex((entry,index)=>index>=12 || (size+=entry.size)>maxCopySize);
  if (end>=0) copies.length=end;
}

// Capture the marker before an asynchronous write. A rejected system copy
// must not be displayed as a successful history entry.
export function captureWordCopy(workspace:string|undefined, value:WordClipboardData) {
  const {plain,html='',images=[]}=value;
  const size=(plain.length+html.length)*2+images.reduce((total,blob)=>total+blob.size,0);
  const fragment=transfer && html.includes('data-mokrew-clip="'+transfer.key+'"') ? transfer : undefined;
  const picture=pictureCopy && html.includes('data-mokrew-image="'+pictureCopy.token+'"') ? pictureCopy : undefined;
  return ()=>{
    if (!size || size>maxCopySize) return;
    const entry:CopyEntry={workspace,value,size,fragment,picture};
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

export function rememberWordFragment(html:string, read?:()=>Promise<unknown>):string {
  transfer=undefined;
  if(!read||!html)return html;
  const key=crypto.randomUUID();
  transfer={key,data:read().then(data=>data as Fragment|undefined).catch(()=>undefined)};
  // Preserve the top-level selection marker for HTML-only transfers, including
  // numbered paragraphs pasted after the source document has closed.
  const marker = '<div data-mokrew-clip="'+key+'"';
  return html.startsWith('<div data-echo-word-selection>')
    ? marker + html.slice(4) : marker + '>' + html + '</div>';
}

async function fragmentCommands(clipboard:WordClipboardData,mode:WordPasteMode,selection:SelectedWordRange,
  styles:WordClipboardStyle[],hasSuffix:boolean,bookmarkNames:string[],numberedTarget:boolean){
  const current=()=>copies.find(entry=>entry.value===clipboard)?.fragment ?? transfer;
  const item=current();
  if(mode==='plain'||!item||!clipboard.html?.includes('data-mokrew-clip="'+item.key+'"'))return;
  const fragment=await item.data;
  if(!fragment||item!==current())return;
  return planWordFragment(fragment,mode,selection,styles,hasSuffix,bookmarkNames,()=>
    'word:para:'+crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8,'0').toUpperCase(),numberedTarget);
}

export async function wordPasteCommands(clipboard: WordClipboardData, mode: WordPasteMode, selection: SelectedWordRange,
  styles: WordClipboardStyle[], hasSuffix=false, bookmarkNames?:string[], numberedTarget=false): Promise<Fields[]> {
  if(bookmarkNames){
    const batch=await fragmentCommands(clipboard,mode,selection,styles,hasSuffix,bookmarkNames,numberedTarget);
    if(batch)return batch;
  }
  const commands: Fields[] = [];
  let offset = selection.startOffset;
  let consumed = false;
  const lists:(ClipboardList|undefined)[]=[];
  const formatted = mode !== 'plain' && clipboard.html ? officeClipboardRuns(clipboard.html, mode, undefined, lists) : [];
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
          const newParagraphId = 'word:para:' + crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8, '0').toUpperCase();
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
        const newParagraphId = 'word:para:' + crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8, '0').toUpperCase();
        commands.push({ kind:'word.splitAtSelection', paragraphId, startOffset:at, endOffset:at+1, newParagraphId });
        paragraphId = newParagraphId;
      }
    }
    offset += plain.length;
    consumed = true;
  }
  if (mode === 'plain') return commands;
  for (const [index, image] of (clipboard.images ?? []).entries()) {
    if (!qualifiedImages.has(image.type) || image.size <= 0 || image.size > 10_000_000) continue;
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
