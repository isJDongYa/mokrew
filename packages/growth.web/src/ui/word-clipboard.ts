import type { Fields } from './office-ribbon.js';
import { officeLabel, object, stringValue } from './office-ribbon.js';
import { countWordText, plainWordRange } from './word-reading-tools.js';
import type { Workbench } from './web.js';

export type WordPasteMode = 'source' | 'destination' | 'plain';
export type WordClipboardData = { plain: string; html?: string; images?: Blob[] };

type ClipboardRun = { text: string; href?: string; format?: Fields; named?: { name: string; format: Fields }; styleId?: string; paragraphBreak?: boolean };
type SelectedWordRange = { paragraphId: string; startOffset: number; endOffset: number };
const qualifiedImages = new Set(['image/png', 'image/jpeg', 'image/gif']);
const clipboardStyle = ['fontFamily', 'fontSize', 'color', 'bold', 'italic', 'underlineStyle', 'strike',
  'verticalAlign', 'characterSpacing'] as const;

const blocks = new Set(['P', 'DIV', 'PRE', 'LI', 'BLOCKQUOTE', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'TR']);
const ignored = new Set(['SCRIPT', 'STYLE', 'META', 'LINK', 'HEAD', 'TEMPLATE', 'IFRAME', 'OBJECT', 'EMBED', 'SVG']);
const normalizeNewlines = (text: string) => text.replace(/\r\n?/gu, '\n');
const styleKey = (name: string) => name.normalize('NFKC').toLowerCase();

export function wordClipboardEvent(source: DataTransfer): WordClipboardData {
  return { plain: source.getData('text/plain'), html: source.getData('text/html'),
    images: [...source.files].filter(file => qualifiedImages.has(file.type)) };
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

function allowedFormat(format: Fields): Fields {
  const clean: Fields = {};
  for (const key of clipboardStyle) {
    const value = format[key];
    if (key === 'bold' || key === 'italic' || key === 'strike') {
      if (typeof value === 'boolean') clean[key] = value;
    } else if (key === 'fontFamily') {
      if (typeof value === 'string' && value.trim() && value.length <= 255 && !/[\u0000-\u001f]/u.test(value)) clean[key] = value.trim();
    } else if (key === 'fontSize' || key === 'characterSpacing') {
      const bounds = key === 'fontSize' ? [1,1638] : [-1584,1584];
      if (typeof value === 'number' && value >= bounds[0]! && value <= bounds[1]!) clean[key] = value;
    } else if (key === 'color') {
      if (typeof value === 'string' && /^#?[\da-f]{6}$/iu.test(value)) clean[key] = value.replace(/^#/u,'').toUpperCase();
    } else if (key === 'underlineStyle') {
      if (typeof value === 'string' && ['none', 'single', 'double', 'dotted', 'dash', 'wave'].includes(value)) clean[key] = value;
    } else if (['baseline','superscript','subscript'].includes(String(value))) clean[key] = value;
  }
  return clean;
}

function formatCss(color: string): string | undefined {
  if (!color || !CSS.supports('color',color)) return undefined;
  const context = document.createElement('canvas').getContext('2d');
  if (!context) return undefined;
  context.fillStyle = color;
  const serialized = context.fillStyle;
  if (/^#[\da-f]{6}$/iu.test(serialized)) return serialized.slice(1).toUpperCase();
}

function directClipboardFormat(node: HTMLElement): Fields {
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
  return allowedFormat(format);
}

function namedStyle(value: string | undefined): ClipboardRun['named'] {
  if (!value || value.length > 2048) return undefined;
  try {
    const source = JSON.parse(value) as { name: unknown; format: Fields };
    if (typeof source.name === 'string' && source.name.trim() && source.name.length <= 224
      && !/[\u0000-\u001f\u007f]/u.test(source.name) && source.format && typeof source.format === 'object') {
      return { name: source.name.trim(), format: allowedFormat(source.format) };
    }
  } catch { /* Clipboard markup may come from another application. */ }
}

// Preserve ordinary links without resolving clipboard-relative addresses against the editor.
function clipboardHref(value: string | null): string | undefined {
  const href = value?.trim();
  if (!href || href.length > 8192) return;
  if (/^#[\p{L}\p{N}_][\p{L}\p{N}_.:-]*$/u.test(href)) return href;
  if (URL.canParse(href) && ['http:', 'https:', 'mailto:'].includes(new URL(href).protocol)) return href;
}

// Use logical list membership, never source document relationship IDs, when
// rebuilding copied paragraphs in a second document.
type ClipboardList = { group:string; level:number; definition:Fields };
function serializeList(block:Fields | undefined) {
  if (!block?.numberingId || !block.numberingDefinition) return;
  const level = object(block.numberingDefinition);
  const format = object(level.paragraphFormat);
  return JSON.stringify({group:block.numberingId, level:block.numberingLevel ?? 0,
    format:level.format, pattern:level.levelText, start:level.start, suffix:level.suffix,
    restart:level.restartAfterLevel === null ? 0 : typeof level.restartAfterLevel === 'number' ? level.restartAfterLevel+1 : undefined,
    indent:format.leftIndent, hanging:format.hangingIndent, font:object(level.textStyle).fontFamily});
}
function clipboardList(value:string|null):ClipboardList | undefined {
  if (!value || value.length>2048) return;
  let data:Fields;
  try { data=object(JSON.parse(value)) } catch { return }
  const group=stringValue(data.group), level=Number(data.level);
  if (!/^\d{1,12}$/u.test(group) || !Number.isInteger(level) || level<0 || level>8) return;
  const within=(n:unknown,max:number,fallback:number)=>typeof n==='number' && Number.isFinite(n) && n>=0 && n<=max ? n : fallback;
  const indent=within(data.indent,720,(level+1)*24);
  const format=stringValue(data.format), suffix=stringValue(data.suffix);
  const clean=(v:unknown,max:number)=>stringValue(v).replace(/[\u0000-\u001f\u007f]/gu,'').slice(0,max);
  if (!['decimal','bullet','lowerLetter','upperLetter','lowerRoman','upperRoman','chineseCounting','chineseLegalSimplified'].includes(format)) return;
  const pattern=clean(data.pattern,80);
  if (!pattern) return;
  return {group,level,definition:{format,pattern,indent,hanging:within(data.hanging,indent,Math.min(18,indent)),
    font:clean(data.font,100), suffix:['space','nothing'].includes(suffix)?suffix:'tab',
    restart:Math.floor(within(data.restart,level,level)), start:Math.floor(within(data.start,2147483647,1))}};
}

function pasteLists(commands:Fields[],ids:string[],lists:(ClipboardList|undefined)[],hasPrefix:boolean,hasSuffix:boolean) {
  if (ids.length!==lists.length) return;
  // A paragraph containing the existing start or end of the destination keeps its list.
  const end = ids.length - Number(hasSuffix);
  for (let i=Number(hasPrefix);i<end;) {
    const first=lists[i];
    if (!first) { i++; continue }
    const start=i, paragraphLevels:number[]=[];
    const levels:Fields[]=Array.from({length:9},(_,k)=>({format:'decimal',pattern:'%'+(k+1)+'.',indent:(k+1)*24,
      hanging:18,start:1,restart:k,suffix:'tab'}));
    while (i<end && lists[i]?.group===first.group) {
      const item=lists[i++]!;
      levels[item.level]=item.definition;
      paragraphLevels.push(item.level);
    }
    commands.push({kind:'word.editList',action:'set',scope:'selected',startParagraphId:ids[start],endParagraphId:ids[i-1],
      listType:first.definition.format==='bullet'?'bullet':'number',levels,paragraphLevels});
  }
}

function richRuns(html: string, mode: WordPasteMode, lists:(ClipboardList|undefined)[]): ClipboardRun[] {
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
    if (!(node instanceof HTMLElement) || ignored.has(node.tagName) || node.hidden || node.getAttribute('aria-hidden') === 'true') return;
    if (node.tagName === 'BR') { append('\n'); return }
    const block = blocks.has(node.tagName);
    if (block && output.length) separateBlock = true;
    const style = { ...format, ...directClipboardFormat(node) };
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

function importedRuns(runs: ClipboardRun[], styles: WordClipboardStyle[], commands: Fields[]): ClipboardRun[] {
  const lookup = new Map(styles.filter(item => item.type === 'character').map(item => [styleKey(item.name || item.id), item]));
  const used = new Set(styles.map(item => styleKey(item.id)));
  const normalized = (item: Fields) => JSON.stringify(Object.entries(allowedFormat(item)).sort(([first],[last]) => first.localeCompare(last)));
  return runs.map(({ named, format, text, href }) => {
    const run = { text, format, ...(href ? { href } : {}) };
    if (!named) return run;
    let name = named.name;
    let index = 1;
    let candidate = lookup.get(styleKey(name));
    while (candidate && normalized(candidate.runFormat ?? {}) !== normalized(named.format)) {
      name = named.name + ' (' + ++index + ')';
      candidate = lookup.get(styleKey(name));
    }
    if (candidate) return { ...run, styleId: candidate.id };
    const base = name.normalize('NFKC').replace(/[^\p{L}\p{N}_-]/gu,'').slice(0,120) || 'PastedStyle';
    let id = base, suffix = 1;
    while (used.has(styleKey(id))) id = base + ++suffix;
    used.add(styleKey(id));
    lookup.set(styleKey(name), { id, name, type: 'character', runFormat: named.format });
    commands.push({ kind: 'word.createStyle', styleId: id, name, styleType: 'character', runFormat: named.format });
    return { ...run, styleId: id };
  });
}

export type WordClipboardStyle = { id: string; type: string; name: string; runFormat?: Fields };
export function setWordClipboardStyle(node: HTMLElement, styles: WordClipboardStyle[], id: string): void {
  const style = styles.find(item => item.id === id && item.type === 'character');
  if (style) node.dataset.echoWordStyle = JSON.stringify({ name: style.name || style.id, format: allowedFormat(style.runFormat ?? {}) });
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

  function restore(items:readonly {range:Range;backward?:boolean;active:boolean}[]){
    if(items.some(item=>!validRange(item.range)))return;
    ranges.length=0;
    for(const {range,backward,active} of items){
      ranges.push(range);
      if(backward)backwards.add(range);
      if(active)activeRange=range;
    }
    paint();
  }
  return { open, clear, summary, restore, backward:(range:Range)=>backwards.has(range), active:(range:Range)=>range===activeRange };
}

// Keep one in-process clipboard entry. The system clipboard carries only
// ordinary HTML, plain text and a random lookup key, never encoded DOCX data.
type Fragment = {
  paragraphs:(Fields & {runs:ClipboardRun[]})[];
  tables:{after:number;rows:string[][]}[];
  images:{index:number;offset:number;mimeType:string;base64:string;width:number;height:number;alt?:string}[];
  marks:{begin:number;finish:number;start:number;end:number;name:string}[];
};
let transfer:{key:string;data:Promise<Fragment|undefined>}|undefined;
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

async function fragmentCommands(html:string|undefined,mode:WordPasteMode,selection:SelectedWordRange,
  styles:WordClipboardStyle[],hasSuffix:boolean,bookmarkNames:string[]){
  const item=transfer;
  if(mode==='plain'||!item||!html?.includes('data-mokrew-clip="'+item.key+'"'))return;
  const fragment=await item.data;
  if(!fragment||item!==transfer)return;
  const {paragraphs,tables,images,marks}=fragment;
  const commands:Fields[]=[],items:ClipboardRun[]=[],ids=[selection.paragraphId];
  const used=new Set(bookmarkNames.map(name=>name.toLowerCase()));
  const names=new Map<string,string>();
  for(const {name} of marks){
    let next=name,counter=1;
    while(used.has(next.toLowerCase()))next=name.slice(0,30)+'_'+counter++;
    used.add(next.toLowerCase());
    names.set(name.toLowerCase(),next);
  }
  const splits:Fields[]=[];
  for(const [i,block] of paragraphs.entries()){
    let length=i?0:selection.startOffset;
    for(const run of block.runs){
      let href=clipboardHref(run.href??null);
      if(href?.startsWith('#'))href='#'+(names.get(href.slice(1).toLowerCase())??href.slice(1));
      items.push({text:run.text,href,...mode==='source'?{format:allowedFormat(run.format??{}),named:run.named?.name?{name:run.named.name,format:allowedFormat(run.named.format??{})}:undefined}:{}});
      length+=run.text.length;
    }
    if(i<paragraphs.length-1){
      items.push({text:'\n'});
      const next='word:para:'+crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8,'0').toUpperCase();
      splits.push({kind:'word.splitAtSelection',paragraphId:ids[i],startOffset:length,endOffset:length+1,newParagraphId:next});
      ids.push(next);
    }
  }
  const runs=importedRuns(items,styles,commands);
  commands.push({kind:'word.editTextSelection',...selection,styleMode:mode,runs},...splits);
  pasteLists(commands,ids,paragraphs.map(p=>clipboardList(serializeList(p)??null)),selection.startOffset>0,hasSuffix);
  for(const {after,rows} of tables)commands.push({kind:'word.pasteTable',afterParagraphId:ids[after],
    text:rows.map(row=>row.join('\t')).join('\n')});
  for(const [i,{index,offset,...picture}] of images.entries()){
    const ext=picture.mimeType==='image/jpeg'?'jpg':picture.mimeType.slice(6);
    commands.push({kind:'word.insertImage',paragraphId:ids[index],offset:offset+(index===0?selection.startOffset:0),
      fileName:'Clipboard image '+(i+1)+'.'+ext,...picture});
  }
  for(const mark of marks)commands.push({kind:'word.insertBookmark',name:names.get(mark.name.toLowerCase()),
    startParagraphId:ids[mark.begin],endParagraphId:ids[mark.finish],
    startOffset:mark.start+(mark.begin===0?selection.startOffset:0),endOffset:mark.end+(mark.finish===0?selection.startOffset:0)});
  return commands;
}

export async function wordPasteCommands(clipboard: WordClipboardData, mode: WordPasteMode, selection: SelectedWordRange,
  styles: WordClipboardStyle[], hasSuffix=false, bookmarkNames?:string[]): Promise<Fields[]> {
  if(bookmarkNames){
    const batch=await fragmentCommands(clipboard.html,mode,selection,styles,hasSuffix,bookmarkNames);
    if(batch)return batch;
  }
  const commands: Fields[] = [];
  let offset = selection.startOffset;
  let consumed = false;
  const lists:(ClipboardList|undefined)[]=[];
  const formatted = mode !== 'plain' && clipboard.html ? richRuns(clipboard.html, mode, lists) : [];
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
    const base64 = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result).split(',',2)[1] ?? '');
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(image);
    });
    const suffix = image.type === 'image/jpeg' ? 'jpg' : image.type.slice(6);
    commands.push({ kind: 'word.insertImage', paragraphId: selection.paragraphId, offset, mimeType: image.type,
      fileName: 'Clipboard image ' + (index + 1) + '.' + suffix, base64, width, height });
  }
  return commands;
}
