import type { Fields } from './office-ribbon.js';
import { officeLabel } from './office-ribbon.js';
import { plainWordRange } from './word-reading-tools.js';
import type { Workbench } from './web.js';

export type WordPasteMode = 'source' | 'destination' | 'plain';
export type WordClipboardData = { plain: string; html?: string; images?: Blob[] };

type ClipboardRun = { text: string; format?: Fields; named?: { name: string; format: Fields }; styleId?: string; paragraphBreak?: boolean };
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
      const bounds = key === 'fontSize' ? [1,400] : [-1584,1584];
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

function richRuns(html: string, mode: WordPasteMode): ClipboardRun[] {
  if (!html || html.length > 3_000_000) return [];
  const template = document.createElement('template');
  template.innerHTML = html;
  const independentParagraphs = mode === 'source'
    ? Array.from(template.content.children).find(node => node.hasAttribute('data-echo-word-selection'))
    : undefined;
  const output: ClipboardRun[] = [];
  let separateBlock = false, budget = 5000;
  const append = (text: string, format?: Fields, named?: ClipboardRun['named']) => {
    if (!text) return;
    if (separateBlock && output.length && !output.at(-1)!.text.endsWith('\n')) output.push({ text: '\n' });
    separateBlock = false;
    output.push({ text: normalizeNewlines(text), ...(format && Object.keys(format).length ? { format } : {}), ...(named ? { named } : {}) });
  };
  function walk(node: Node, format: Fields, named: ClipboardRun['named'], depth: number): void {
    if (--budget < 0 || depth > 48) return;
    if (node.nodeType === Node.TEXT_NODE) {
      const value = node.textContent ?? '';
      if ((!value.trim() && separateBlock) || !value) return;
      append(value, format, named);
      return;
    }
    if (!(node instanceof HTMLElement) || ignored.has(node.tagName) || node.hidden || node.getAttribute('aria-hidden') === 'true') return;
    if (node.tagName === 'BR') { append('\n'); return }
    const block = blocks.has(node.tagName);
    if (block && output.length) separateBlock = true;
    const style = { ...format, ...directClipboardFormat(node) };
    if (mode === 'destination') for (const key of ['fontFamily', 'fontSize', 'color', 'characterSpacing']) delete style[key];
    const inherited = mode === 'source' ? namedStyle(node.dataset.echoWordStyle) ?? named : undefined;
    for (const child of node.childNodes) walk(child, style, inherited, depth + 1);
    if (block) separateBlock = true;
  }
  if (independentParagraphs?.childElementCount) {
    for (const [index, paragraph] of Array.from(independentParagraphs.children).entries()) {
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
  return runs.map(({ named, format, text }) => {
    if (!named) return { text, format };
    let name = named.name;
    let index = 1;
    let candidate = lookup.get(styleKey(name));
    while (candidate && normalized(candidate.runFormat ?? {}) !== normalized(named.format)) {
      name = named.name + ' (' + ++index + ')';
      candidate = lookup.get(styleKey(name));
    }
    if (candidate) return { text, format, styleId: candidate.id };
    const base = name.normalize('NFKC').replace(/[^\p{L}\p{N}_-]/gu,'').slice(0,120) || 'PastedStyle';
    let id = base, suffix = 1;
    while (used.has(styleKey(id))) id = base + ++suffix;
    used.add(styleKey(id));
    lookup.set(styleKey(name), { id, name, type: 'character', runFormat: named.format });
    commands.push({ kind: 'word.createStyle', styleId: id, name, styleType: 'character', runFormat: named.format });
    return { text, format, styleId: id };
  });
}

export type WordClipboardStyle = { id: string; type: string; name: string; runFormat?: Fields };
export function setWordClipboardStyle(node: HTMLElement, styles: WordClipboardStyle[], id: string): void {
  const style = styles.find(item => item.id === id && item.type === 'character');
  if (style) node.dataset.echoWordStyle = JSON.stringify({ name: style.name || style.id, format: allowedFormat(style.runFormat ?? {}) });
}

export function wordClipboardMarkup(selection: Selection | null): string {
  return selection?.rangeCount && !selection.isCollapsed ? wordClipboardRangeMarkup(selection.getRangeAt(0)) : '';
}

function wordClipboardRangeMarkup(range: Range): string {
  const wrapper = document.createElement('div');
  wrapper.append(range.cloneContents());
  for (const decoration of wrapper.querySelectorAll('button,textarea,input,select,rt,[hidden],[aria-hidden="true"],[data-word-story],[data-word-repeated-header]')) {
    decoration.remove();
  }
  if (range.commonAncestorContainer instanceof Text && range.commonAncestorContainer.parentElement) {
    const inserted = range.commonAncestorContainer.parentElement.cloneNode(false) as HTMLElement;
    inserted.append(...wrapper.childNodes);
    wrapper.append(inserted);
  }
  return wrapper.innerHTML;
}

export function createWordCopySelection(app: Workbench, documentBody: HTMLElement, options?: {
  edit: (ranges: readonly Range[], action: 'delete' | 'bold') => (() => Promise<void>) | undefined;
}) {
  const label = (chinese: string, english: string) => officeLabel(app, [chinese, english]);
  const key = 'word-copy-selection';
  const ranges: Range[] = [];
  let highlight: Highlight | undefined;
  const isBodyPosition = (node: Node) => documentBody.contains(node)
    && !(node instanceof Element ? node : node.parentElement)?.closest('[data-word-story], .word-page-notes, [hidden], [data-word-repeated-header]');
  const validRange = (range: Range) => !range.collapsed && isBodyPosition(range.startContainer) && isBodyPosition(range.endContainer);

  function bodyMarkup(range: Range): string {
    const parts: { id?: string; html: string }[] = [];
    for (const paragraph of documentBody.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
      if (!isBodyPosition(paragraph) || !range.intersectsNode(paragraph)) continue;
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
    return parts.map(part => '<div>' + part.html + '</div>').join('');
  }

  function paint(): void {
    if (!CSS.highlights) return;
    if (ranges.length) {
      highlight = new Highlight(...ranges);
      CSS.highlights.set(key, highlight);
    } else if (highlight && CSS.highlights.get(key) === highlight) CSS.highlights.delete(key);
  }

  function clear(): void {
    ranges.length = 0;
    paint();
    highlight = undefined;
  }

  function collect(range: Range): void {
    ranges.push(range.cloneRange());
    ranges.sort((first, second) => first.compareBoundaryPoints(Range.START_TO_START, second));
    let next = 1;
    while (next < ranges.length) {
      const previous = ranges[next - 1]!;
      const current = ranges[next]!;
      if (previous.comparePoint(current.startContainer, current.startOffset) > 0) next++;
      else {
        if (previous.comparePoint(current.endContainer, current.endOffset) > 0) previous.setEnd(current.endContainer, current.endOffset);
        ranges.splice(next, 1);
      }
    }
    paint();
  }

  async function copy(selected: readonly Range[]): Promise<void> {
    const whole = selected.filter(validRange).map(range => ({
      text: plainWordRange(documentBody, range),
      html: bodyMarkup(range),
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
    const current = !separateEditor && selected
      && validRange(selected) && plainWordRange(documentBody, selected) ? selected.cloneRange() : undefined;
    for (let index = ranges.length - 1; index >= 0; index--) if (!validRange(ranges[index]!)) ranges.splice(index, 1);
    paint();
    const edit = (action: 'delete' | 'bold') => options?.edit(ranges, action);
    const erase = edit('delete'), emphasize = edit('bold');
    const unavailable = label('收集同一段内可编辑的文字范围。', 'Collect editable text ranges contained within individual paragraphs.');
    app.popups.menu(anchor, [
      { label: label('复制当前正文选区', 'Copy current body selection'), icon: 'copy', disabled: !current,
        run: () => { if (current) app.act(() => copy([current])) } },
      { label: label('收集当前选区', 'Collect current selection'), icon: 'plus', disabled: !current,
        run: () => { if (current && validRange(current)) collect(current) } },
      { label: label('复制已收集选区', 'Copy collected selections'), icon: 'copy', disabled: !ranges.length,
        run: () => app.act(async () => { await copy(ranges); clear() }) },
      ...(ranges.length ? [
        { label: label('加粗已收集选区', 'Bold collected selections'), icon: 'bold', disabled: !emphasize,
          disabledReason: unavailable, separated: true, run: () => { if (emphasize) app.act(emphasize) } },
        { label: label('删除已收集选区', 'Delete collected selections'), icon: 'trash-2', disabled: !erase,
          disabledReason: unavailable, run: () => { if (erase) app.act(erase) } },
      ] : []),
      { label: label('矩形文本选区', 'Rectangular text selection'), icon: 'box-select', disabled: true,
        disabledReason: label('纸面当前按连续文字范围选取，多个位置可逐段收集。', 'The paper selects text in reading order. Collect separate ranges to act on multiple locations.'),
        run: () => {} },
      { label: label('清空已收集选区', 'Clear collected selections'), icon: 'x', disabled: !ranges.length, run: clear },
    ], { caption: label('已收集选区', 'Collected selections') + ' · ' + ranges.length });
  }

  return { open, clear };
}

export async function wordPasteCommands(clipboard: WordClipboardData, mode: WordPasteMode, selection: SelectedWordRange,
  styles: WordClipboardStyle[]): Promise<Fields[]> {
  const commands: Fields[] = [];
  let offset = selection.startOffset;
  let consumed = false;
  const formatted = mode !== 'plain' && clipboard.html ? richRuns(clipboard.html, mode) : [];
  const plain = normalizeNewlines(clipboard.plain);
  if (formatted.length) {
    const runs = importedRuns(formatted, styles, commands);
    commands.push({ kind: 'word.editTextSelection', ...selection, styleMode: mode, runs });
    if (!clipboard.images?.length) {
      let at = selection.startOffset;
      let paragraphId = selection.paragraphId;
      for (const run of formatted) {
        if (run.paragraphBreak) {
          const newParagraphId = 'word:para:' + crypto.getRandomValues(new Uint32Array(1))[0]!.toString(16).padStart(8, '0').toUpperCase();
          commands.push({ kind: 'word.splitAtSelection', paragraphId, startOffset: at, endOffset: at + 1, newParagraphId });
          paragraphId = newParagraphId;
          at = 0;
        } else at += run.text.length;
      }
    }
    offset += runs.reduce((total, item) => total + item.text.length, 0);
    consumed = true;
  } else if (plain) {
    commands.push({ kind: 'word.editTextSelection', ...selection, text: plain });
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
