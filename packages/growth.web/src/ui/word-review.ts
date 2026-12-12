import { wordRevisionAuthors, wordRevisionMembers } from '@mokrew/document/docx/revision-selection';
import { button, element } from './dom.js';
import { officeLabel, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export const wordReviewModes = [
  ['markup', ['标记视图', 'All markup']],
  ['final', ['最终稿', 'Final']],
  ['original', ['原稿', 'Original']],
] as const;

export type WordReviewMode = typeof wordReviewModes[number][0];

const fallbackAuthors = ['#a12638', '#245ba0', '#795196', '#096751', '#854909', '#534d9c', '#216b83', '#4b651b'];
const kinds: Record<string, Caption> = {
  insert: ['插入文字', 'Inserted text'],
  delete: ['删除文字', 'Deleted text'],
  'paragraph-insert': ['插入段落标记', 'Inserted paragraph mark'],
  'paragraph-delete': ['删除段落标记', 'Deleted paragraph mark'],
  'move-from': ['移动来源', 'Moved from'],
  'move-to': ['移动目标', 'Moved to'],
  'run-format': ['文字格式', 'Text formatting'],
  'paragraph-format': ['段落格式', 'Paragraph formatting'],
  'table-format': ['表格格式', 'Table formatting'],
  'row-insert': ['插入表格行', 'Inserted row'],
  'row-delete': ['删除表格行', 'Deleted row'],
  'row-format': ['行格式', 'Row formatting'],
  'cell-insert': ['插入单元格', 'Inserted cell'],
  'cell-delete': ['删除单元格', 'Deleted cell'],
  'cell-format': ['单元格格式', 'Cell formatting'],
  'section-format': ['分节格式', 'Section formatting'],
};

const isColor = (value: unknown): value is string => typeof value === 'string' && /^#[0-9a-f]{6}$/iu.test(value);

export function createWordReview(app: Workbench, key: string, doc: HTMLElement, openMode: (mode: WordReviewMode) => void,
  changeVisibility: () => void) {
  const label = (value: Caption) => officeLabel(app, value);
  const unknownAuthor = label(['未知作者', 'Unknown author']);
  let preferred: { mode?: unknown; hidden?: unknown; colors?: unknown } = {};
  try { preferred = JSON.parse(localStorage.getItem(key) ?? '{}') ?? {} } catch { /* Use defaults. */ }
  let mode: WordReviewMode = wordReviewModes.find(([value]) => value === preferred.mode)?.[0] ?? 'markup';
  let activeId: string | undefined;
  const hidden = new Set(Array.isArray(preferred.hidden) ? preferred.hidden.filter((author): author is string => typeof author === 'string') : []);
  const colors = new Map<string, string>(preferred.colors && typeof preferred.colors === 'object' && !Array.isArray(preferred.colors)
    ? Object.entries(preferred.colors).filter((entry): entry is [string, string] => isColor(entry[1])) : []);
  const save = () => localStorage.setItem(key, JSON.stringify({ mode, hidden: [...hidden], colors: Object.fromEntries(colors) }));
  const caption = (kind: string, author: string) => (author || unknownAuthor) + ' · ' + label(kinds[kind] ?? ['修订', 'Change']);

  function colorFor(author: string): string {
    let color = colors.get(author);
    if (!color) {
      const occupied = new Set(colors.values());
      color = fallbackAuthors.find(candidate => !occupied.has(candidate)) ?? fallbackAuthors[colors.size % fallbackAuthors.length]!;
      colors.set(author, color);
      save();
    }
    return color;
  }

  function paint(node: HTMLElement, printMarkup = false): void {
    const author = node.dataset.wordRevisionAuthor ?? '';
    const visible = printMarkup || !hidden.has(author);
    node.dataset.wordRevisionVisible = String(visible);
    node.style.setProperty('--word-review-color', colorFor(author));
    if (visible) node.title = caption(node.dataset.wordRevisionType ?? '', author);
    else node.removeAttribute('title');
    if (node.dataset.wordRevisionBadge !== undefined) {
      node.setAttribute('aria-hidden', String(!visible));
      if (visible) node.setAttribute('aria-label', node.title);
      else node.removeAttribute('aria-label');
    }
  }

  function paintAuthor(author: string): void {
    for (const node of doc.querySelectorAll<HTMLElement>('[data-word-revision]')) {
      if (node.dataset.wordRevisionAuthor === author) paint(node);
    }
  }

  function mark(node: HTMLElement, revision: Fields, printMarkup = false): void {
    const id = stringValue(revision.id);
    if (!id || mode !== 'markup' && !printMarkup) return;
    node.dataset.wordRevision = id;
    node.dataset.wordRevisionAuthor = stringValue(revision.author);
    node.dataset.wordRevisionType = stringValue(revision.type);
    paint(node, printMarkup);
  }

  function badge(revision: Fields, printMarkup = false): HTMLElement {
    const node = element('span', 'word-revision-badge');
    node.dataset.wordRevisionBadge = '';
    node.dataset.wordRevisionSymbol = stringValue(revision.type).startsWith('paragraph-') ? '¶' : '▏';
    node.dataset.wordInlineLength = '0';
    node.setAttribute('role', 'img');
    mark(node, revision, printMarkup);
    return node;
  }

  function showModes(anchor: HTMLElement): void {
    app.popups.menu(anchor, wordReviewModes.map(([value, name]) => ({
      label: label(name), icon: value === mode ? 'check' : undefined,
      run: () => { if (mode !== value) openMode(value) },
    })));
  }

  function showAuthors(anchor: HTMLElement, revisions: Fields[]): void {
    const panel = element('div', 'office-word-review-authors');
    panel.setAttribute('aria-label', label(['修订作者', 'Review authors']));
    panel.append(element('strong', '', label(['修订作者', 'Review authors'])));
    for (const author of wordRevisionAuthors(revisions)) {
      const name = author || unknownAuthor;
      const row = element('div', 'office-word-review-author');
      const toggleLabel = element('label');
      const toggle = element('input');
      toggle.type = 'checkbox';
      toggle.checked = !hidden.has(author);
      toggleLabel.append(toggle, element('span', '', name));
      toggle.addEventListener('change', () => {
        if (toggle.checked) hidden.delete(author);
        else hidden.add(author);
        save();
        paintAuthor(author);
        changeVisibility();
      });
      const color = element('input');
      color.type = 'color';
      color.value = colorFor(author);
      color.setAttribute('aria-label', name + ' · ' + label(['标记颜色', 'Markup color']));
      color.addEventListener('input', () => {
        if (!isColor(color.value)) return;
        colors.set(author, color.value);
        save();
        paintAuthor(author);
      });
      row.append(toggleLabel, color);
      panel.append(row);
    }
    app.popups.open(anchor, panel);
  }

  function showMoves(anchor: HTMLElement, revisions: Fields[], jump: (id: string, members: string[]) => void,
    resolve: (revisionId: string, resolution: 'accept' | 'reject') => Promise<void>): void {
    const panel = element('div', 'office-word-review-authors office-word-review-moves');
    panel.setAttribute('aria-label', label(['移动修订组', 'Tracked moves']));
    for (const source of revisions) {
      if (source.type !== 'move-from' || !source.pairedRevisionId) continue;
      const destination = revisions.find(revision => revision.id === source.pairedRevisionId);
      if (!destination) continue;
      const id = stringValue(source.id);
      const card = element('section', 'office-word-review-move');
      card.dataset.wordMoveGroup = id;
      const author = stringValue(source.author) || unknownAuthor;
      const excerpt = stringValue(destination.text ?? source.text).replace(/\s+/gu, ' ').trim();
      card.append(element('strong', '', author + (excerpt ? ' · ' + excerpt.slice(0, 80) : '')));
      const controls = element('div', 'office-word-review-move-actions');
      const go = (item: Fields, caption: Caption, glyph: string) =>
        button(label(caption), () => {
          app.popups.close();
          jump(stringValue(item.id), wordRevisionMembers(item).map(member => stringValue(member.id)));
        }, glyph);
      const change = (resolution: 'accept' | 'reject', caption: Caption, glyph: string) =>
        button(label(caption), () => {
          app.popups.close();
          app.act(() => resolve(id, resolution));
        }, glyph);
      controls.append(go(source, ['定位移动来源', 'Go to move source'], 'arrow-left'), go(destination, ['定位移动目标', 'Go to move destination'], 'arrow-right'),
        change('accept', ['接受整组移动', 'Accept tracked move'], 'check'), change('reject', ['拒绝整组移动', 'Reject tracked move'], 'x'));
      card.append(controls);
      panel.append(card);
    }
    app.popups.open(anchor, panel);
  }

  function modeButton(): HTMLButtonElement {
    const current = wordReviewModes.find(([value]) => value === mode)![1];
    const control = button(label(['修订显示', 'Revision display']), event => showModes(event.currentTarget as HTMLButtonElement), 'git-compare');
    control.setAttribute('aria-haspopup', 'menu');
    control.dataset.wordReviewCurrent = mode;
    control.title = label(current);
    return control;
  }

  return {
    get mode() { return mode },
    get activeId() { return activeId },
    setMode(value: WordReviewMode) { mode = value; save() },
    select(id?: string) { activeId = id },
    visible(revision: Fields) { return mode === 'markup' && wordRevisionMembers(revision).some(member => !hidden.has(stringValue(member.author))) },
    mark, badge, showAuthors, showModes, showMoves, modeButton, caption,
  };
}

export type WordReview = ReturnType<typeof createWordReview>;
