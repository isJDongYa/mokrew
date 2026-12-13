import { button, element, field } from './dom.js';
import { object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { MenuAction } from './dom.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { readWordFieldProfile } from './word-field-profile.js';

type Review = { key: string; page: number; slideId: string; ordinal: number; comment: Fields; modern: boolean };
export type SlideCommentSelection = { author: string; active: string; showResolved: boolean };
export type SlideCommentTarget = { shapeId?: string; range?: { start: number; end: number } };
type Actions = {
  filter: (author: string) => void;
  showResolved: (visible: boolean) => void;
  locate: (key: string, page: number, target: SlideCommentTarget) => void;
  write: (command: Fields) => Promise<void>;
};

function localAuthor(app: Workbench) {
  const key = app.storage(':presentation-comment-author');
  let id = localStorage.getItem(key);
  if (!id) {
    id = crypto.randomUUID();
    localStorage.setItem(key, id);
  }
  const name = readWordFieldProfile().name?.trim().slice(0, 255) || 'mokrew';
  const initials = name.split(/\s+/u).slice(0, 3).map(part => Array.from(part)[0]).join('').toUpperCase();
  return { authorName: name, authorInitials: initials, authorUserId: id, authorProviderId: 'mokrew' };
}

export function composeSlideComment(app: Workbench, anchor: HTMLElement | DOMRect, slideId: string,
  target: { shapeId?: string; commentId?: string }, write: Actions['write']): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  // The object and comment controls are rebuilt when the slide revision refreshes.
  app.form(anchor instanceof HTMLElement ? anchor.getBoundingClientRect() : anchor,
    [{ id: 'text', label: local(['批注内容', 'Comment text']), type: 'textarea' }], async values => {
    const text = values.text?.trim();
    if (!text) throw new Error(local(['请输入批注内容。', 'Enter comment text.']));
    const common = { slideId, text, createdAt: new Date().toISOString(), ...localAuthor(app) };
    await write(target.commentId ? { ...common, kind: 'presentation.replyModernComment', commentId: target.commentId }
      : { ...common, kind: 'presentation.addModernComment',
        anchor: target.shapeId ? { kind: 'drawing', shapeId: target.shapeId } : { kind: 'slide' } });
  }, local(target.commentId ? ['发送回复', 'Send reply'] : ['添加批注', 'Add comment']));
  document.querySelector<HTMLTextAreaElement>('.form-popover textarea')?.focus({ preventScroll: true });
}

function commentTarget(anchor: Fields): SlideCommentTarget {
  const shapeId = stringValue(anchor.shapeId) || undefined;
  const start = anchor.start;
  const length = anchor.length;
  if (anchor.kind !== 'text' || !shapeId || typeof start !== 'number' || typeof length !== 'number') return { shapeId };
  return { shapeId, range: { start, end: start + length } };
}

export function slideComments(slide: Fields, page: number): Review[] {
  const slideId = stringValue(slide.id);
  return [
    ...records(slide.comments).map(comment => ({ key: `${slideId}:legacy:${comment.authorId}:${comment.id}`, comment, modern: false })),
    ...records(slide.modernComments).map(comment => ({ key: `${slideId}:modern:${comment.id}`, comment, modern: true })),
  ].map((thread, index) => ({ ...thread, ordinal: index + 1, page, slideId }));
}

const author = (comment: Fields, modern: boolean) => (modern ? 'modern:' : 'legacy:') + stringValue(comment.authorId);
const resolved = (thread: Review) => ['resolved', 'closed'].includes(stringValue(thread.comment.status));
const targetsOf = (comment: Fields) => {
  const anchor = object(comment.anchor);
  return anchor.kind === 'multiple' ? records(anchor.targets) : [anchor];
};

function matches(thread: Review, selection: SlideCommentSelection): boolean {
  return (selection.showResolved || !resolved(thread)) && (!selection.author
    || [thread.comment, ...records(thread.comment.replies)].some(comment => author(comment, thread.modern) === selection.author));
}

export type CommentRibbon = {
  selection: SlideCommentSelection;
  visible: boolean;
  toggle: () => void;
  locate: Actions['locate'];
  create: (anchor: HTMLElement) => void;
};

export function slideCommentTools(tools: OfficeTools, slides: readonly Fields[], slideId: string, view: CommentRibbon) {
  const items = slides.flatMap((slide, i) => slideComments(slide, i + 1));
  const visible = items.filter(item => matches(item, view.selection));
  const index = visible.findIndex(item => item.key === view.selection.active && item.slideId === slideId);
  const current = visible[index];
  const move = (delta: number) => {
    const start = index >= 0 ? index : delta > 0 ? -1 : 0;
    const item = visible[(start + delta + visible.length) % visible.length];
    if (item) view.locate(item.key, item.page, commentTarget(targetsOf(item.comment)[0] ?? {}));
  };
  return {
    create: () => tools.action(['新建批注', 'New comment'], 'message-square-plus', view.create, { disabled: !slideId }),
    controls: [
      tools.command(['删除批注', 'Delete comment'], 'trash-2', current ? {
        kind: current.modern ? 'presentation.deleteModernComment' : 'presentation.deleteComment',
        slideId, commentId: stringValue(current.comment.id),
        ...(!current.modern ? { authorId: current.comment.authorId } : {}),
      } : undefined),
      tools.action(['上一条批注', 'Previous comment'], 'chevron-left', () => move(-1), { disabled: !visible.length }),
      tools.action(['下一条批注', 'Next comment'], 'chevron-right', () => move(1), { disabled: !visible.length }),
      tools.action(['显示批注标记', 'Show comment markers'], 'message-square', view.toggle, { pressed: view.visible }),
    ],
  };
}

function authorSwatch(thread: Review): number {
  const id = stringValue(thread.comment.authorId);
  if (/^\d+$/u.test(id)) return Number(id) % 5;
  let hash = 0;
  for (const character of id) hash = (hash * 31 + character.charCodeAt(0)) % 5;
  return hash;
}

export function mountSlideCommentMarkers(app: Workbench, surface: HTMLElement, slide: Fields, page: number,
  selection: SlideCommentSelection, locate: Actions['locate']): void {
  for (const group of surface.querySelectorAll('.office-slide-comment-markers')) group.remove();
  const groups = new Map<HTMLElement, HTMLElement>();
  for (const thread of slideComments(slide, page).filter(thread => matches(thread, selection))) {
    const targets = targetsOf(thread.comment).map(commentTarget);
    if (!targets.length) targets.push({});
    for (const target of targets) {
      const shape = target.shapeId && surface.querySelector<HTMLElement>(
        '[data-slide-text-object="slide:' + CSS.escape(target.shapeId) + '"]');
      const anchor = shape || surface;
      let group = groups.get(anchor);
      if (!group) {
        group = element('div', 'office-slide-comment-markers');
        groups.set(anchor, group);
        anchor.append(group);
      }
      const name = stringValue(thread.comment.authorName) || officeLabel(app, ['未知作者', 'Unknown author']);
      const label = officeLabel(app, ['批注 ' + thread.ordinal, 'Comment ' + thread.ordinal]) + ' · ' + name;
      const marker = button(label, event => { event.stopPropagation(); locate(thread.key, page, target) },
        'message-square', 'office-slide-comment-marker');
      marker.append(element('span', '', String(thread.ordinal)));
      marker.dataset.slideCommentMarker = thread.key;
      marker.dataset.authorSwatch = String(authorSwatch(thread));
      marker.setAttribute('aria-pressed', String(thread.key === selection.active));
      marker.addEventListener('pointerdown', event => event.stopPropagation());
      group.append(marker);
    }
  }
}

function slideShapeName(shapes: readonly Fields[], id: string): string {
  for (const shape of shapes) {
    if (shape.id === id) return stringValue(shape.name);
    const nested = slideShapeName(records(shape.children), id);
    if (nested) return nested;
  }
  return '';
}

export function mountSlideComments(app: Workbench, root: HTMLElement, slides: readonly Fields[], selected: SlideCommentSelection,
  editable: boolean, actions: Actions): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  const list = slides.flatMap((slide, index) => slideComments(slide, index + 1));
  const name = (comment: Fields) => stringValue(comment.authorName) || local(['未知作者', 'Unknown author']);
  const authors = new Map<string, string>();
  for (const item of list) for (const comment of [item.comment, ...records(item.comment.replies)]) {
    authors.set(author(comment, item.modern), name(comment));
  }
  const picker = element('select');
  const caption = local(['按作者筛选', 'Filter by author']);
  picker.setAttribute('aria-label', caption);
  picker.append(new Option(local(['全部作者', 'All authors']), ''), ...[...authors.entries()].map(([id, label]) => new Option(label, id)));
  picker.value = authors.has(selected.author) ? selected.author : '';
  picker.addEventListener('change', () => {
    picker.blur();
    actions.filter(picker.value);
    root.querySelector('select')?.focus({ preventScroll: true });
  });
  const filters = element('div', 'slide-comment-controls');
  const showResolved = element('input');
  showResolved.type = 'checkbox';
  showResolved.checked = selected.showResolved;
  const statusCaption = local(['显示已解决批注', 'Show resolved comments']);
  showResolved.setAttribute('aria-label', statusCaption);
  showResolved.addEventListener('change', () => {
    showResolved.blur();
    actions.showResolved(showResolved.checked);
    root.querySelector<HTMLInputElement>('.slide-comment-controls input')?.focus({ preventScroll: true });
  });
  filters.append(field(caption, picker), field(statusCaption, showResolved));
  root.append(filters);

  const scope = list.filter(thread => matches(thread, { ...selected, author: picker.value }));
  if (!scope.length) root.append(element('p', 'muted slide-comment-empty', local(['没有匹配的批注。', 'No matching comments.'])));
  for (const thread of scope) {
    const { key, page, slideId, comment, modern } = thread;
    const commentId = stringValue(comment.id);
    const status = stringValue(comment.status) || 'active';
    const closed = resolved(thread);
    const targets = targetsOf(comment);
    const choose = (target: Fields) => actions.locate(key, page, commentTarget(target));
    const card = element('article', 'word-comment-card slide-comment-card');
    card.dataset.slideComment = key;
    card.dataset.slideCommentStatus = status;
    card.dataset.slideCommentKind = modern ? 'modern' : 'legacy';
    card.dataset.wordCommentActive = String(selected.active === key);
    card.dataset.authorSwatch = String(authorSwatch(thread));
    card.tabIndex = 0;
    card.addEventListener('click', event => {
      if (event.target instanceof Element && !event.target.closest('button, input, textarea, a')) choose(targets[0] ?? {});
    });
    card.addEventListener('keydown', event => {
      if (event.target !== card || !['Enter', ' '].includes(event.key)) return;
      event.preventDefault();
      choose(targets[0] ?? {});
    });
    const header = element('div', 'word-comment-card-heading');
    header.append(element('strong', '', name(comment)),
      element('span', 'muted', local(['第 ' + page + ' 页', 'Slide ' + page])));
    const bodyLabel = local(['无批注正文', 'No comment text']);
    const body = typeof comment.text === 'string'
      ? element('p', 'word-comment-text', comment.text)
      : element('p', 'muted word-comment-text', stringValue(comment.title) || bodyLabel);
    const locate = button(local(['定位批注', 'Locate comment']), () => choose(targets[0] ?? {}), 'locate-fixed');
    header.append(locate);
    card.append(header, body);
    if (targets.length > 1) {
      const list = element('div', 'slide-comment-targets');
      const shapes = records(slides[page - 1]?.elements);
      for (const [index, target] of targets.entries()) {
        const { shapeId, range } = commentTarget(target);
        const fallback = local(['目标 ' + (index + 1), 'Target ' + (index + 1)]);
        const name = shapeId && slideShapeName(shapes, shapeId) || fallback;
        const label = range && target.wholeShape !== true ? name + ' · ' + local([
          '字符 ' + (range.start + 1) + '–' + Math.max(range.start + 1, range.end),
          'characters ' + (range.start + 1) + '–' + Math.max(range.start + 1, range.end),
        ]) : name;
        const link = button(label, () => choose(target), undefined, 'word-comment-locate');
        link.dataset.slideCommentTarget = String(index);
        list.append(link);
      }
      card.append(list);
    }
    if (closed) card.append(element('span', 'word-comment-resolved', local(['已解决', 'Resolved'])));
    for (const reply of records(comment.replies)) {
      const row = element('div', 'word-comment-reply');
      row.dataset.slideCommentReply = stringValue(reply.id);
      row.append(element('strong', '', name(reply)), element('p',
        typeof reply.text === 'string' ? 'word-comment-text' : 'muted word-comment-text',
        typeof reply.text === 'string' ? reply.text : local(['无回复正文', 'No reply text'])));
      card.append(row);
    }
    if (editable) {
      const write = (kind: string, more: Fields = {}) => app.act(() => actions.write({ kind, slideId, commentId, ...more }));
      const more = button(local(['更多批注操作', 'More comment actions']), event => {
        const anchor = event.currentTarget as HTMLElement;
        const position = anchor.getBoundingClientRect();
        const items: MenuAction[] = [];
        if (modern && !closed) items.push({ label: local(['回复批注', 'Reply to comment']), icon: 'reply',
          run: () => composeSlideComment(app, position, slideId, { commentId }, actions.write) });
        if (modern) items.push({ label: local(closed ? ['重新打开批注', 'Reopen comment'] : ['解决批注', 'Resolve comment']),
          icon: closed ? 'rotate-ccw' : 'check', run: () => write('presentation.updateModernComment', { status: closed ? 'active' : 'resolved' }) });
        items.push({ label: local(['删除批注', 'Delete comment']), icon: 'trash-2', danger: true,
          run: () => modern ? write('presentation.deleteModernComment') : write('presentation.deleteComment', { authorId: comment.authorId }) });
        app.popups.menu(anchor, items);
      }, 'ellipsis', 'office-slide-comment-more');
      more.setAttribute('aria-haspopup', 'menu');
      header.append(more);
    }
    root.append(card);
  }
}
