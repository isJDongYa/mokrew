import { button, element, field } from './dom.js';
import { object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { readWordFieldProfile } from './word-field-profile.js';

type Review = { key: string; page: number; slideId: string; comment: Fields; modern: boolean };
export type SlideCommentSelection = { author: string; active: string };
export type SlideCommentTarget = { shapeId?: string; range?: { start: number; end: number } };
type Actions = {
  filter: (author: string) => void;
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

export function composeSlideComment(app: Workbench, anchor: HTMLElement, slideId: string,
  target: { shapeId?: string; commentId?: string }, write: Actions['write']): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  // The object and comment controls are rebuilt when the slide revision refreshes.
  app.form(anchor.getBoundingClientRect(), [{ id: 'text', label: local(['批注内容', 'Comment text']), type: 'textarea' }], async values => {
    const text = values.text?.trim();
    if (!text) throw new Error(local(['请输入批注内容。', 'Enter comment text.']));
    const common = { slideId, text, createdAt: new Date().toISOString(), ...localAuthor(app) };
    await write(target.commentId ? { ...common, kind: 'presentation.replyModernComment', commentId: target.commentId }
      : { ...common, kind: 'presentation.addModernComment',
        anchor: target.shapeId ? { kind: 'drawing', shapeId: target.shapeId } : { kind: 'slide' } });
  }, local(target.commentId ? ['发送回复', 'Send reply'] : ['添加批注', 'Add comment']));
}

function commentTarget(anchor: Fields): SlideCommentTarget {
  const shapeId = stringValue(anchor.shapeId) || undefined;
  const start = anchor.start;
  const length = anchor.length;
  if (anchor.kind !== 'text' || !shapeId || typeof start !== 'number' || typeof length !== 'number') return { shapeId };
  return { shapeId, range: { start, end: start + length } };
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
  const list: Review[] = slides.flatMap((slide, index) => {
    const slideId = stringValue(slide.id);
    return [
      ...records(slide.comments).map(comment => ({ key: `${slideId}:legacy:${comment.authorId}:${comment.id}`,
        page: index + 1, slideId, comment, modern: false })),
      ...records(slide.modernComments).map(comment => ({ key: `${slideId}:modern:${comment.id}`,
        page: index + 1, slideId, comment, modern: true })),
    ];
  });
  const name = (comment: Fields) => stringValue(comment.authorName) || local(['未知作者', 'Unknown author']);
  const author = (comment: Fields, modern: boolean) => (modern ? 'modern:' : 'legacy:') + stringValue(comment.authorId);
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
  filters.append(field(caption, picker));
  root.append(filters);

  const scope = list.filter(({ comment, modern }) => !picker.value
    || [comment, ...records(comment.replies)].some(item => author(item, modern) === picker.value));
  if (!scope.length) root.append(element('p', 'muted slide-comment-empty', local(['没有匹配的批注。', 'No matching comments.'])));
  for (const { key, page, slideId, comment, modern } of scope) {
    const commentId = stringValue(comment.id);
    const anchor = object(comment.anchor);
    const status = stringValue(comment.status) || 'active';
    const resolved = status === 'resolved' || status === 'closed';
    const targets = anchor.kind === 'multiple' ? records(anchor.targets) : [anchor];
    const choose = (target: Fields) => actions.locate(key, page, commentTarget(target));
    const card = element('article', 'word-comment-card slide-comment-card');
    card.dataset.slideComment = key;
    card.dataset.slideCommentStatus = status;
    card.dataset.slideCommentKind = modern ? 'modern' : 'legacy';
    card.dataset.wordCommentActive = String(selected.active === key);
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
    if (resolved) card.append(element('span', 'word-comment-resolved', local(['已解决', 'Resolved'])));
    for (const reply of records(comment.replies)) {
      const row = element('div', 'word-comment-reply');
      row.dataset.slideCommentReply = stringValue(reply.id);
      row.append(element('strong', '', name(reply)), element('p',
        typeof reply.text === 'string' ? 'word-comment-text' : 'muted word-comment-text',
        typeof reply.text === 'string' ? reply.text : local(['无回复正文', 'No reply text'])));
      card.append(row);
    }
    if (editable) {
      const buttons = element('div', 'word-comment-actions');
      const write = (kind: string, more: Fields = {}) => app.act(() => actions.write({ kind, slideId, commentId, ...more }));
      if (modern) {
        if (!resolved) buttons.append(button(local(['回复批注', 'Reply to comment']), event => {
          composeSlideComment(app, event.currentTarget as HTMLElement, slideId, { commentId }, actions.write);
        }, 'reply'));
        buttons.append(button(local(resolved ? ['重新打开批注', 'Reopen comment'] : ['解决批注', 'Resolve comment']),
          () => write('presentation.updateModernComment', { status: resolved ? 'active' : 'resolved' }), resolved ? 'rotate-ccw' : 'check'));
      }
      buttons.append(button(local(['删除批注', 'Delete comment']), () => {
        if (modern) write('presentation.deleteModernComment');
        else write('presentation.deleteComment', { authorId: comment.authorId });
      }, 'trash-2'));
      card.append(buttons);
    }
    root.append(card);
  }
}
