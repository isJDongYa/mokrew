import { button, element } from './dom.js';
import { officeLabel, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import { wordFragmentEnd, wordFragmentStart, wordSourceOffset, wordTextPoint } from './word/render/word-paragraph-flow.js';
import type { Workbench } from './web.js';

type Thread = { id: string; comment: Fields; replies: Fields[]; ranges: StaticRange[]; marker?: HTMLButtonElement };
type Paragraphs = Map<string, HTMLElement[]>;

export function wordCommentThreads(comments: readonly Fields[]) {
  const byId = new Map(comments.map(comment => [stringValue(comment.id), comment]));
  const replies = new Map<string, Fields[]>();
  const roots: Fields[] = [];
  for (const comment of comments) {
    const seen = new Set([stringValue(comment.id)]);
    let ancestor = comment;
    let parent = byId.get(stringValue(ancestor.replyToCommentId));
    while (parent && !seen.has(stringValue(parent.id))) {
      ancestor = parent;
      seen.add(stringValue(ancestor.id));
      parent = byId.get(stringValue(ancestor.replyToCommentId));
    }
    if (parent || ancestor === comment) roots.push(comment);
    else {
      const id = stringValue(ancestor.id);
      const children = replies.get(id) ?? [];
      children.push(comment);
      replies.set(id, children);
    }
  }
  return { roots, replies, byId };
}

export function wordCommentAnchor(comment: Fields, paragraphs: Paragraphs): HTMLElement | undefined {
  const fragments = paragraphs.get(stringValue(comment.startParagraphId));
  const start = Number(comment.startOffset) || 0;
  return fragments?.find(node => start < wordFragmentEnd(node)) ?? fragments?.at(-1);
}

export function createWordComments(app: Workbench, documentBody: HTMLElement, options: {
  changeVisibility: () => void;
  editable: () => boolean;
  write: (command: Fields) => Promise<void>;
}) {
  const label = (caption: Caption) => officeLabel(app, caption);
  const pane = element('aside', 'office-side office-properties word-comments');
  const heading = element('div', 'office-side-title');
  const title = label(['批注', 'Comments']);
  pane.hidden = true;
  pane.setAttribute('aria-label', title);
  heading.append(element('span', '', title), button(label(['关闭批注', 'Close comments']), () => setOpen(false), 'x'));
  const tools = element('div', 'word-comments-tools');
  const filters = element('div', 'word-comments-filters');
  const active = button(label(['未解决', 'Open']), () => setFilter(false));
  const all = button(label(['全部', 'All']), () => setFilter(true));
  filters.append(active, all);
  const previous = button(label(['上一条批注', 'Previous comment']), () => step(-1), 'chevron-up');
  const next = button(label(['下一条批注', 'Next comment']), () => step(1), 'chevron-down');
  tools.append(filters, previous, next);
  const cards = element('div', 'office-side-content word-comment-list');
  pane.append(heading, tools, cards);

  let showAll = false;
  let selected = '';
  let threads: Thread[] = [];
  let navigate: (paragraph: HTMLElement, range?: Range) => void;
  let painted: { name: string; range: StaticRange }[] = [];
  const drafts = new Map<string, string>();
  const visible = (thread: Thread) => showAll || thread.comment.resolved !== true;
  const enabled = () => threads.some(visible);
  const caption = (comment: Fields) => stringValue(comment.author) || label(['未知作者', 'Unknown author']);

  function setOpen(open: boolean): void {
    if (pane.hidden === !open) return;
    pane.hidden = !open;
    if (open) render();
    options.changeVisibility();
  }

  function setFilter(value: boolean): void {
    showAll = value;
    paint();
    render();
    options.changeVisibility();
  }

  function clearPaint(): void {
    for (const { name, range } of painted) {
      const highlight = CSS.highlights?.get(name);
      highlight?.delete(range);
      if (highlight?.size === 0) CSS.highlights.delete(name);
    }
    painted = [];
  }

  function paint(): void {
    clearPaint();
    for (const thread of threads) {
      const shown = visible(thread);
      const chosen = shown && thread.id === selected;
      if (thread.marker) {
        thread.marker.hidden = !shown;
        thread.marker.setAttribute('aria-pressed', String(chosen));
      }
      if (!CSS.highlights || !shown || !thread.ranges.length) continue;
      const name = chosen ? 'word-comment-selected' : 'word-comment-mark';
      let highlight = CSS.highlights.get(name);
      if (!highlight) {
        highlight = new Highlight();
        highlight.priority = chosen ? 1 : 0;
        CSS.highlights.set(name, highlight);
      }
      for (const range of thread.ranges) {
        highlight.add(range);
        painted.push({ name, range });
      }
    }
  }

  function choose(thread: Thread): void {
    selected = thread.id;
    paint();
    if (pane.hidden) setOpen(true);
    else render();
    const paragraph = thread.marker?.closest<HTMLElement>('[data-paragraph]');
    if (paragraph) {
      const mark = thread.ranges[0];
      const range = mark ? document.createRange() : undefined;
      if (range && mark) {
        range.setStart(mark.startContainer, mark.startOffset);
        range.setEnd(mark.endContainer, mark.endOffset);
      }
      navigate(paragraph, range);
    }
    cards.querySelector('[data-word-comment-active="true"]')?.scrollIntoView({ block: 'nearest' });
  }

  function select(id: string): void {
    const thread = threads.find(item => item.id === id);
    if (thread) choose(thread);
  }

  function step(direction: -1 | 1): void {
    const items = threads.filter(visible);
    if (!items.length) return;
    const current = items.findIndex(thread => thread.id === selected);
    const index = current < 0 ? (direction === 1 ? 0 : items.length - 1) : (current + direction + items.length) % items.length;
    choose(items[index]!);
  }

  function deleteButton(commentId: string, caption: Caption): HTMLButtonElement {
    const title = label(caption);
    return button(title, event => {
      app.popups.menu(event.currentTarget as HTMLElement, [{ label: title, icon: 'trash-2',
        run: () => app.act(() => options.write({ kind: 'word.deleteComment', commentId })) }]);
    }, 'trash-2');
  }

  function render(): void {
    if (pane.hidden) return;
    active.setAttribute('aria-pressed', String(!showAll));
    all.setAttribute('aria-pressed', String(showAll));
    previous.disabled = next.disabled = !enabled();
    const rows = threads.filter(visible).map(thread => {
      const { id, comment, replies, marker } = thread;
      const editing = options.editable() && id === selected;
      const card = element('article', 'word-comment-card');
      card.dataset.wordCommentThread = id;
      card.dataset.wordCommentActive = String(id === selected);
      const header = element('div', 'word-comment-card-heading');
      const locate = button(caption(comment), () => choose(thread), undefined, 'word-comment-locate');
      locate.dataset.wordCommentLocate = id;
      locate.title = marker ? label(['定位正文批注', 'Locate comment in document']) : label(['批注没有可定位的正文锚点', 'Comment has no locatable document anchor']);
      header.append(locate);
      if (comment.resolved) header.append(element('span', 'word-comment-resolved', label(['已解决', 'Resolved'])));
      const excerpt = element('div', 'word-comment-text', stringValue(comment.text));
      excerpt.addEventListener('click', () => choose(thread));
      card.append(header, excerpt);
      for (const reply of replies) {
        const row = element('div', 'word-comment-reply');
        const replyId = stringValue(reply.id);
        row.dataset.wordCommentReply = replyId;
        const author = element('div', 'word-comment-author');
        author.append(element('span', '', caption(reply)));
        if (editing) author.append(deleteButton(replyId, ['删除回复', 'Delete reply']));
        row.append(author, element('div', 'word-comment-text', stringValue(reply.text)));
        card.append(row);
      }
      if (!editing) return card;
      const actions = element('div', 'word-comment-actions');
      const resolved = comment.resolved === true;
      const toggle = button(label(resolved ? ['重新打开批注', 'Reopen comment'] : ['解决批注', 'Resolve comment']), () => {
        app.act(() => options.write({ kind: 'word.setCommentResolved', commentId: id, resolved: !resolved }));
      }, resolved ? 'rotate-ccw' : 'check');
      toggle.dataset.wordCommentResolve = id;
      actions.append(toggle, deleteButton(id, ['删除批注线程', 'Delete comment thread']));
      if (!resolved) {
        const form = element('form', 'word-comment-compose');
        const field = element('textarea');
        const prompt = label(['回复批注', 'Reply to comment']);
        field.placeholder = prompt;
        field.setAttribute('aria-label', prompt);
        field.value = drafts.get(id) ?? '';
        const send = button(label(['发送回复', 'Send reply']), () => form.requestSubmit(), 'send');
        send.disabled = !field.value.trim();
        field.addEventListener('input', () => {
          drafts.set(id, field.value);
          send.disabled = !field.value.trim();
        });
        form.addEventListener('submit', event => {
          event.preventDefault();
          const text = field.value.trim();
          if (!text || send.disabled) return;
          send.disabled = true;
          app.act(async () => {
            try {
              await options.write({ kind: 'word.replyComment', commentId: id, author: 'mokrew', text });
              if (drafts.get(id)?.trim() === text) drafts.delete(id);
              render();
            } finally {
              if (send.isConnected) send.disabled = !field.value.trim();
            }
          });
        });
        form.append(field, send);
        card.append(form);
      }
      card.append(actions);
      return card;
    });
    cards.replaceChildren(...(rows.length ? rows : [element('div', 'word-comment-empty muted', label(['没有批注', 'No comments']))]));
  }

  function mount(comments: Fields[], paragraphs: Paragraphs, jump: typeof navigate, signal: AbortSignal): void {
    navigate = jump;
    const order = new Map([...paragraphs.keys()].map((id, index) => [id, index]));
    const startId = (comment: Fields) => stringValue(comment.startParagraphId);
    const endId = (comment: Fields) => stringValue(comment.endParagraphId);
    const startOffset = (comment: Fields) => Number(comment.startOffset) || 0;
    const endOffset = (comment: Fields) => Number(comment.endOffset) || 0;
    const at = (id: string) => order.get(id) ?? Number.MAX_SAFE_INTEGER;
    const { roots, replies, byId } = wordCommentThreads(comments);
    const sourceIds = [...paragraphs.keys()];
    const rails = new Map<HTMLElement, HTMLElement>();
    threads = roots.sort((a, b) => at(startId(a)) - at(startId(b)) || startOffset(a) - startOffset(b)).map(comment => {
      const id = stringValue(comment.id);
      const thread: Thread = { id, comment, replies: replies.get(id) ?? [], ranges: [] };
      const first = at(startId(comment));
      const last = at(endId(comment));
      const anchor = wordCommentAnchor(comment, paragraphs);
      for (let index = first; index <= Math.min(last, sourceIds.length - 1); index++) {
        for (const fragment of paragraphs.get(sourceIds[index]!) ?? []) {
          const start = Math.max(wordFragmentStart(fragment), index === first ? startOffset(comment) : 0);
          const end = Math.min(wordFragmentEnd(fragment), index === last ? endOffset(comment) : Infinity);
          if (start >= end) continue;
          const from = wordTextPoint(fragment, start);
          const to = wordTextPoint(fragment, end);
          thread.ranges.push(new StaticRange({ startContainer: from.node, startOffset: from.offset, endContainer: to.node, endOffset: to.offset }));
        }
      }
      if (anchor) {
        let rail = rails.get(anchor);
        if (!rail) {
          rail = element('span', 'word-comment-rail');
          rail.dataset.wordInlineLength = '0';
          anchor.dataset.wordCommentAnchor = '';
          anchor.append(rail);
          rails.set(anchor, rail);
        }
        const marker = button(title + ' · ' + caption(comment), event => { event.stopPropagation(); choose(thread) }, 'message-square');
        marker.dataset.wordCommentMarker = id;
        rail.append(marker);
        thread.marker = marker;
      }
      return thread;
    });
    for (const id of drafts.keys()) if (!byId.has(id)) drafts.delete(id);
    if (!threads.some(thread => thread.id === selected)) selected = '';
    documentBody.addEventListener('click', event => {
      if (!(event.target instanceof Element) || event.target.closest('a,button,input,textarea,[contenteditable="true"]')
        || !window.getSelection()?.isCollapsed) return;
      const paragraph = event.target.closest<HTMLElement>('[data-paragraph]');
      if (!paragraph || !order.has(paragraph.dataset.paragraph ?? '')) return;
      const caret = document.caretPositionFromPoint(event.clientX, event.clientY);
      if (!caret || !paragraph.contains(caret.offsetNode)) return;
      const offset = wordSourceOffset(paragraph, { node: caret.offsetNode, offset: caret.offset });
      const index = at(paragraph.dataset.paragraph!);
      const hits = threads.filter(thread => {
        const { comment, ranges } = thread;
        const first = at(startId(comment));
        const last = at(endId(comment));
        return visible(thread) && ranges.length && index >= first && index <= last
          && (index !== first || offset >= startOffset(comment)) && (index !== last || offset < endOffset(comment));
      });
      const hit = hits.find(thread => thread.id === selected) ?? hits[0];
      if (hit) choose(hit);
    }, { signal });
    signal.addEventListener('abort', clearPaint, { once: true });
    paint();
    render();
  }

  return { pane, mount, select, toggle: () => setOpen(pane.hidden), step, enabled, get open() { return !pane.hidden } };
}
