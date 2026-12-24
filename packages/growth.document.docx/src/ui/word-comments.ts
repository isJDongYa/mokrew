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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { itemAt, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { wordFragmentEnd, wordFragmentStart, wordSourceOffset, wordTextPoint } from './word/render/word-paragraph-flow.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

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
  visible: (comment: Fields) => boolean;
  editable: () => boolean;
  write: (command: WordCommand<'word.deleteComment' | 'word.setCommentResolved' | 'word.updateComment' | 'word.replyComment' | 'document.batch'>) => Promise<void>;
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
  type Filter = 'open' | 'resolved' | 'all';
  const active = button(label(['未解决', 'Open']), () => setFilter('open'));
  const done = button(label(['已解决', 'Resolved']), () => setFilter('resolved'));
  const all = button(label(['全部', 'All']), () => setFilter('all'));
  filters.append(active, done, all);
  const previous = button(label(['上一条批注', 'Previous comment']), () => step(-1), 'chevron-up');
  const next = button(label(['下一条批注', 'Next comment']), () => step(1), 'chevron-down');
  tools.append(filters, previous, next);
  const cards = element('div', 'office-side-content word-comment-list');
  pane.append(heading, tools, cards);
  const leader = element('span', 'word-comment-leader');
  leader.setAttribute('aria-hidden', 'true');
  leader.contentEditable = 'false';
  const across = element('span'), along = element('span');
  leader.append(across, along);

  let filter: Filter = 'open';
  let selected = '';
  let selectedReply = '';
  let threads: Thread[] = [];
  let navigate: (paragraph: HTMLElement, range?: Range) => void;
  let painted: { name: string; range: StaticRange }[] = [];
  let geometryFrame = 0;
  const drafts = new Map<string, string>();
  const collapsedReplies = new Set<string>();
  const visible = (thread: Thread) => (options.visible(thread.comment) || thread.replies.some(options.visible))
    && (filter === 'all' || filter === (thread.comment.resolved === true ? 'resolved' : 'open'));
  const complete = (thread: Thread) => options.visible(thread.comment) && thread.replies.every(options.visible);
  const enabled = () => threads.some(visible);
  const caption = (comment: Fields) => stringValue(comment.author) || label(['未知作者', 'Unknown author']);
  const dateFormat = new Intl.DateTimeFormat(app.language, { dateStyle: 'medium', timeStyle: 'short' });
  function date(comment: Fields): HTMLTimeElement | undefined {
    const value = stringValue(comment.date);
    const time = new Date(value);
    if (!Number.isFinite(time.getTime())) return;
    const stamp = element('time', 'word-comment-date', dateFormat.format(time));
    stamp.dateTime = value;
    stamp.title = value;
    return stamp;
  }
  function commentRange(mark: StaticRange): Range {
    const range = document.createRange();
    range.setStart(mark.startContainer, mark.startOffset);
    range.setEnd(mark.endContainer, mark.endOffset);
    return range;
  }
  function scheduleLeader(): void {
    if (geometryFrame) return;
    geometryFrame = requestAnimationFrame(() => {
      geometryFrame = 0;
      const thread = threads.find(thread => thread.id === selected);
      const marker = thread?.marker;
      const paragraph = marker?.closest<HTMLElement>('p[data-paragraph]');
      const source = thread?.ranges[0];
      if (!thread || !marker?.isConnected || marker.hidden || !paragraph || !source || pane.hidden) {
        leader.remove();
        return;
      }
      const range = commentRange(source);
      const frame = documentBody.getBoundingClientRect();
      const button = marker.getBoundingClientRect();
      const text = paragraph.getBoundingClientRect();
      const rect = [...range.getClientRects()].find(box => box.height && box.bottom > frame.top && box.top < frame.bottom);
      const y = button.top + button.height / 2;
      if (!rect || y < frame.top || y > frame.bottom) { leader.remove(); return }
      const start = button.right <= text.left ? text.left : text.right;
      const edge = button.right <= text.left ? button.right : button.left;
      const middle = rect.top + rect.height / 2;
      const left = Math.min(start, edge);
      Object.assign(across.style, { left: left + 'px', top: y + 'px', width: Math.max(1, Math.abs(start - edge)) + 'px' });
      Object.assign(along.style, { left: start + 'px', top: Math.min(y, middle) + 'px', height: Math.max(1, Math.abs(y - middle)) + 'px' });
      leader.dataset.wordCommentLeader = thread.id;
      if (!leader.isConnected) documentBody.append(leader);
    });
  }

  function setOpen(open: boolean): void {
    if (pane.hidden === !open) return;
    pane.hidden = !open;
    if (open) render();
    options.changeVisibility();
    scheduleLeader();
  }

  function setFilter(value: Filter): void {
    filter = value;
    refreshFilter();
    options.changeVisibility();
  }

  function refreshFilter(): void {
    const thread = threads.find(thread=>thread.id===selected && visible(thread));
    if (!thread) selected=selectedReply='';
    else if (selectedReply && !thread.replies.some(r=>r.id===selectedReply && options.visible(r))) selectedReply='';
    paint();
    render();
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
    scheduleLeader();
  }

  function choose(thread: Thread, reveal = true, reply = ''): void {
    selected = thread.id;
    selectedReply = reply;
    paint();
    if (pane.hidden) setOpen(true);
    else render();
    const paragraph = thread.marker?.closest<HTMLElement>('[data-paragraph]');
    if (reveal && paragraph) {
      const mark = thread.ranges[0];
      navigate(paragraph, mark ? commentRange(mark) : undefined);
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
    choose(itemAt(items, index));
    // Move keyboard focus with ribbon/pane navigation after scrolling both surfaces.
    cards.querySelector<HTMLButtonElement>('[data-word-comment-active="true"] [data-word-comment-locate]')
      ?.focus({ preventScroll: true });
  }

  function deleteButton(commentId: string, caption: Caption): HTMLButtonElement {
    const title = label(caption);
    return button(title, event => {
      if (!(event.currentTarget instanceof HTMLElement)) return;
      app.popups.menu(event.currentTarget, [{ label: title, icon: 'trash-2',
        run: () => app.act(() => options.write({ kind: 'word.deleteComment', commentId })) }]);
    }, 'trash-2');
  }

  function render(): void {
    if (pane.hidden) return;
    active.setAttribute('aria-pressed', String(filter === 'open'));
    done.setAttribute('aria-pressed', String(filter === 'resolved'));
    all.setAttribute('aria-pressed', String(filter === 'all'));
    previous.disabled = next.disabled = !enabled();
    const rows = threads.filter(visible).map(thread => {
      const { id, comment, marker } = thread;
      const replies = thread.replies.filter(options.visible);
      const showRoot = options.visible(comment);
      const editing = options.editable() && id === selected;
      const card = element('article', 'word-comment-card');
      card.dataset.wordCommentThread = id;
      card.dataset.wordCommentActive = String(id === selected);
      const header = element('div', 'word-comment-card-heading');
      const locate = button(caption(comment), () => choose(thread), undefined, 'word-comment-locate');
      locate.dataset.wordCommentLocate = id;
      locate.title = marker ? label(['定位正文批注', 'Locate comment in document']) : label(['批注没有可定位的正文锚点', 'Comment has no locatable document anchor']);
      const initials = stringValue(comment.initials) || caption(comment).split(/\s+/u).slice(0, 2).map(part => Array.from(part)[0]).join('');
      const avatar = element('span', 'word-comment-avatar', Array.from(initials).slice(0, 3).join(''));
      avatar.setAttribute('aria-hidden', 'true');
      const byline = element('div', 'word-comment-byline');
      byline.append(locate);
      const stamp = date(comment);
      if (stamp) byline.append(stamp);
      header.append(avatar, byline);
      if (comment.resolved) header.append(element('span', 'word-comment-resolved', label(['已解决', 'Resolved'])));
      const excerpt = element('div', 'word-comment-text', stringValue(comment.text));
      excerpt.addEventListener('click', () => choose(thread));
      if (showRoot) card.append(header, excerpt);
      else {
        const hidden = label(['首条批注已由作者筛选隐藏', 'Original comment filtered by author']);
        const context = button(hidden, () => choose(thread), undefined, 'word-comment-locate');
        context.dataset.wordCommentLocate = id;
        card.append(context);
      }
      let replyList: HTMLElement = card;
      if (replies.length && options.editable()) {
        replyList = element('div', 'word-comment-replies');
        const expand = button('', () => {
          if (collapsedReplies.has(id)) collapsedReplies.delete(id);
          else {
            collapsedReplies.add(id);
            if (selected === id) selectedReply = '';
            replyList.querySelector('[aria-pressed=true]')?.setAttribute('aria-pressed', 'false');
          }
          update();
        }, undefined, 'word-comment-expand');
        const update = () => {
          const closed = collapsedReplies.has(id);
          replyList.hidden = closed;
          const title = label(closed ? ['展开回复', 'Show replies'] : ['收起回复', 'Hide replies']);
          expand.setAttribute('aria-expanded', String(!closed));
          expand.setAttribute('aria-label', title);
          expand.textContent = title + ' (' + replies.length + ')';
        };
        update();
        card.append(expand, replyList);
      }
      for (const reply of replies) {
        const row = element('div', 'word-comment-reply');
        const replyId = stringValue(reply.id);
        row.dataset.wordCommentReply = replyId;
        const author = element('div', 'word-comment-author');
        author.append(element('span', '', caption(reply)));
        const stamp = date(reply);
        if (stamp) author.append(stamp);
        if (editing) author.append(deleteButton(replyId, ['删除回复', 'Delete reply']));
        const content=element('div','word-comment-text',stringValue(reply.text));
        content.setAttribute('role','button');
        content.tabIndex=0;
        content.setAttribute('aria-pressed',String(id===selected && replyId===selectedReply));
        const chooseReply=()=>{
          choose(thread,true,replyId);
          const activeReply = cards.querySelector<HTMLElement>('[data-word-comment-reply] [aria-pressed=true]');
          activeReply?.scrollIntoView({ block: 'nearest' });
          activeReply?.focus({ preventScroll: true });
        };
        content.addEventListener('click',chooseReply);
        content.addEventListener('keydown',event=>{
          if (event.key==='Enter' || event.key===' ') { event.preventDefault(); chooseReply() }
        });
        row.append(author,content);
        replyList.append(row);
      }
      if (!editing || !showRoot) return card;
      const actions = element('div', 'word-comment-actions');
      const resolved = comment.resolved === true;
      const toggle = button(label(resolved ? ['重新打开批注', 'Reopen comment'] : ['解决批注', 'Resolve comment']), () => {
        app.act(() => options.write({ kind: 'word.setCommentResolved', commentId: id, resolved: !resolved }));
      }, resolved ? 'rotate-ccw' : 'check');
      toggle.dataset.wordCommentResolve = id;
      const more = button(label(['更多批注操作', 'More comment actions']), event => {
        if (!(event.currentTarget instanceof HTMLElement)) return;
        const anchor = event.currentTarget;
        const edit = label(['编辑批注', 'Edit comment']);
        const remove = label(['删除批注线程', 'Delete comment thread']);
        app.popups.menu(anchor, [
          { label: edit, icon: 'pencil', run: () => app.form(anchor, [{ id: 'text', label: edit,
            type: 'textarea', value: stringValue(comment.text) }], async ({ text }) => {
            if (text?.trim() && text !== comment.text) await options.write({ kind: 'word.updateComment', commentId: id, text });
          }) },
          { label: remove, disabled: !complete(thread), icon: 'trash-2', separated: true, run: () => {
            if (drafts.get(id)?.trim()) confirmThreads(anchor,[thread]);
            else app.act(() => options.write({ kind:'word.deleteComment',commentId:id }));
          } },
        ]);
      }, 'ellipsis');
      more.setAttribute('aria-haspopup', 'menu');
      actions.append(toggle, more);
      if (!resolved) {
        const form = element('form', 'word-comment-compose');
        const field = element('textarea');
        const prompt = label(['回复批注', 'Reply to comment']);
        field.placeholder = prompt;
        field.setAttribute('aria-label', prompt);
        field.value = drafts.get(id) ?? '';
        const send = button(label(['发送回复', 'Send reply']), () => form.requestSubmit(), 'send');
        const cancel = button(label(['取消回复', 'Discard reply']), () => {
          drafts.delete(id);
          field.value = '';
          updateDraft();
          field.focus({ preventScroll: true });
        }, 'x');
        const updateDraft = () => {
          send.disabled = field.readOnly || !field.value.trim();
          cancel.disabled = field.readOnly || !field.value;
        };
        updateDraft();
        field.addEventListener('input', () => {
          if (field.value) drafts.set(id, field.value);
          else drafts.delete(id);
          updateDraft();
        });
        field.addEventListener('keydown', event => {
          if (event.key !== 'Escape' || event.isComposing || cancel.disabled) return;
          event.preventDefault();
          event.stopPropagation();
          cancel.click();
        });
        form.addEventListener('submit', event => {
          event.preventDefault();
          const text = field.value.trim();
          if (!text || send.disabled) return;
          field.readOnly = true;
          updateDraft();
          app.act(async () => {
            try {
              await options.write({ kind: 'word.replyComment', commentId: id, author: 'mokrew', text });
              if (drafts.get(id)?.trim() === text) drafts.delete(id);
              collapsedReplies.delete(id);
              render();
              if (selected === id) {
                const list = cards.querySelector<HTMLElement>('[data-word-comment-active=true] .word-comment-replies');
                if (list) list.scrollTop = list.scrollHeight;
              }
            } finally {
              field.readOnly = false;
              updateDraft();
            }
          });
        });
        const controls = element('div', 'word-comment-reply-controls');
        controls.append(cancel, send);
        form.append(field, controls);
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
        for (const fragment of paragraphs.get(itemAt(sourceIds, index)) ?? []) {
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
    for (const id of collapsedReplies) if (!replies.has(id)) collapsedReplies.delete(id);
    if (!threads.some(thread => thread.id === selected)) selected = '';
    if (!byId.has(selectedReply)) selectedReply='';
    documentBody.addEventListener('click', event => {
      if (!(event.target instanceof Element) || event.target.closest('a,button,input,textarea,[contenteditable="false"]')
        || !window.getSelection()?.isCollapsed) return;
      const paragraph = event.target.closest<HTMLElement>('[data-paragraph]');
      if (!paragraph || !order.has(paragraph.dataset.paragraph ?? '')) return;
      const caret = document.caretPositionFromPoint(event.clientX, event.clientY);
      if (!caret || !paragraph.contains(caret.offsetNode)) return;
      const offset = wordSourceOffset(paragraph, { node: caret.offsetNode, offset: caret.offset });
      const index = at(paragraph.dataset.paragraph ?? '');
      const hits = threads.filter(thread => {
        const { comment, ranges } = thread;
        const first = at(startId(comment));
        const last = at(endId(comment));
        return visible(thread) && ranges.length && index >= first && index <= last
          && (index !== first || offset >= startOffset(comment)) && (index !== last || offset < endOffset(comment));
      });
      const hit = hits.find(thread => thread.id === selected) ?? hits[0];
      if (hit) choose(hit, false);
      else if (selected) {
        selected=selectedReply='';
        paint();
        render();
      }
    }, { signal });
    documentBody.addEventListener('scroll', scheduleLeader, { passive: true, signal });
    const resize = new ResizeObserver(scheduleLeader);
    resize.observe(documentBody);
    signal.addEventListener('abort', () => {
      clearPaint();
      cancelAnimationFrame(geometryFrame);
      geometryFrame = 0;
      resize.disconnect();
      leader.remove();
    }, { once: true });
    paint();
    render();
  }

  function confirmThreads(anchor:HTMLElement,items:Thread[]) {
      const ids=items.map(item=>item.id);
      const unsent=ids.filter(id=>drafts.get(id)?.trim()).length;
      const labelText=label(['确认删除线程','Confirm deleting threads'])+' · '+ids.length+
        (unsent?' · '+label(['同时丢弃未发送草稿','Also discard unsent drafts'])+' '+unsent:'');
      app.popups.menu(anchor,[{label:labelText,icon:'trash-2',run:()=>{
        if (!options.editable() || !ids.every(id=>threads.some(t=>t.id===id))) return;
        const commands=ids.map(commentId=>({kind:'word.deleteComment' as const,commentId}));
        app.act(()=>options.write(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands}));
      }}]);
  }

  function deleteCurrent(anchor:HTMLElement):void {
    if (!options.editable()) return;
    const thread = threads.find(item => item.id === selected && visible(item));
    if (!thread) {
      deleteMenu(anchor);
      return;
    }
    if (selectedReply) {
      const reply = thread.replies.find(item => item.id === selectedReply && options.visible(item));
      if (reply) app.act(() => options.write({ kind: 'word.deleteComment', commentId:stringValue(reply.id) }));
      return;
    }
    if (complete(thread)) confirmThreads(anchor,[thread]);
    else deleteMenu(anchor);
  }

  function deleteMenu(anchor:HTMLElement):void {
    const activeThread=threads.find(thread=>thread.id===selected && visible(thread));
    const current=activeThread?.replies.find(reply=>reply.id===selectedReply && options.visible(reply));
    const choice=(caption:Caption,items:Thread[])=>({
      label:label(caption),disabled:!options.editable() || !items.length,run:()=>confirmThreads(anchor,items),
    });
    app.popups.menu(anchor,[
      { label:label(['删除当前回复','Delete current reply']),disabled:!options.editable()||!current,
        run:()=>{ if (current && options.editable() && current.id===selectedReply) app.act(()=>options.write({kind:'word.deleteComment',commentId:stringValue(current.id)})) } },
      choice(['删除当前线程','Delete current thread'],activeThread && complete(activeThread)?[activeThread]:[]),
      ...(activeThread?.replies??[]).filter(reply=>reply!==current && options.visible(reply)).map(reply=>({
        label:label(['删除回复','Delete reply'])+' · '+stringValue(reply.text).slice(0,28),
        disabled:!options.editable(),
        run:()=>app.act(()=>options.write({kind:'word.deleteComment',commentId:stringValue(reply.id)})),
      })),
      choice(['删除可见的完整线程','Delete fully visible threads'], threads.filter(item=>visible(item) && complete(item))),
      choice(['删除已解决批注','Delete resolved comments'],threads.filter(item=>item.comment.resolved===true)),
      choice(['删除全部批注','Delete all comments'],threads),
    ]);
  }
  function balloonAnchors() {
    return threads.flatMap(thread => {
      if (!thread.marker || !visible(thread) || !options.visible(thread.comment)) return [];
      return [{ comment: thread.comment, marker: thread.marker,
        range: () => thread.ranges[0] && commentRange(thread.ranges[0]) }];
    });
  }
  return { pane, mount, select, refreshFilter, balloonAnchors, deleteCurrent, deleteMenu, toggle: () => setOpen(pane.hidden), step, enabled, get open() { return !pane.hidden } };
}
