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
import type { SpreadsheetEdit } from './sheet-workbench.js';
import { sheetAddress } from '@mokrew/document/sheet-layout';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Anchor } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { optionalField, omitUndefined, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

export type SheetReviewRequest = 'view' | 'editThread' | 'newThread' | 'newNote' | 'previous' | 'next';
type Target = { sheet: string; cell: string };
type Author = { displayName: string; userId: string; providerId: string };
type Note = { threadFallback?: boolean; id?: string; text: string; author: string };
type Message = { id: string; text: string; author: string; parent?: string; time?: string };
type Thread = { done: boolean; root: string; messages: Message[] };
type Entry = {
  target: Target; sheetName: string; sheetPosition: number; row: number; column: number; readonly: boolean;
  note?: Note; thread?: Thread;
};
type ReviewOptions = {
  sheets(): Fields[]; editable(): boolean; author(): Author;
  locate(target: Target): boolean; write(command: SpreadsheetEdit): Promise<void>;
};

function annotations(sheets: Fields[]): Entry[] {
  return sheets.flatMap((sheet, sheetPosition) => {
    if (sheet.kind !== 'worksheet' || sheet.state === 'hidden' || sheet.state === 'veryHidden') return [];
    const review = object(sheet.review);
    const map = new Map<string, Entry>();
    function entry(cell: string): Entry | undefined {
      const position = sheetAddress(cell);
      if (!position) return;
      let current = map.get(cell);
      if (!current) {
        const protection = object(review.protection);
        current = { ...position, target: { sheet: stringValue(sheet.id), cell }, sheetName: stringValue(sheet.name),
          sheetPosition, readonly: protection.sheet === true && protection.objects === true };
        map.set(cell, current);
      }
      return current;
    }
    for (const note of records(review.classicComments)) {
      const current = entry(stringValue(note.ref));
      if (current) current.note = { threadFallback:note.threadFallback===true, ...optionalField('id', stringValue(note.id) || undefined), text: stringValue(note.text), author: stringValue(note.author) };
    }
    for (const thread of records(review.conversations)) {
      const current = entry(stringValue(thread.reference));
      const messages = records(thread.messages).map(message => omitUndefined({
        id: stringValue(message.id), text: stringValue(message.text), author: stringValue(object(message.author).displayName),
        parent: stringValue(message.parentId) || undefined, time: stringValue(message.createdAt) || undefined,
      }));
      if (current && messages[0]) current.thread = { done: thread.done === true, root: messages[0].id, messages };
    }
    return [...map.values()].sort((left, right) => left.row - right.row || left.column - right.column);
  });
}

export function openSheetReview(app: Workbench, anchor: Anchor, initial: Target, requested: SheetReviewRequest,
  options: ReviewOptions): void {
  const local = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const caption = local('批注与备注', 'Comments and notes');
  const panel = element('section', 'menu form-popover sheet-review');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', caption);
  const header = element('header', 'sheet-review-header');
  header.append(element('strong', '', caption), button(app.tr('close'), () => app.popups.close(true), 'x'));
  const nav = element('nav', 'sheet-review-navigation');
  const address = element('strong');
  const previous = button(local('上一条批注或备注', 'Previous comment or note'), () => navigate(-1), 'chevron-left');
  const next = button(local('下一条批注或备注', 'Next comment or note'), () => navigate(1), 'chevron-right');
  const pager = element('span', 'muted');
  pager.setAttribute('role', 'status');
  nav.append(previous, address, pager, next);
  const body = element('div', 'sheet-review-body');
  panel.append(header, nav, body);
  let target = initial;
  let editingId:string|undefined;
  let form: 'editThread'|'newThread' | 'note' | 'reply' | undefined = requested==='editThread'?'editThread':requested === 'newNote' ? 'note' : requested === 'newThread' ? 'newThread' : undefined;
  let pending = false;
  let closeOnSave=false;

  const same = (position: Target) => position.sheet === target.sheet && position.cell === target.cell;
  function navigate(direction: -1 | 1) {
    if (pending) return;
    const sheets = options.sheets();
    const entries = annotations(sheets);
    if (!entries.length) return;
    const index = entries.findIndex(item => same(item.target));
    let at = index + direction;
    if (index < 0) {
      const active = sheetAddress(target.cell);
      const position = sheets.findIndex(item => item.id === target.sheet);
      const compare = (item: Entry) => item.sheetPosition - position || item.row - (active?.row ?? 0) || item.column - (active?.column ?? 0);
      at = direction === 1 ? entries.findIndex(item => compare(item) > 0) : entries.findLastIndex(item => compare(item) < 0);
      if (at < 0) at = direction === 1 ? 0 : entries.length - 1;
    }
    const current = entries[(at + entries.length) % entries.length];
    if (current && options.locate(current.target)) target = current.target;
    form = undefined;
    render();
  }
  async function write(command: SpreadsheetEdit,dismiss=false) {
    if (pending) return;
    pending = true;
    panel.setAttribute('aria-busy', 'true');
    try {
      await options.write(command);
      if(dismiss){
        if(panel.isConnected)app.popups.close();
        return;
      }
      form = undefined;
      render();
    } finally {
      pending = false;
      panel.removeAttribute('aria-busy');
    }
  }
  function editor(note: Note | undefined, thread: Thread | undefined) {
    const type = form;
    const title = type === 'note' ? note ? local('编辑备注', 'Edit note') : local('新建备注', 'New note')
      : type==='editThread'?local('编辑批注','Edit comment'):type === 'reply' ? local('回复批注', 'Reply to comment') : local('新建批注', 'New comment');
    const box = element('form', 'sheet-review-editor');
    const label = element('label', '', title);
    if (type==='note') {
      label.replaceChildren(element('strong','sheet-note-author',(note?.author || options.author().displayName)+'：'));
      panel.dataset.noteEditor='true';
    }
    const input = element('textarea');
    input.maxLength = 32767;
    input.rows = 4;
    input.setAttribute('aria-label', title);
    const original=thread?.messages.find(m=>m.id===(editingId??thread.root));
    input.value = type === 'note' ? note?.text ?? '' : type==='editThread'? original?.text??'':'';
    label.append(input);
    const actions = element('div', 'sheet-review-actions');
    const submit = element('button', 'primary-button', local('保存', 'Save'));
    submit.type = 'submit';
    submit.disabled = !input.value.trim();
    input.addEventListener('input', () => { submit.disabled = !input.value.trim() });
    input.addEventListener('keydown',event=>{
      if(event.key==='Enter' && (event.metaKey||event.ctrlKey) && !event.isComposing){
        event.preventDefault();
        if(!submit.disabled)box.requestSubmit();
      }
    });
    actions.append(button(app.tr('cancel'), () => { form = undefined; render() }), submit);
    box.append(label, actions);
    box.addEventListener('submit', event => {
      event.preventDefault();
      const value = input.value;
      if (!value.trim() || pending) return;
      const author = options.author();
      const dismiss = closeOnSave;
      if(type==='editThread'&&original){
        app.act(()=>write({kind:'sheet.setThreadedCommentText',sheetId:target.sheet,commentId:original.id,text:value}));
        return;
      }
      app.act(() => type === 'note'
        ? write({ kind: 'sheet.setComment', sheetId: target.sheet, cell: target.cell, author: note?.author ?? author.displayName,
          ...(note?.id ? { noteId: note.id } : {}), text: { kind: 'plain', text: value } },dismiss)
        : write({ kind: 'sheet.addThreadedComment', sheetId: target.sheet, cell: target.cell, text: value, author,
          createdAt: new Date().toISOString(), ...(type === 'reply' && thread ? { parentId: thread.root } : {}) }));
    });
    body.append(box);
    queueMicrotask(() => { if (input.isConnected) input.focus() });
  }
  function action(label: string, type: typeof form) {
    return button(label, () => { form = type; render() });
  }
  function render() {
    const sheets = options.sheets();
    const entries = annotations(sheets);
    const index = entries.findIndex(item => same(item.target));
    const current = entries[index];
    const sheet = sheets.find(item => item.id === target.sheet);
    const protection = object(object(sheet?.review).protection);
    const canWrite = !current?.note?.threadFallback && options.editable() && !current?.readonly && !(protection.sheet === true && protection.objects === true);
    address.textContent = (current?.sheetName || stringValue(sheet?.name)) + '!' + target.cell;
    nav.dataset.address = target.cell;
    nav.dataset.sheet = target.sheet;
    pager.textContent = index >= 0 ? (index + 1) + ' / ' + entries.length : String(entries.length);
    previous.disabled = next.disabled = !entries.length;
    body.replaceChildren();
    delete panel.dataset.noteEditor;
    const { note, thread } = current ?? {};
    if(note?.threadFallback)form=undefined;
    if(form==='editThread'&&(!thread||thread.done))form=undefined;
    if (form === 'newThread' && (note || thread) || form === 'note' && thread && !note
      || form === 'reply' && (!thread || thread.done)) form = undefined;
    const actions = element('div', 'sheet-review-actions');
    if (note && form!=='note') {
      const card = element('article', 'sheet-review-note');
      if (note.threadFallback) {
        card.dataset.threadFallback = 'true';
        card.append(element('strong', '', local('批注留存文字（只读）','Saved comment text (read-only)')),
          element('div', 'muted', local('此文件缺少原对话。请从原件查看完整回复。','Thread missing. Open the original workbook for the full conversation.')));
      } else card.append(element('strong', '', note.author));
      card.append(element('p', '', note.text));
      body.append(card);
      if (canWrite && !form) actions.append(action(local('编辑备注','Edit note'),'note'),
        button(local('删除备注','Delete note'),()=>app.act(()=>write({kind:'sheet.deleteComment',sheetId:target.sheet,cell:target.cell,...optionalField('noteId',note.id)}))));
    }
    if (thread) {
      const list = element('div', 'sheet-review-thread');
      list.dataset.thread = thread.root;
      list.dataset.resolved = String(thread.done);
      if (thread.done) list.append(element('div', 'sheet-review-state muted', local('已解决', 'Resolved')));
      const depths = new Map<string, number>();
      for (const message of thread.messages) {
        const depth = message.parent ? (depths.get(message.parent.toUpperCase()) ?? 0) + 1 : 0;
        depths.set(message.id.toUpperCase(), depth);
        const article = element('article', 'sheet-review-message');
        article.dataset.message = message.id;
        if (message.parent) article.dataset.parent = message.parent;
        article.style.marginInlineStart = Math.min(depth, 4) * 12 + 'px';
        const who = element('div', 'sheet-review-message-head');
        who.append(element('strong', '', message.author), element('span', 'muted', message.time ?? ''));
        article.append(who, element('p', '', message.text));
        if(canWrite&&!form&&!thread.done){
          const change=button(local('编辑批注','Edit comment'),()=>{editingId=message.id;form='editThread';render()},'pencil','flat-button');
          const remove=button(local('删除批注','Delete comment'),()=>app.act(()=>write({
            kind:'sheet.deleteThreadedComment',sheetId:target.sheet,commentId:message.id,deleteReplies:true,
          })),'trash-2','flat-button');
          who.append(change,remove);
        }
        list.append(article);
      }
      body.append(list);
      if (canWrite && !form) {
        if (!thread.done) actions.append(action(local('回复批注', 'Reply to comment'), 'reply'));
        actions.append(button(thread.done ? local('重新打开批注', 'Reopen comment') : local('解决批注', 'Resolve comment'),
          () => app.act(() => write({ kind: 'sheet.setThreadedCommentDone', sheetId: target.sheet, commentId: thread.root, done: !thread.done }))));
      }
    }
    if (!note && !thread && !form) {
      body.append(element('p', 'muted', local('当前单元格没有批注或备注', 'No comment or note in this cell')));
      if (canWrite) actions.append(action(local('新建批注对话', 'New comment thread'), 'newThread'), action(local('新建备注', 'New note'), 'note'));
    }
    if (form && canWrite) editor(note, thread);
    if (actions.childElementCount) body.append(actions);
  }
  const events=new AbortController();
  app.popups.open(anchor, panel, true, false, requested==='newNote'?'right':'bottom',()=>events.abort());
  // Committing by clicking off the note must keep the old target. Escape,
  // Cancel, a document switch and other programmatic closes never commit.
  panel.parentElement?.querySelector('.backdrop')?.addEventListener('pointerdown',event=>{
    if (!panel.dataset.noteEditor || pending) return;
    const box=panel.querySelector<HTMLFormElement>('form.sheet-review-editor');
    const text=box?.querySelector('textarea')?.value;
    const previous=annotations(options.sheets()).find(item=>same(item.target))?.note?.text;
    if(!box||!text?.trim()||text===previous)return;
    event.stopImmediatePropagation();
    closeOnSave=true;
    box.requestSubmit();
    closeOnSave=false;
  },{capture:true,signal:events.signal});
  if (requested === 'previous') navigate(-1);
  else if (requested === 'next') navigate(1);
  else render();
}
