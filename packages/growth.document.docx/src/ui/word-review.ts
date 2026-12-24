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
import { readWordPreference, wordValues } from './word-values.js';
import { wordReviewBalloons } from './word-review-balloons.js';
import { wordRevisionAuthors, wordRevisionForMember, wordRevisionMembers, wordLogicalRevisions } from '@mokrew/docx-shared/revision-selection';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { optionalField, itemAt, stringValue, records, object, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export const wordReviewModes = [
  ['markup', ['标记视图', 'All markup']],
  ['final', ['最终稿', 'Final']],
  ['original-markup', ['显示标记的原始状态', 'Original showing markup']],
  ['original', ['原稿', 'Original']],
] as const;

export type WordReviewMode = typeof wordReviewModes[number][0];

const fallbackAuthors = ['#a12638', '#245ba0', '#795196', '#096751', '#854909', '#534d9c', '#216b83', '#4b651b'];
const kinds: Record<string, Caption> = {
  comment: ['批注', 'Comments'],
  insert: ['插入文字', 'Inserted text'],
  delete: ['删除文字', 'Deleted text'],
  'paragraph-insert': ['插入段落标记', 'Inserted paragraph mark'],
  'paragraph-delete': ['删除段落标记', 'Deleted paragraph mark'],
  'move-from': ['移动来源', 'Moved from'],
  'move-to': ['移动目标', 'Moved to'],
  'run-format': ['文字格式', 'Text formatting'],
  'paragraph-format': ['段落格式', 'Paragraph formatting'],
  'table-format': ['表格格式', 'Table formatting'],
  'table-exception-format': ['表格例外属性', 'Table property exceptions'],
  'table-grid-format': ['表格网格', 'Table grid formatting'],
  'row-insert': ['插入表格行', 'Inserted row'],
  'row-delete': ['删除表格行', 'Deleted row'],
  'row-format': ['行格式', 'Row formatting'],
  'cell-insert': ['插入单元格', 'Inserted cell'],
  'cell-delete': ['删除单元格', 'Deleted cell'],
  'cell-format': ['单元格格式', 'Cell formatting'],
  'section-format': ['分节格式', 'Section formatting'],
};

const isColor = (value: unknown): value is string => typeof value === 'string' && /^#[0-9a-f]{6}$/iu.test(value);

// Resolve on AST offsets before the edit. Rejecting a deletion, accepting
// inserted text or retaining a formatting change leaves its range selected.
export function resolvedWordRange(paragraph: Fields | undefined, id: string, resolution: string) {
  if (!paragraph || !id) return;
  let offset = 0;
  let start: number | undefined;
  let end = 0;
  let kind: string | undefined;
  for (const run of records(paragraph.runs)) {
    const revision = object(run.revision);
    const mark = revision.id === id ? revision : records(run.reviewMarkers).find(item => item.id === id);
    const length = stringValue(run.text).length;
    if (mark) {
      if (kind && (mark.type !== kind || end !== offset)) return;
      kind = stringValue(mark.type);
      start ??= offset;
      end = offset + length;
    }
    offset += length;
  }
  if (start === undefined || !kind || !['insert', 'delete', 'run-format'].includes(kind)) return;
  const removed = kind === 'insert' && resolution === 'reject' || kind === 'delete' && resolution === 'accept';
  return { paragraphId: stringValue(paragraph.id), start, end, after: removed ? start : end };
}

export function createWordReview(app: Workbench, key: string, doc: HTMLElement, openMode: (mode: WordReviewMode) => void,
  changeVisibility: () => void, resolveCurrent: (id: string, resolution: 'accept' | 'reject') => void) {
  const label = (value: Caption) => officeLabel(app, value);
  const unknownAuthor = label(['未知作者', 'Unknown author']);
  let preferred: { mode?: unknown; hidden?: unknown; colors?: unknown; hiddenKinds?:unknown } = {};
  try { preferred = object(readWordPreference(key)) } catch { /* Use defaults. */ }
  let mode: WordReviewMode = wordReviewModes.find(([value]) => value === preferred.mode)?.[0] ?? 'markup';
  let fromDate='',toDate='';
  const dayOf=(date:unknown)=>{
    const raw=stringValue(date);
    if(!/^\d{4}-\d{2}-\d{2}/u.test(raw))return '';
    const value=new Date(raw);
    if(!Number.isFinite(value.getTime()))return '';
    return [value.getFullYear(),String(value.getMonth()+1).padStart(2,'0'),String(value.getDate()).padStart(2,'0')].join('-');
  };
  const canFilterDates=(revisions:Fields[])=>!!fromDate||!!toDate||
    revisions.some(r=>wordRevisionMembers(r).some(m=>dayOf(m.date)));
  const inRange=(date:unknown)=>{
    if(!fromDate&&!toDate)return true;
    const day=dayOf(date);
    return !!day && (!fromDate||day>=fromDate) && (!toDate||day<=toDate);
  };
  let activeId: string | undefined;
  let resolvedIndex: number | undefined;
  const hidden = new Set(wordValues(preferred.hidden).filter(author => typeof author === 'string'));
  const hiddenKinds=new Set(wordValues(preferred.hiddenKinds).filter(v=>typeof v==='string'));
  const colors = new Map<string, string>(Object.entries(object(preferred.colors))
    .filter((entry): entry is [string, string] => isColor(entry[1])));
  const save = () => localStorage.setItem(key, JSON.stringify({ mode, hidden: [...hidden], hiddenKinds:[...hiddenKinds], colors: Object.fromEntries(colors) }));
  const caption = (kind: string, author: string) => (author || unknownAuthor) + ' · ' + label(kinds[kind] ?? ['修订', 'Change']);

  function colorFor(author: string): string {
    let color = colors.get(author);
    if (!color) {
      const occupied = new Set(colors.values());
      color = fallbackAuthors.find(candidate => !occupied.has(candidate)) ?? itemAt(fallbackAuthors, colors.size % fallbackAuthors.length);
      colors.set(author, color);
      save();
    }
    return color;
  }

  const balloons = wordReviewBalloons(app,doc,kind=>label(kinds[kind]??['修订','Change']),colorFor,changeVisibility);

  function paint(node: HTMLElement, printMarkup = false): void {
    const author = node.dataset.wordRevisionAuthor ?? '';
    const visible = printMarkup || !hidden.has(author) && !hiddenKinds.has(node.dataset.wordRevisionType??'') && inRange(node.dataset.wordRevisionDate);
    node.dataset.wordRevisionVisible = String(visible);
    node.style.setProperty('--word-review-color', colorFor(author));
    if (visible) node.title = caption(node.dataset.wordRevisionType ?? '', author);
    else {
      node.removeAttribute('title');
      node.removeAttribute('data-word-revision-located');
    }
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
    node.dataset.wordRevisionDate = stringValue(revision.date);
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
      label: label(name), ...optionalField('icon', value === mode ? 'check' : undefined),
      run: () => { if (mode !== value) openMode(value) },
    })));
  }

  function showTracking(anchor: HTMLElement) {
    const key = app.storage(':word-revision-author');
    app.form(anchor, [
      { id: 'author', label: label(['本机修订作者', 'Local revision author']), value: localStorage.getItem(key) || 'mokrew' },
    ], values => {
      const name = values.author?.trim() ?? '';
      if (!name || name.length > 255 || /[\u0000-\u001f]/u.test(name)) {
        throw new Error(label(['请输入 1 至 255 个字符的作者姓名', 'Enter an author name of 1–255 characters']));
      }
      localStorage.setItem(key, name);
    });
  }

  function showTrackingOptions(anchor: HTMLElement) {
    const author = localStorage.getItem(app.storage(':word-revision-author')) || 'mokrew';
    const color = colors.get(author) ?? itemAt(fallbackAuthors, 0);
    app.form(anchor, [
      {id:'color',label:label(['本机作者的修订颜色','Local revision color']),type:'color',value:color},
      {id:'display',label:label(['修订显示方式','Display for review']),value:mode,
        options:wordReviewModes.map(([value,caption])=>({value,label:label(caption)}))},
    ], values=>{
      const target = wordReviewModes.find(([value])=>value===values.display)?.[0];
      if (!isColor(values.color) || !target) return;
      if (values.color.toLowerCase() !== color.toLowerCase()) {
        colors.set(author,values.color);
        save();paintAuthor(author);
      }
      if (target !== mode) openMode(target);
    });
  }

  function showOrientation(anchor: HTMLElement) {
    const options = [
      ['vertical', ['垂直审阅窗格', 'Vertical reviewing pane']],
      ['horizontal', ['水平审阅窗格', 'Horizontal reviewing pane']],
      [undefined, ['关闭审阅窗格', 'Close reviewing pane']],
    ] as const;
    app.popups.menu(anchor, options.map(([value, caption]) => ({
      label: label(caption), ...optionalField('icon', orientation === value ? 'check' : undefined),
      run: () => setOrientation(value),
    })));
  }

  function showAuthors(anchor: HTMLElement, revisions: Fields[], comments: Fields[], refresh: () => void): void {
    const panel = element('div', 'menu office-word-review-authors');
    panel.setAttribute('aria-label', label(['修订作者', 'Review authors']));
    panel.append(element('strong', '', label(['修订作者', 'Review authors'])));
    const authors = new Set([...wordRevisionAuthors(revisions), ...comments.map(item => stringValue(item.author))]);
    const all = button(label(['显示所有作者', 'Show all authors']), () => {
      hidden.clear();
      save();
      for (const toggle of panel.querySelectorAll<HTMLInputElement>('input[type=checkbox]')) toggle.checked = true;
      for (const node of doc.querySelectorAll<HTMLElement>('[data-word-revision]')) paint(node);
      filtersChanged(revisions, refresh);
    }, 'users');
    panel.append(all);
    for (const author of authors) {
      const name = author || unknownAuthor;
      const row = element('div', 'office-word-review-author');
      const toggleLabel = element('label');
      const toggle = element('input');
      toggle.type = 'checkbox';
      toggle.checked = !hidden.has(author);
      toggle.setAttribute('aria-label',name);
      toggleLabel.append(toggle, element('span', '', name));
      toggle.addEventListener('change', () => {
        if (toggle.checked) hidden.delete(author);
        else hidden.add(author);
        save();
        paintAuthor(author);
        filtersChanged(revisions, refresh);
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
    app.popups.open(anchor.getBoundingClientRect(), panel);
  }

  function showMoves(anchor: HTMLElement, revisions: Fields[], jump: (id: string, members: string[]) => void,
    resolve: (revisionId: string, resolution: 'accept' | 'reject') => Promise<void>): void {
    const panel = element('div', 'menu office-word-review-authors office-word-review-moves');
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
    app.popups.open(anchor.getBoundingClientRect(), panel);
  }

  // Final and markup are identical for an empty review layer. Keep the
  // canonical editable projection until a real revision or comment arrives.
  let emptyFinal=false;
  const displayMode=():WordReviewMode=>emptyFinal?'final':mode;
  const marked = () => displayMode() === 'markup' || mode === 'original-markup';
  const visible = (revision: Fields) => marked() && wordRevisionMembers(revision).some(member =>
    !hidden.has(stringValue(member.author)) && !hiddenKinds.has(stringValue(member.type)) && inRange(member.date));
  // A move has two paper destinations and one logical row in the review pane.
  function selectedRevision(revisions: Fields[]): Fields | undefined {
    const hit = activeId ? wordRevisionForMember(revisions, activeId) : undefined;
    if (!hit || !visible(hit)) return undefined;
    return hit.type === 'move-to' && hit.pairedRevisionId
      ? revisions.find(item => item.id === hit.pairedRevisionId) : hit;
  }
  function filtersChanged(revisions:Fields[], refresh:()=>void) {
    refresh();
    const selected = selectedRevision(revisions);
    if (activeId && (!selected || !visible(selected))) activeId = undefined;
    changeVisibility();
  }
  function repaint(revisions:Fields[],refresh:()=>void) {
    for (const node of doc.querySelectorAll<HTMLElement>('[data-word-revision]')) paint(node);
    filtersChanged(revisions,refresh);
  }
  function showDates(anchor:HTMLElement,revisions:Fields[],refresh:()=>void) {
    if(!canFilterDates(revisions))return;
    app.form(anchor,[
      {id:'from',label:label(['起始日期','From date']),type:'date',value:fromDate},
      {id:'to',label:label(['结束日期','To date']),type:'date',value:toDate},
    ],values=>{
      if(values.from&&values.to&&values.from>values.to)throw new Error(label(['结束日期不能早于起始日期','End date precedes start date']));
      fromDate=values.from??'';
      toDate=values.to??'';
      repaint(revisions,refresh);
    },label(['应用','Apply']),form=>{
      const clear=button(label(['清除时间筛选','Clear date filter']),()=>{
        for(const field of form.querySelectorAll<HTMLInputElement>('input[type=date]'))field.value='';
        form.requestSubmit();
      },'x');
      clear.type='button';
      form.append(clear);
      return undefined;
    });
  }
  function showMarkup(anchor:HTMLElement,revisions:Fields[],comments:Fields[],refresh:()=>void) {
    const group=(caption:Caption,types:string[])=>{
      const checked=types.every(type=>!hiddenKinds.has(type));
      return {label:label(caption),checked,checkbox:true,run:()=>{
        for(const type of types)if(checked)hiddenKinds.add(type);else hiddenKinds.delete(type);
        save();repaint(revisions,refresh);
      }};
    };
    app.popups.menu(anchor,[
      group(['批注','Comments'],['comment']),
      group(['插入和删除','Insertions and deletions'],['insert','delete','paragraph-insert','paragraph-delete',
        'row-insert','row-delete','cell-insert','cell-delete']),
      group(['格式设置','Formatting'],Object.keys(kinds).filter(k=>k.endsWith('-format'))),
      {label:label(['审阅人','Reviewers']),disabled:!revisions.length&&!comments.length,separated:true,
        run:()=>showAuthors(anchor,revisions,comments,refresh)},
      {label:label(['审阅时间','Review dates']),disabled:!canFilterDates(revisions),
        run:()=>showDates(anchor,revisions,refresh)},
      balloons.menu(),
      {label:label(['显示所有标记','Show all markup']),separated:true,run:()=>{
        hidden.clear();hiddenKinds.clear();fromDate=toDate='';
        save();repaint(revisions,refresh);
      }},
    ]);
  }
  function showKinds(anchor:HTMLElement,revisions:Fields[],comments:Fields[],refresh:()=>void) {
    const panel=element('div','menu word-review-filter');
    panel.append(button(label(['显示所有标记', 'Show all markup']), () => {
      hidden.clear();
      hiddenKinds.clear();fromDate=toDate='';
      save();
      for (const toggle of panel.querySelectorAll<HTMLInputElement>('input[type=checkbox]')) toggle.checked = true;
      for (const node of doc.querySelectorAll<HTMLElement>('[data-word-revision]')) paint(node);
      filtersChanged(revisions, refresh);
    }, 'check-check'));
    const types = new Set(revisions.flatMap(wordRevisionMembers).map(r=>stringValue(r.type)));
    if (comments.length) types.add('comment');
    for (const name of types) {
      const item=element('label');
      const toggle=element('input');
      toggle.type='checkbox';
      toggle.checked=!hiddenKinds.has(name);
      toggle.setAttribute('aria-label',label(kinds[name]??['其他','Other']));
      toggle.onchange=()=>{
        if (toggle.checked) hiddenKinds.delete(name);
        else hiddenKinds.add(name);
        save();
        for (const node of doc.querySelectorAll<HTMLElement>('[data-word-revision]')) paint(node);
        filtersChanged(revisions, refresh);
      };
      item.append(toggle,element('span','',toggle.getAttribute('aria-label') ?? ''));
      panel.append(item);
    }
    app.popups.open(anchor.getBoundingClientRect(),panel);
  }
  let orientation:'vertical'|'horizontal'|undefined = mode === 'original-markup' ? 'vertical' : undefined;
  let priorOrientation: 'vertical' | 'horizontal' | undefined;
  const pane=element('aside','word-local-review');
  pane.setAttribute('aria-label',label(['审阅窗格','Reviewing pane']));
  const list=element('div','word-local-review-list');
  const title=element('strong');
  const header=element('header');
  const sizes = new Map<string,string>();
  const hidePane=()=>{pane.remove();balloons.close();orientation=undefined};
  const setOrientation=(value:typeof orientation)=>{
    if (orientation) sizes.set(orientation,orientation==='horizontal'?pane.style.height:pane.style.width);
    if (!value) hidePane();
    else {
      pane.style.height=value==='horizontal'?sizes.get(value)??'':'';
      pane.style.width=value==='vertical'?sizes.get(value)??'':'';
      orientation=value;
    }
    changeVisibility();
  };
  header.append(title,button(label(['垂直','Vertical']),()=>setOrientation('vertical'),'panel-right'),
    button(label(['水平','Horizontal']),()=>setOrientation('horizontal'),'panel-bottom'),
    button(label(['关闭审阅窗格','Close reviewing pane']),()=>setOrientation(undefined),'x'));
  pane.append(header,list);
  function renderPane(workspace:HTMLElement,center:HTMLElement,revisions:Fields[],jump:(id:string,members:string[])=>void,
    commentAnchors:()=>Parameters<typeof balloons.render>[2]) {
    if (mode === 'original-markup') {
      const ids = new Set(revisions.filter(visible).map(item => stringValue(item.id)));
      for (const node of doc.querySelectorAll<HTMLElement>('[data-word-original-changes]')) {
        const shown = (node.dataset.wordOriginalChanges ?? '').split(' ').some(id => ids.has(id));
        node.toggleAttribute('data-word-original-visible', shown);
        if (!shown) node.removeAttribute('data-word-revision-located');
      }
    }
    if (balloons.active && marked()) balloons.render(center,revisions.filter(visible),commentAnchors(),jump);
    else balloons.close();
    if (!orientation || !marked()) {pane.remove();return}
    const filtered=wordLogicalRevisions(revisions).filter(visible);
    pane.dataset.orientation=orientation;
    header.querySelectorAll('button').forEach((button,i)=>{
      if (i<2) button.setAttribute('aria-pressed',String(orientation===(i===0?'vertical':'horizontal')));
    });
    const owner=orientation==='vertical'?workspace:center;
    if (owner!==pane.parentElement) owner.append(pane);
    const scroll=list.scrollTop;
    title.textContent=label(['修订','Changes'])+' · '+filtered.length;
    const selected = selectedRevision(revisions);
    const buttons = filtered.map(revision=>{
      const id=stringValue(revision.id), members=wordRevisionMembers(revision).map(item=>stringValue(item.id));
      const name=caption(stringValue(revision.type),stringValue(revision.author));
      const row=button(name,()=>jump(id,members));
      row.dataset.change=id;
      row.setAttribute('aria-pressed',String(id===selected?.id));
      row.append(element('span','',stringValue(revision.text).slice(0,140)));
      return row;
    });
    list.replaceChildren(...buttons);
    list.scrollTop=scroll;
    if (pane.dataset.active!==(activeId??'')) {
      pane.dataset.active=activeId??'';
      list.querySelector('[aria-pressed=true]')?.scrollIntoView({block:'nearest'});
    }
  }

  function modeButton(): HTMLButtonElement {
    const current = (wordReviewModes.find(([value]) => value === mode) ?? itemAt(wordReviewModes,0))[1];
    const control = button(label(['修订显示', 'Revision display']), event => {if(event.currentTarget instanceof HTMLElement)showModes(event.currentTarget)}, 'git-compare');
    control.setAttribute('aria-haspopup', 'menu');
    control.dataset.wordReviewCurrent = mode;
    control.title = label(current);
    return control;
  }

  return {
    get mode() { return mode },
    get marked() { return marked() },
    get displayMode() { return displayMode() },
    resetEmptyDisplay() {
      if (!emptyFinal) return;
      emptyFinal=false;
      doc.dataset.wordReviewMode=mode;
    },
    toggleMarkup(hasItems:boolean) {
      if (!hasItems && mode==='markup') {
        emptyFinal=!emptyFinal;
        doc.dataset.wordReviewMode=displayMode();
        changeVisibility();
        return;
      }
      // Keep the original/final projection when hiding or restoring markup.
      openMode(mode==='original' ? 'original-markup' : mode==='original-markup' ? 'original'
        : mode==='markup' ? 'final' : 'markup');
    },
    get projection() { return mode === 'original-markup' ? 'original' : mode },
    get activeId() { return activeId },
    setMode(value: WordReviewMode) {
      emptyFinal=false;
      if (value === 'original-markup' && mode !== value) {
        priorOrientation = orientation;
        orientation ??= 'vertical';
      } else if (mode === 'original-markup' && value !== mode) orientation = priorOrientation;
      mode = value;
      resolvedIndex = undefined;
      save();
    },
    resolveCurrent,
    get resolvedIndex() { return resolvedIndex },
    select(id?: string, index?: number) { activeId = id; resolvedIndex = index },
    commentVisible: (entry:Fields) => marked() && !hiddenKinds.has('comment') && !hidden.has(stringValue(entry.author)),
    visible,selectedRevision,showKinds,showMarkup,showDates,canFilterDates,get dateFilter(){return !!fromDate||!!toDate},
    renderPane,hidePane,setOrientation,get orientation(){return orientation},
    mark, badge, showTracking, showTrackingOptions, showOrientation, showAuthors, showModes, showMoves, modeButton, caption,
  };
}

export type WordReview = ReturnType<typeof createWordReview>;
