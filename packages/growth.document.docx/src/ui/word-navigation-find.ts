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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { openWordAdvancedFind, WordFindState, WordFindHit } from './word-advanced-find.js';

export function wordNavigationFind(label: (caption: Caption) => string, name: string, state: WordFindState,
  source: Parameters<typeof openWordAdvancedFind>[3], advanced: (replace: boolean) => void, close: () => void) {
  const panel = element('div','word-navigation-find');
  const query = input(label(['在文档中查找','Find in document']),state.query,'search');
  const status = element('output');
  status.setAttribute('aria-live','polite');
  const summary = element('div','word-find-more');
  summary.dataset.wordFindOptions = '';
  summary.style.overflowWrap = 'anywhere';
  const actions = element('div','word-find-actions');
  const list = element('div','word-navigation-results');
  list.setAttribute('role','group');
  const rows = new Map<number,HTMLButtonElement>();
  const back = button(label(['上一处匹配','Previous match']),()=>move(-1),'chevron-up');
  const next = button(label(['下一处匹配','Next match']),()=>move(1),'chevron-down');
  const all = button(label(['全选','Select all']),()=>{ state.index = -1; refresh(true) });
  const more = button(label(['高级查找','Advanced find']),()=>advanced(false));
  const replace = button(label(['替换','Replace']),()=>advanced(true));
  actions.append(back,next,all,more,replace);
  panel.append(query,actions,summary,status,list);
  let hits: WordFindHit[] = [];
  function mark() {
    status.textContent = state.query ? (state.index < 0 ? '–' : state.index + 1) + ' / ' + hits.length : '';
    status.dataset.matches = String(hits.length);
    for (const [index,row] of rows) row.setAttribute('aria-selected',String(index === state.index));
  }
  function move(step: number) {
    if (!hits.length) return;
    const current = state.index < 0 && step < 0 ? 0 : state.index;
    select((current + step + hits.length) % hits.length);
  }
  function select(index: number) {
    state.index = index;
    source.select(itemAt(hits, index));
    if (!rows.has(index)) render();
    mark();
    rows.get(index)?.scrollIntoView({block:'nearest'});
  }
  function render() {
    list.replaceChildren();
    rows.clear();
    let title = '';
    const start = Math.max(0,Math.floor(state.index / 100) * 100);
    if (start) list.append(button(label(['上100项','Previous 100 results']),()=>select(start-1)));
    for (let i=start; i<Math.min(start+100,hits.length); i++) {
      const hit = itemAt(hits, i);
      const node = hit.first.source.nodes[0];
      const section = node?.hasAttribute('data-word-outline-level') || /^Heading/i.test(node?.dataset.style ?? '')
        ? label(['标题','Heading']) : node?.closest('[data-word-cell]') ? label(['表格','Table']) : hit.story;
      if (title !== section) list.append(element('strong','office-word-nav-caption',title = section));
      const row = button(hit.excerpt,()=>select(i),undefined,'word-find-hit');
      row.dataset.result = String(i+1);
      row.replaceChildren(element('small','',String(i+1)),element('span','',hit.excerpt));
      list.append(row);
      rows.set(i,row);
    }
    if (start+100<hits.length) list.append(button(label(['下100项','Next 100 results']),()=>select(start+100)));
    mark();
  }
  function refresh(selectAll = false) {
    query.value = state.query;
    const scope = state.scope === 'selection' ? label(['选定区域','Selection']) : state.scope === 'current'
      ? label(['当前区域','Current story']) : label(['正文','Main text']);
    const direction = state.direction === 'up' ? label(['向上','Up']) : state.direction === 'down' ? label(['向下','Down']) : label(['全部','All']);
    summary.textContent = [name, scope, direction, ...(state.options?.wildcard ? [label(['通配符','Wildcards'])] : [])].join(' · ');
    list.setAttribute('aria-label',summary.textContent);
    summary.hidden = !state.query && state.scope === 'main' && state.direction === 'all' && !state.options?.wildcard;
    source.clear();
    let error = '';
    try {
      hits = state.query ? source.search(state.query,state.scope === 'current',state.options ?? {matchCase:false,wholeWord:false}).matches : [];
    } catch (cause) {
      if (!(cause instanceof RangeError)) throw cause;
      hits = [];
      error = label(['通配符错误，位置 ','Invalid wildcard at ']) + cause.message;
    }
    if (!hits[state.index]) state.index = -1;
    back.disabled = next.disabled = all.disabled = !hits.length;
    render();
    if (error) status.textContent = error;
    if (selectAll) status.textContent = label(['已标出全部 ','Highlighted all ']) + hits.length;
    if (state.index >= 0) select(state.index);
  }
  query.addEventListener('input', event => {
    if (event instanceof InputEvent && event.isComposing) return;
    state.query = query.value;
    state.index = -1;
    refresh();
  });
  query.addEventListener('keydown',event=>{
    if (event.isComposing) return;
    if (event.key === 'Escape') { event.stopPropagation(); close() }
    // The search provider already orders results by the requested direction.
    if (event.key === 'Enter') { event.preventDefault(); move(event.shiftKey ? -1 : 1) }
  });
  return {panel, refresh};
}
