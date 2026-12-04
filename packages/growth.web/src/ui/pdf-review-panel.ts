import { button, element, field } from './dom.js';
import { numeric, object, officeLabel, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export function pdfReviewAnnotations(index: Fields[], author = ''): Fields[] {
  return index.filter(item => item.screenVisible!==false && !(numeric(item.flags) & (2 | 32))
    && !item.stateModel && (!author || stringValue(item.title) === author));
}

export function mountPdfReview(app: Workbench, target: HTMLElement, index: Fields[], selected: string, author: string,
  filter: (author: string) => void, show: (annotation: Fields) => void, download: (id: string, name: string) => Promise<void>,
  expanded: Set<string>, refresh: () => void) {
  const panel = element('div', 'pdf-review-list');
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const authors = [...new Set(pdfReviewAnnotations(index).map(item => stringValue(item.title)).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  const select = element('select');
  select.setAttribute('aria-label', local('筛选作者', 'Filter by author'));
  select.append(new Option(local('全部作者', 'All authors'), ''), ...authors.map(name => new Option(name, name)));
  select.value = author;
  select.addEventListener('change', () => { select.blur(); filter(select.value) });
  panel.append(field(local('作者', 'Author'), select));
  const states = new Map<string, string>();
  for (const item of index) if (item.stateModel === 'Review' && typeof item.inReplyToRef === 'string') {
    states.set(item.inReplyToRef, stringValue(item.state));
  }
  const list = element('div', 'pdf-review-items');
  const visible = pdfReviewAnnotations(index, author);
  const byRef = new Set(visible.map(item => stringValue(item.ref)).filter(Boolean));
  const replies = new Map<string, Fields[]>();
  for (const item of visible) {
    const parent = stringValue(item.inReplyToRef);
    if (!parent || !byRef.has(parent)) continue;
    const thread = replies.get(parent) ?? [];
    thread.push(item);
    replies.set(parent, thread);
  }
  const rendered = new Set<string>();
  function render(item: Fields, depth: number) {
    const id = stringValue(item.id);
    if (rendered.has(id)) return;
    rendered.add(id);
    const entry = element('div', 'pdf-review-entry');
    entry.style.paddingInlineStart = Math.min(depth, 5) * 10 + 'px';
    const thread = replies.get(stringValue(item.ref)) ?? [];
    if (thread.length) {
      const open = expanded.has(id);
      const toggle = button(local(open ? '收起回复' : '展开回复', open ? 'Collapse replies' : 'Expand replies'),
        event => {
          (event.currentTarget as HTMLElement).blur();
          if (open) expanded.delete(id);
          else expanded.add(id);
          refresh();
        }, open ? 'chevron-down' : 'chevron-right', 'pdf-review-thread');
      toggle.dataset.pdfReviewThread = id;
      toggle.setAttribute('aria-expanded', String(open));
      entry.append(toggle);
    }
    const contents = stringValue(item.contents);
    const heading = contents || stringValue(item.subtype);
    const row = button(heading, event => { (event.currentTarget as HTMLElement).blur(); show(item) }, undefined, 'pdf-review-row');
    row.dataset.pdfReviewAnnotation = id;
    if (id === selected) row.setAttribute('aria-current', 'true');
    const sender = stringValue(item.title);
    const page = local('第 ', 'Page ') + numeric(item.pageNumber) + (app.language.startsWith('zh') ? ' 页' : '');
    const state = states.get(stringValue(item.ref));
    const details = element('span', 'muted',
      [sender, page, state === 'Completed' ? local('已解决', 'Resolved') : ''].filter(Boolean).join(' · '));
    const language = stringValue(item.language);
    if (contents && language) {
      row.lang = language;
      details.lang = app.language;
    }
    row.replaceChildren(element('span', 'pdf-review-description', heading), details);
    if (item.inReplyToRef) row.dataset.reply = '';
    entry.append(row);
    list.append(entry);
    if (expanded.has(id)) for (const child of thread) render(child, depth + 1);
  }
  for (const item of visible) if (!byRef.has(stringValue(item.inReplyToRef))) render(item, 0);
  if (!list.childElementCount) for (const item of visible) render(item, 0);
  if (!list.childElementCount) list.append(element('div', 'muted', local('没有符合条件的批注', 'No matching annotations')));
  panel.append(list);
  const current = index.find(item => item.id === selected);
  const scale=object(current?.measurementScale);
  const measurement=object(current?.measurement);
  const ratio=stringValue(scale.ratio);
  const amount=stringValue(measurement.formatted) || (typeof measurement.value==='number'
    ? [Number(measurement.value.toPrecision(8)),stringValue(measurement.unit)].join(' ') : '');
  if (ratio) panel.append(element('p','muted',local('比例','Scale')+' · '+ratio));
  if (amount) panel.append(element('p','muted',local('测量值','Measurement')+' · '+amount));
  const attachment = object(current?.fileAttachment);
  if (typeof attachment.resourceId === 'string' && typeof attachment.filename === 'string') {
    const asset = attachment.resourceId;
    const name = attachment.filename.split(/[\\/]/u).at(-1) || attachment.filename;
    panel.append(button(local('下载 ', 'Download ') + name, () => app.act(() => download(asset, name)), 'download', 'pdf-review-download'));
  }
  target.append(panel);
}
