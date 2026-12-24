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
import { finite, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readTiming = reader(shape<{content: TimingPage}>({
  content: shape({
    partPath: text, total: finite, offset: finite, pageSize: finite,
    rows: list(shape({
      kind: text, name: shape({qualifiedName: text}), parentType: optional(text), path: text,
      text: optional(text), attributes: list(shape({name: shape({qualifiedName: text}), value: text})),
    })),
  }),
}), 'document.preview');

type TimingRecord = {
  kind: string; name: { qualifiedName: string }; parentType?: string; path: string; text?: string;
  attributes: { name: { qualifiedName: string }; value: string }[];
};
type TimingPage = { partPath: string; total: number; offset: number; pageSize: number; rows: TimingRecord[] };

export function openSlideTimingInspection(app: Workbench, scope: Fields, slideId: string, parent: AbortSignal): void {
  if (parent.aborted || document.querySelector('.presentation-timing-dialog[open]')) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['幻灯片时间轴', 'Slide timeline']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog workbook-package-dialog presentation-timing-dialog');
  dialog.setAttribute('aria-label', title);
  const heading = element('div', 'pdf-signatures-heading');
  const part = element('small', 'muted');
  heading.append(element('strong', '', title), part);
  const header = element('header');
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('section', 'pdf-signing-body');
  const filter = element('form', 'workbook-package-filter');
  const query = input(local(['查找节点或类型', 'Find a node or type']), '', 'search');
  query.maxLength = 512;
  filter.append(query, textButton(local(['查找', 'Find']), () => filter.requestSubmit(), 'search'));
  const status = element('p', 'muted workbook-package-status');
  status.setAttribute('role', 'status');
  const records = element('div', 'workbook-package-records');
  const paging = element('footer', 'word-source-pager');
  const range = element('span', 'muted');
  let start = 0;
  let pageSize = 50;
  let pending: AbortController | undefined;
  const previous = button(local(['上页', 'Previous page']), () => void load(start - pageSize), 'chevron-left');
  const next = button(local(['下页', 'Next page']), () => void load(start + pageSize), 'chevron-right');
  paging.append(previous, range, next);
  filter.addEventListener('submit', event => { event.preventDefault(); void load(0) });
  const remove = () => {
    pending?.abort();
    parent.removeEventListener('abort', remove);
    dialog.remove();
  };
  parent.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', remove, { once: true });
  body.append(filter, status, records, paging);
  dialog.append(header, body);
  document.body.append(dialog);
  dialog.showModal();
  void load(0);

  async function load(offset: number): Promise<void> {
    pending?.abort();
    pending = new AbortController();
    const { signal } = pending;
    status.textContent = local(['读取时间轴…', 'Reading timeline…']);
    previous.disabled = next.disabled = true;
    try {
      const { content } = readTiming(await app.api('document.preview', {
        ...scope, view: 'presentation-timing-structure', slideId, query: query.value, offset,
      }, signal));
      if (signal.aborted) return;
      start = content.offset;
      pageSize = content.pageSize;
      part.textContent = content.partPath;
      status.textContent = content.total ? '' : local(['没有匹配的节点', 'No matching nodes']);
      range.textContent = content.total ? (start + 1) + '–' + (start + content.rows.length) + ' / ' + content.total : '';
      previous.disabled = start === 0;
      next.disabled = start + content.rows.length >= content.total;
      records.replaceChildren(...content.rows.map(display));
      body.scrollTo({ top: 0 });
    } catch (error) {
      if (!signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    }
  }

  function display(row: TimingRecord): HTMLElement {
    const item = element('article', 'workbook-package-record');
    item.dataset.pptxTimingType = row.kind;
    item.append(element('strong', 'workbook-package-key', row.name.qualifiedName));
    const detail = element('dl', 'pdf-certificate-details workbook-package-fields');
    const properties = [
      [local(['原生类型', 'Native type']), row.kind === 'extension' ? local(['扩展标记', 'Extension markup']) : row.kind],
      [local(['结构位置', 'Location']), row.path],
      ...row.attributes.map(attribute => [attribute.name.qualifiedName, attribute.value]),
      ...(row.text ? [[local(['值', 'Value']), row.text]] : []),
    ];
    for (const [key, value] of properties) detail.append(element('dt', '', key), element('dd', '', value));
    item.append(detail);
    return item;
  }
}
