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
import { readSource } from './workbook-package-results.js';
import type { WorkbookSourceRow } from '@mokrew/contracts/spreadsheet-package';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { openOfficeSchemaValidation } from '@mokrew/document/ui/word-schema-dialog';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openWorkbookSourceCompatibility(app: Workbench, scope: Fields, name: string, signal: AbortSignal): void {
  if (signal.aborted || document.querySelector('.workbook-compatibility-dialog[open]')) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['源 XML 和兼容性', 'Source XML and compatibility']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog workbook-package-dialog workbook-compatibility-dialog');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', title), element('small', 'muted', name));
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('section', 'pdf-signing-body');
  const parts = element('select');
  const mode = element('select');
  mode.add(new Option(local(['兼容性记录', 'Compatibility records']), 'compatibility'));
  mode.add(new Option(local(['源元素和单元格', 'Source elements and cells']), 'nodes'));
  mode.add(new Option(local(['源属性', 'Source attributes']), 'attributes'));
  const controls = element('div', 'workbook-source-controls');
  controls.append(field(local(['XML 部件', 'XML part']), parts), field(local(['记录', 'Records']), mode));
  const schema = textButton(local(['验证所选部件', 'Validate selected part']), () => {
    if (parts.value) openOfficeSchemaValidation(app, { ...scope, part: parts.value }, name, closed.signal, 'xlsx');
  }, 'file-check');
  controls.append(schema);
  const form = element('form', 'workbook-package-filter');
  const filter = input(local(['筛选元素、属性或格地址', 'Filter elements, attributes or cell addresses']), '', 'search');
  filter.maxLength = 192;
  form.append(filter, textButton(local(['查找', 'Find']), () => form.requestSubmit(), 'search'));
  const status = element('p', 'muted workbook-compatibility-status');
  status.setAttribute('role', 'status');
  const issue = element('p', 'workbook-package-diagnostic workbook-compatibility-issue');
  const rows = element('div', 'workbook-compatibility-records');
  const pager = element('footer', 'word-source-pager');
  const range = element('span', 'muted');
  const prev = button(local(['上页', 'Previous page']), () => void load(Math.max(0, offset - pageSize)), 'chevron-left');
  const next = button(local(['下页', 'Next page']), () => void load(offset + pageSize), 'chevron-right');
  pager.append(prev, range, next);
  body.append(controls, form, status, issue, rows, pager);
  dialog.append(header, body);
  document.body.append(dialog);
  dialog.showModal();
  const closed = new AbortController();
  const remove = () => { closed.abort(); dialog.remove() };
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, { once: true });
  let request: AbortController | undefined;
  let offset = 0, pageSize = 32;
  form.addEventListener('submit', event => { event.preventDefault(); void load() });
  parts.addEventListener('change', () => void load());
  mode.addEventListener('change', () => void load());
  void load();

  async function load(start = 0) {
    request?.abort();
    request = new AbortController();
    const active = AbortSignal.any([signal, closed.signal, request.signal]);
    const part = parts.value || undefined;
    prev.disabled = next.disabled = true;
    range.textContent = issue.textContent = '';
    rows.replaceChildren();
    status.textContent = local(['正在读取 XML 源位置…', 'Reading XML source positions…']);
    try {
      const { content } = await app.api('document.preview', {
        ...scope, view: 'workbook-compatibility', part, mode: mode.value, query: filter.value, offset: start,
      }, active).then(readSource);
      if (active.aborted) return;
      if (!parts.options.length) parts.append(...content.parts.map(path => new Option(path, path)));
      parts.value = content.part;
      offset = content.offset;
      pageSize = content.pageSize;
      status.textContent = local([content.total + ' 条记录 · 源部件区间 0–' + content.partLength,
        content.total + ' records · source part span 0–' + content.partLength]);
      issue.textContent = content.diagnostic ?? '';
      range.textContent = content.total ? `${offset + 1}–${offset + content.rows.length} / ${content.total}` : '';
      prev.disabled = !offset;
      next.disabled = offset + content.rows.length >= content.total;
      rows.append(...content.rows.map(row => render(row, content.part, content.revision, active)));
    } catch (error) {
      if (!active.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    }
  }

  function render(row: WorkbookSourceRow, part: string, revision: string | undefined, active: AbortSignal) {
    const captions: Record<WorkbookSourceRow['category'], Caption> = {
      node: ['源元素', 'Source element'], attribute: ['源属性', 'Source attribute'], alternate: ['备选内容', 'Alternate content'], scope: ['兼容性声明', 'Compatibility declaration'],
      unknown: ['未声明可忽略的命名空间', 'Namespace not declared ignorable'], removed: ['兼容性视图忽略的属性', 'Attribute ignored by compatibility view'],
    };
    const card = element('article', 'workbook-package-record');
    card.dataset.compatibilityCategory = row.category;
    if (row.cell) card.dataset.sourceCell = row.cell;
    const label = element('code', 'workbook-package-key', (row.cell ? row.cell + ' · ' : '') + row.name);
    card.append(label, element('span', 'muted workbook-source-category', local(captions[row.category])));
    const data = element('dl', 'pdf-certificate-details workbook-package-fields');
    const put = (key: Caption, value: string, className?: string) => data.append(element('dt', 'muted', local(key)), element('dd', className ?? '', value));
    put(['限定名称', 'Expanded name'], row.qualifiedName);
    if (row.element) {
      if (row.element.parent) put(['上一级元素','Parent element'],row.element.parent,'workbook-source-element-parent');
      put(['元素路径','Element path'],row.element.path,'workbook-source-element-path');
      put(['同名次序','Sibling occurrence'],String(row.element.occurrence),'workbook-source-element-occurrence');
    }
    if (row.attribute) {
      put(['所属元素', 'Owning element'], row.attribute.owner, 'workbook-source-attribute-owner');
      put(['元素路径', 'Element path'], row.attribute.path, 'workbook-source-attribute-path');
      put(['同名次序', 'Sibling occurrence'], String(row.attribute.occurrence), 'workbook-source-attribute-occurrence');
      put(['原始引号', 'Authored quote'], row.attribute.quote, 'workbook-source-attribute-quote');
    }
    put(['源位置', 'Source location'], local([`第 ${row.source.line} 行 · 第 ${row.source.column} 列`,
      `Line ${row.source.line} · Column ${row.source.column}`]), 'workbook-compatibility-location');
    put(['区间', 'Span'], row.source.start + '–' + row.source.end, 'workbook-compatibility-span');
    put(['源 AST 身份', 'Source AST identity'], row.source.id, 'workbook-compatibility-identity');
    if (row.directive) put(['源指令', 'Authored directive'], row.directive);
    for (const binding of row.bindings ?? []) put(['命名空间绑定', 'Namespace binding'], binding.prefix + ' → ' + binding.namespace);
    for (const [index, choice] of (row.choices ?? []).entries()) {
      const requires = choice.requires.map(({ prefix, namespace }) => prefix + ' → ' + (namespace ?? '')).join(' · ');
      const state = row.selected === index ? local(['已选', 'Selected']) : choice.supported ? local(['兼容', 'Supported']) : local(['不兼容', 'Unsupported']);
      put([`Choice ${index + 1}`, `Choice ${index + 1}`], requires + ' · ' + state);
    }
    if (row.selected === 'fallback') put(['选定分支', 'Selected branch'], 'Fallback');
    card.append(data);
    if (row.value !== undefined) {
      const raw = element('pre', 'word-inspection-field-source workbook-compatibility-raw', row.value);
      card.append(raw);
      const length = row.attribute?.length ?? row.element?.length ?? 0;
      if (revision && row.value.length < length) {
        let nextOffset = 0;
        const more = textButton(local(['加载更多原值', 'Load more of the authored value']), () => void readValue(), 'chevron-down');
        const errorStatus = element('span', 'muted');
        errorStatus.setAttribute('role', 'status');
        card.append(more, errorStatus);

        async function readValue() {
          more.disabled = true;
          errorStatus.textContent = '';
          try {
            const { content } = await app.api('document.preview', {
              ...scope, view: 'workbook-compatibility', part, revision, offset: nextOffset,
              ...(row.attribute ? { mode:'attributes',attributePosition:row.source.start }
                : {mode:'nodes',elementPosition:row.source.start}),
            }, active).then(readSource);
            if (active.aborted || !content.valueChunk) return;
            const { value, length } = content.valueChunk;
            if (nextOffset === 0) raw.textContent = '';
            raw.append(value);
            nextOffset += value.length;
            if (nextOffset >= length) more.remove();
          } catch (error) {
            if (!active.aborted) errorStatus.textContent = error instanceof Error ? error.message : String(error);
          } finally { more.disabled = false }
        }
      }
    }
    return card;
  }
}
