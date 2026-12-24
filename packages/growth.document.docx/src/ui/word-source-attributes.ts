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
import { readSource } from './word-review-results.js';
import { appendWordSchemaNotes, schemaIssueLabel } from '@mokrew/document/ui/word-schema-notes';
import type { WordSourceAttribute } from '@mokrew/contracts/word-conformance';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function mountWordSourceAttributes(app: Workbench, scope: Fields, view: HTMLElement, parent: AbortSignal): void {
  const label = (caption: Caption) => officeLabel(app, caption);
  const part = element('select');
  const term = input(label(['元素、属性、值或路径', 'Element, attribute, value or path']), '', 'search');
  const form = element('form', 'word-source-query');
  const search = textButton(label(['查找', 'Find']), () => form.requestSubmit(), 'search');
  const validate = textButton(label(['验证所选部件', 'Validate selected part']), () => void runValidation(), 'file-check');
  const partField = field(label(['XML 部件', 'XML part']), part);
  const queryField = field(label(['筛选', 'Filter']), term);
  const toolbar = element('div', 'word-source-toolbar');
  toolbar.append(partField, validate);
  form.append(queryField, search);
  const status = element('p', 'muted word-source-status');
  const schema = element('section', 'word-source-schema');
  schema.hidden = true;
  status.setAttribute('role', 'status');
  schema.setAttribute('aria-live', 'polite');
  const list = element('div', 'word-source-records');
  const page = element('footer', 'word-source-pager');
  const range = element('span', 'muted');
  const previous = button(label(['上页', 'Previous page']), () => void loadPage(Math.max(0, start - pageSize)), 'chevron-left');
  const next = button(label(['下页', 'Next page']), () => void loadPage(start + pageSize), 'chevron-right');
  page.append(previous, range, next);
  term.maxLength = 512;
  view.append(toolbar, form, status, schema, list, page);
  let start = 0, pageSize = 32;
  let pageRequest: AbortController | undefined;
  let validation: AbortController | undefined;
  let query = '';
  const request = (arguments_: Fields, signal: AbortSignal) => app.api(
    'document.preview', { ...scope, view: 'word-source-attributes', ...arguments_ }, signal).then(readSource);
  const displayError = (target: HTMLElement, error: unknown) => {
    target.textContent = error instanceof Error ? error.message : String(error);
  };

  function renderRow(row: WordSourceAttribute, partPath: string, version: string, signal: AbortSignal) {
    const card = element('article', 'word-source-attribute');
    card.dataset.wordSourceAttribute = row.authoredName;
    const header = element('div', 'word-source-attribute-heading');
    header.append(element('code', 'word-source-name', row.authoredName),
      element('span', 'muted word-source-position', row.origin === 'ast' ? label(['当前稿属性', 'Current AST attribute']) : label([
        '第 ' + row.line + ' 行 · 第 ' + row.column + ' 列', 'Line ' + row.line + ' · Column ' + row.column,
      ])));
    const raw = element('pre', 'word-inspection-field-source word-source-value',
      row.quote + row.preview + (row.preview.length < row.length ? '…' : row.quote));
    const details = element('details', 'word-source-detail');
    details.append(element('summary', '', label(['来源和限定名称', 'Source and qualified names'])));
    const identifiers = element('dl', 'pdf-certificate-details word-source-identifiers');
    const attributeInfo = (caption: Caption, value: string, className?: string) => {
      identifiers.append(element('dt', 'muted', label(caption)), element('dd', className ?? '', value));
    };
    attributeInfo(['所属部件', 'Part'], partPath, 'word-source-part');
    attributeInfo(['所属元素', 'Owning element'], row.element, 'word-source-owner');
    attributeInfo(['属性限定名', 'Attribute QName'], row.attribute, 'word-source-qname');
    attributeInfo(['同名元素次序', 'Sibling occurrence'], String(row.occurrence), 'word-source-occurrence');
    attributeInfo(['原生路径', 'Source path'], row.elementPath, 'word-source-path');
    details.append(identifiers);
    card.append(header, raw, details);
    if (row.preview.length >= row.length) return card;
    const fullValue = element('div', 'word-source-chunks');
    fullValue.hidden = true;
    const exact = element('pre', 'word-inspection-field-source');
    const section = element('span', 'muted');
    section.setAttribute('role', 'status');
    const offsets = [0];
    let index = 0, following: number | undefined;
    const multivalue = element('div', 'word-source-pager');
    const back = button(label(['上段值', 'Previous value segment']), () => void showValue(index - 1), 'chevron-left');
    const forward = button(label(['下段值', 'Next value segment']), () => void showValue(index + 1), 'chevron-right');
    const expand = textButton(label(['查看完整原文', 'View complete source value']), () => {
      if (fullValue.hidden) {
        fullValue.hidden = false;
        void showValue(0);
      } else fullValue.hidden = true;
      expand.setAttribute('aria-expanded', String(!fullValue.hidden));
    }, 'expand');
    expand.setAttribute('aria-expanded', 'false');
    multivalue.append(back, section, forward);
    fullValue.append(exact, multivalue);
    card.append(expand, fullValue);

    async function showValue(segment: number) {
      const offset = offsets[segment] ?? following;
      if (offset === undefined || segment < 0 || signal.aborted) return;
      back.disabled = forward.disabled = true;
      try {
        const reply = await request({ part: partPath, version, valuePosition: row.position, valueOffset: offset }, signal);
        if (signal.aborted || reply.content.kind !== 'value') return;
        const value = reply.content;
        index = segment;
        offsets[index] = offset;
        following = value.nextOffset;
        exact.textContent = value.text;
        section.textContent = (offset + 1) + '–' + (offset + value.text.length) + ' / ' + value.length;
        back.disabled = index === 0;
        forward.disabled = following === undefined;
      } catch (error) {
        if (!signal.aborted) displayError(section, error);
      }
    }
    return card;
  }

  async function loadPage(offset = 0) {
    const selected = part.value;
    pageRequest?.abort();
    pageRequest = new AbortController();
    const signal = AbortSignal.any([parent, pageRequest.signal]);
    previous.disabled = next.disabled = true;
    list.replaceChildren();
    range.textContent = '';
    status.textContent = label(['正在读取源属性…', 'Reading source attributes…']);
    try {
      const { content } = await request({ part: selected, offset, query }, signal);
      if (signal.aborted || content.kind !== 'attributes') return;
      start = content.offset;
      pageSize = content.pageSize;
      status.textContent = content.total
        ? label([content.total + ' 个属性', content.total + ' attributes']) + (content.working ? ' · ' + label(['未保存的当前文档', 'Current unsaved document']) : '')
        : label(['未找到匹配的源属性', 'No matching source attributes']);
      range.textContent = content.total ? (start + 1) + '–' + (start + content.rows.length) + ' / ' + content.total : '';
      previous.disabled = start === 0;
      next.disabled = start + content.rows.length >= content.total;
      list.append(...content.rows.map(row => renderRow(row, selected, content.version, signal)));
      view.parentElement?.scrollTo({ top: 0 });
    } catch (error) {
      if (!signal.aborted) displayError(status, error);
    }
  }

  async function runValidation() {
    validation?.abort();
    validation = new AbortController();
    const signal = AbortSignal.any([parent, validation.signal]);
    const selected = part.value;
    const message = element('p', 'muted', label(['正在验证所选部件…', 'Validating the selected part…']));
    schema.hidden = false;
    schema.replaceChildren(message);
    validate.disabled = true;
    try {
      const reply = await app.api('document.preview', { ...scope, view: 'word-schema-validation', part: selected }, signal);
      if (signal.aborted) return;
      const data = object(object(reply).content);
      const kind = data.family === 'strict' ? 'Strict' : 'Transitional';
      const count = numeric(data.issueCount);
      const issues = records(data.issues);
      message.textContent = selected + ' · ' + stringValue(data.edition) + ' · ' + kind + ' · ' + (numeric(data.invalidParts)
        ? label([count + ' 个模式问题', count + ' schema issues'])
        : numeric(data.checkedParts) ? label(['验证通过', 'Schema validation passed'])
          : label(['此部件的命名空间未纳入文档模式', 'The part namespace is outside the document schema']));
      appendWordSchemaNotes(schema, data, label);
      if (issues.length) {
        const notes = element('ul', 'word-schema-issues');
        for (const item of issues) {
          const issue = element('li');
          const at = [schemaIssueLabel(item, label), stringValue(item.xpath), stringValue(item.line)].filter(Boolean).join(' · ');
          if (at) issue.append(element('code', '', at));
          issue.append(element('span', '', stringValue(item.detail)));
          notes.append(issue);
        }
        schema.append(element('p', 'muted', label(['诊断位置对应模式预处理后的 XML。', 'Diagnostic positions are for the XML after schema preprocessing.'])), notes);
      }
    } catch (error) {
      if (!signal.aborted) displayError(message, error);
    } finally { if (!signal.aborted) validate.disabled = false }
  }

  form.addEventListener('submit', event => {
    event.preventDefault();
    query = term.value.trim();
    void loadPage();
  });
  part.addEventListener('change', () => {
    validation?.abort();
    schema.hidden = true;
    validate.disabled = false;
    void loadPage();
  });
  part.disabled = search.disabled = previous.disabled = next.disabled = validate.disabled = true;
  status.textContent = label(['正在读取 XML 部件…', 'Reading XML parts…']);
  void request({}, parent).then(({ content }) => {
    if (parent.aborted || content.kind !== 'parts') return;
    for (const item of content.parts) {
      const option = element('option', '', item.path);
      option.value = item.path;
      part.append(option);
    }
    part.value = content.mainPart;
    part.disabled = search.disabled = validate.disabled = !part.value;
    if (part.value) void loadPage();
  }).catch((error: unknown) => { if (!parent.aborted) displayError(status, error) });
}
