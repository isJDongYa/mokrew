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
import { appendWordSchemaNotes, schemaIssueLabel } from './word-schema-notes.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openOfficeSchemaValidation(app: Workbench, scope: Record<string, unknown>, name: string, parent: AbortSignal,
  format: 'docx' | 'xlsx' | 'pptx' = 'docx'): void {
  if (parent.aborted || document.querySelector('.word-schema-dialog[open]')) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const label = local(['验证 XML 模式', 'Validate XML schema']);
  const view = { docx: 'word-schema-validation', xlsx: 'workbook-schema-validation', pptx: 'presentation-schema-validation' }[format];
  const suffix = { docx: '', xlsx: ' workbook-schema-dialog', pptx: ' presentation-schema-dialog' }[format];
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog word-schema-dialog' + suffix);
  dialog.setAttribute('aria-label', label);
  const header = element('header');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', label), element('small', 'muted', name));
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-signing-body');
  const status = element('p', 'muted', local(['正在验证文档 XML…', 'Validating document XML…']));
  status.setAttribute('role', 'status');
  body.append(status);
  dialog.append(header, body);

  const controller = new AbortController();
  const signal = AbortSignal.any([parent, controller.signal]);
  const remove = () => { controller.abort(); dialog.remove(); };
  parent.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { parent.removeEventListener('abort', remove); remove(); }, { once: true });
  document.body.append(dialog);
  dialog.showModal();

  const target = format === 'pptx' ? { purpose: 'delivery', ...scope, view } : { ...scope, view };
  void app.api('document.preview', target, signal).then(reply => {
    if (signal.aborted) return;
    const result = object(object(reply).content);
    const family = result.family === 'strict' ? 'Strict' : 'Transitional';
    const checked = numeric(result.checkedParts);
    const invalid = numeric(result.invalidParts);
    const skipped = numeric(result.skippedParts);
    const heading: Caption = [family + ' · 已检查 ' + checked + ' 个 XML 部件',
      family + ' · ' + checked + ' XML parts checked'];
    const verdict: Caption = invalid
      ? [invalid + ' 个部件有错误', invalid + ' parts have errors']
      : result.verdict === 'no-matching-xml-schema'
        ? ['没有匹配的 XML 模式', 'No matching XML schema']
        : result.verdict === 'graphic-payloads-skipped'
          ? ['部分图形内容未验证', 'Some graphic payloads were not validated']
          : ['模式验证通过', 'Schema validation passed'];
    const edition = format === 'docx' ? stringValue(result.edition) : '';
    status.textContent = (edition ? edition + ' · ' : '') + local(heading) + ' · ' + local(verdict);
    const delivery = format === 'pptx' ? object(result.delivery) : {};
    const diagnostics = records(delivery.diagnostics);
    if (delivery.summary) {
      const summary = object(delivery.summary), origins = object(summary.origins);
      const edition = summary.edition === 'iso-2026' ? 'ISO 2026' : 'ECMA 2016';
      const digest = stringValue(summary.sha256);
      const version = element('p', 'muted', local([
        '输出版本 ' + numeric(summary.revision) + ' · ' + edition + ' · SHA-256 ' + digest.slice(0, 12),
        'Output revision ' + numeric(summary.revision) + ' · ' + edition + ' · SHA-256 ' + digest.slice(0, 12),
      ]));
      version.title = digest;
      body.append(version);
      if (invalid) body.append(element('p', '', local([
        '原文件已有 ' + numeric(origins.inherited) + ' 条，新增 ' + numeric(origins.introduced) + ' 条，来源待核 ' + numeric(origins.unclassified) + ' 条。',
        'Inherited ' + numeric(origins.inherited) + ', introduced ' + numeric(origins.introduced) + ', unclassified ' + numeric(origins.unclassified) + '.',
      ])));
    }
    if (skipped) body.append(element('p', 'muted', local([
      skipped + ' 个部件的命名空间不在已加载的模式范围内。',
      skipped + ' parts have namespaces outside the loaded schemas.',
    ])));
    if (format === 'docx') appendWordSchemaNotes(body, result, local);
    if (!invalid) return;
    const issues = records(result.issues);
    const list = element('ul', 'word-schema-issues');
    for (const [index, issue] of issues.entries()) {
      const item = element('li');
      const diagnostic = diagnostics[index];
      if (diagnostic) {
        const source = diagnostic.origin === 'inherited' ? local(['原文件已有', 'Inherited'])
          : diagnostic.origin === 'introduced' ? local(['编辑后新增', 'Introduced']) : local(['来源待核', 'Unclassified']);
        const page = diagnostic.page ? local(['第 ' + diagnostic.page + ' 页', 'Slide ' + diagnostic.page]) : '';
        const changes = records(object(diagnostic.operations).items).map(op => '#' + numeric(op.revision) + ' ' + stringValue(op.kind));
        const actions = changes.length > 1 ? [local(['相关操作', 'Related edits']), ...changes] : changes;
        item.append(element('strong', '', [source, page, ...actions].filter(Boolean).join(' · ')));
      }
      const position = numeric(issue.line) > 0 ? ':' + stringValue(issue.line) : '';
      const pointer = typeof issue.xpath === 'string' ? ' · ' + issue.xpath : '';
      const category = format === 'docx' ? schemaIssueLabel(issue, local) + ' · ' : '';
      item.append(element('code', '', category + stringValue(issue.part) + position + pointer), element('span', '', stringValue(issue.detail)));
      list.append(item);
    }
    body.append(list);
    const omitted = numeric(result.issueCount) - issues.length;
    if (omitted > 0) body.append(element('p', 'muted', local([omitted + ' 条诊断已省略。', omitted + ' more diagnostics.'])));
  }).catch((error: unknown) => {
    if (!signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
  });
}
