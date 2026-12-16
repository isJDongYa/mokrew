import { appendWordSchemaNotes, schemaIssueLabel } from './word-schema-notes.js';
import { button, element } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import type { Workbench } from './web.js';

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

  void app.api('document.preview', { ...scope, view }, signal).then(reply => {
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
      : ['模式验证通过', 'Schema validation passed'];
    const edition = format === 'docx' ? stringValue(result.edition) : '';
    status.textContent = (edition ? edition + ' · ' : '') + local(heading) + ' · ' + local(verdict);
    if (skipped) body.append(element('p', 'muted', local([
      skipped + ' 个部件的命名空间不在已加载的模式范围内。',
      skipped + ' parts have namespaces outside the loaded schemas.',
    ])));
    if (format === 'docx') appendWordSchemaNotes(body, result, local);
    if (!invalid) return;
    const issues = records(result.issues);
    const list = element('ul', 'word-schema-issues');
    for (const issue of issues) {
      const item = element('li');
      const position = numeric(issue.line) > 0 ? ':' + stringValue(issue.line) : '';
      const pointer = typeof issue.xpath === 'string' ? ' · ' + issue.xpath : '';
      const category = format === 'docx' ? schemaIssueLabel(issue, local) + ' · ' : '';
      item.append(element('code', '', category + stringValue(issue.part) + position + pointer), element('span', '', stringValue(issue.detail)));
      list.append(item);
    }
    body.append(list);
    const omitted = numeric(result.issueCount) - issues.length;
    if (omitted > 0) body.append(element('p', 'muted', local([omitted + ' 条诊断已省略。', omitted + ' more diagnostics.'])));
  }).catch(error => {
    if (!signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
  });
}
