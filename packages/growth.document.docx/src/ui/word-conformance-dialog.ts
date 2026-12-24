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
import { optionalField } from '@mokrew/contracts/field-values';
import { readPath } from './word-action-results.js';
import { readConversion } from './word-review-results.js';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { WordConformance, WordConversionIssue } from '@mokrew/contracts/word-conformance';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Source = { name: string; path?: string; revision: number };

const issueLabels: Record<WordConversionIssue['reason'], Caption> = {
  'legacy-markup': ['旧版兼容标记', 'Legacy compatibility markup'],
  'relationship': ['目标类别不支持的关系', 'Relationship unsupported in the target conformance'],
  'signature': ['数字签名', 'Digital signature'],
  'macro': ['启用宏的 Word 容器', 'Macro-enabled Word package'],
  'invalid-part': ['无法验证的部件', 'Part could not be validated'],
  'target-schema': ['目标类别的模式差异', 'Target schema difference'],
  'source-schema': ['源文档的模式错误', 'Source schema error'],
  'identity': ['文档类别标记', 'Document conformance declaration'],
};

const classNames = { strict: 'Strict', transitional: 'Transitional' } as const;

export function openWordConformanceDialog(app: Workbench, scope: Fields, source: Source, family: WordConformance,
  signal: AbortSignal, opened: (path: string) => Promise<void>): void {
  if (signal.aborted || document.querySelector('.word-conformance-dialog[open]')) return;
  const target = family === 'strict' ? 'transitional' : 'strict';
  const caption = (text: Caption) => officeLabel(app, text);
  const label = caption(['转换一致性类别', 'Convert conformance class']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog word-conformance-dialog');
  dialog.setAttribute('aria-label', label);
  const header = element('header');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', label), element('small', 'muted', source.name));
  header.append(heading, button(caption(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-signing-body');
  const direction = element('p', 'word-conformance-direction');
  direction.append(element('span', '', caption(['当前类别', 'Current class']) + ' · ' + classNames[family]),
    element('span', '', '→'), element('span', '', caption(['目标类别', 'Target class']) + ' · ' + classNames[target]));
  const status = element('p', 'muted', caption(['正在验证兼容功能…', 'Checking compatibility…']));
  status.setAttribute('role', 'status');
  body.append(direction, status);
  dialog.append(header, body);
  const controller = new AbortController();
  const active = AbortSignal.any([signal, controller.signal]);
  const dispose = () => { controller.abort(); dialog.remove(); };
  signal.addEventListener('abort', dispose, { once:true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', dispose); dispose(); }, { once:true });
  document.body.append(dialog);
  dialog.showModal();

  function saveCopy(): void {
    const title = caption(['保存转换副本', 'Save converted copy']);
    let saved: { path: string } | undefined;
    openPathPicker(app, {
      kind: 'save', ...optionalField('path', source.path), name: source.name.replace(/(\.[^.]+)$/u, '-' + target + '$1'),
      title, accept:title, ...optionalField('workspace', typeof scope.workspace === 'string' ? scope.workspace : undefined),
      async confirm([path]) {
        saved = await app.api('document.save', {
          ...scope, path, copy:'word-conformance', conformance:target, revision:source.revision,
        }, active).then(readPath);
      },
      async accepted() {
        if (!saved) return;
        dialog.close();
        await opened(saved.path);
      },
    });
  }

  void app.api('document.preview', { ...scope, view:'word-conformance-conversion', target }, active).then(readConversion)
    .then(({ content }) => {
      if (active.aborted) return;
      status.textContent = content.ready ? caption(['已通过目标 XML 模式验证。', 'The target XML schema validated.'])
        : caption(['请先处理下列兼容功能。', 'Resolve the listed compatibility issues first.']);
      if (content.issues.length) {
        const issues = element('ul', 'word-conformance-report word-conformance-issues');
        for (const issue of content.issues) {
          const row = element('li');
          row.dataset.wordConversionIssue = issue.reason;
          row.append(element('strong', '', caption(issueLabels[issue.reason])),
            element('small', 'muted', issue.part + (issue.line ? ' · ' + caption(['行', 'Line']) + ' ' + issue.line : '')),
            element('span', '', issue.detail));
          issues.append(row);
        }
        body.append(issues);
        if (content.issueCount > content.issues.length)
          body.append(element('p', 'muted', String(content.issueCount) + ' ' + caption(['处问题', 'issues'])));
      }
      if (content.changes.length) {
        const changeLabel = element('strong', '', caption(['受影响的部件', 'Affected parts']));
        const changes = element('ul', 'word-conformance-report');
        for (const item of content.changes) {
          const row = element('li');
          row.dataset.wordConversionPart = item.part;
          row.append(element('strong', '', item.part), element('small', 'muted', [
            item.namespaces && caption(['类命名空间', 'Class namespace']) + ' · ' + item.namespaces,
            item.relationships && caption(['关系类型', 'Relationship type']) + ' · ' + item.relationships,
            item.onOff && caption(['布尔词法值', 'Boolean lexical value']) + ' · ' + item.onOff,
          ].filter(Boolean).join(' · ')));
          changes.append(row);
        }
        body.append(changeLabel, changes);
      }
      if (content.ready) {
        const actions = element('div', 'pdf-signing-actions');
        actions.append(textButton(caption(['保存转换副本', 'Save converted copy']), saveCopy, 'files'));
        body.append(actions);
      }
    }).catch((error: unknown) => {
      if (!active.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    });
}
