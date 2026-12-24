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
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { WordEditingContext } from './word-editing.js';
import type { WordMergeActions } from './word-mail-merge.js';

export function wordMergeActions(context: WordEditingContext,
    readOfficeFile: (path: string, extensions: readonly string[]) => Promise<OfficeFile>,
    print: WordMergeActions['print']): WordMergeActions {
  const { app, documentRoot, lifetime, scope } = context;
  const worksheet = async (request: Fields) =>
    (await context.read({ ...request, view: 'word-merge-workbook' }, lifetime)).content;
  return {
    shadeFields: visible => documentRoot.toggleAttribute('data-word-merge-shading', visible),
    rememberSelection() {
      const range = context.currentWordRange();
      const revision = context.document?.revision;
      if (!range) return;
      return () => requestAnimationFrame(() => {
        if (!lifetime.aborted && context.document?.revision === revision && context.wordEditable()) context.place(range, true);
      });
    },
    snapshot: () => context.model,
    revision: () => context.document?.revision,
    reload: () => context.reload(),
    pickSource(revision, accept) {
      let source: Fields;
      openPathPicker(app, {
        kind: 'file', ...optionalField('workspace', scope.workspace), extensions: ['csv','tsv','xlsx'],
        title: officeLabel(app, ['选择 CSV、TSV 或 XLSX 收件人文件', 'Select a CSV, TSV or XLSX recipient file']),
        accept: app.tr('confirm'),
        confirm: async ([path]) => {
          lifetime.throwIfAborted();
          if (/\.xlsx$/iu.test(path)) {
            source = { workbook: path, ...await worksheet({ workbook: path, revision }) };
          } else {
            const data = await readOfficeFile(path, ['csv','tsv']);
            source = { sourceName: data.name, dataBase64: data.base64 };
          }
        },
        accepted: () => { if (!lifetime.aborted) return accept(source); return undefined; },
      });
    },
    worksheet,
    separate(details) {
      const signal = context.paintSignal;
      if (!signal || signal.aborted) return;
      openPathPicker(app, {
        kind: 'directory', ...optionalField('workspace', scope.workspace),
        title: officeLabel(app, ['合并到不同新文档', 'Merge to separate files']),
        accept: officeLabel(app, ['合并', 'Merge']),
        ...optionalField('initialDirectory', context.document?.path?.replace(/[\\/][^\\/]+$/u, '')),
        confirm: async ([path]) => {
          await context.commitInline();
          signal.throwIfAborted();
          await app.api('document.save', { ...scope, ...details, copy:'word-recipients', path }, signal);
        },
      });
    },
    export: async request => {
      await context.commitInline();
      return (await context.read({ ...request, view:'word-mail-merge-export' }, lifetime)).content;
    },
    print,
  };
}
