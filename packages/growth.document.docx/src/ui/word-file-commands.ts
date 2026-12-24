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
import { openOfficeCustomProperties } from '@mokrew/document/ui/office-property-dialog';
import { openOfficeSchemaValidation } from '@mokrew/document/ui/word-schema-dialog';
import { saveOfficeVersionCopy } from '@mokrew/document/ui/office-file-versions';
import { object as obj, records as list } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openWordFileMenu, type WordFileAction } from './word-file-menu.js';
import { openWordDocumentInspection } from './word-document-inspection.js';
import { openWordConformanceDialog } from './word-conformance-dialog.js';
import { wordRecentDocuments } from './word-open-document.js';
import { wordSignatureStatus } from './word-inspector.js';
import type { createWordFileSession } from './word-file-session.js';
import type { createWordWorkspace } from './word-workspace.js';
import type { createWordPrinter } from './word-printer.js';
import type { wordTemplateMenu } from './word-template-menu.js';
import type { wordPreferences } from './word-preferences.js';
import type { WordEditorHost } from './word-editor.js';

interface Commands {
  workspace: ReturnType<typeof createWordWorkspace>;
  print: ReturnType<typeof createWordPrinter>;
  preferences: ReturnType<typeof wordPreferences>;
  templates: ReturnType<typeof wordTemplateMenu>;
  editable(): boolean;
  finalized(): boolean;
  canMarkFinal(): boolean;
  finalPrompt(mark: boolean): void;
  reviewCaption(kind: string, author: string): string;
}
type Host = Pick<WordEditorHost, 'app' | 'scope' | 'tab' | 'view' | 'ribbon' | 'document' | 'paintSignal' | 'snapshot' |
  'pending' | 'commitInput' | 'applyCommand'>;

export function wordFileCommands(shell: Host, files: ReturnType<typeof createWordFileSession>, ops: Commands) {
  const { app, scope, tab, view: { tools }, ribbon, commitInput, applyCommand } = shell;
  const local = (label: Caption) => officeLabel(app, label);
  function sections() {
    const wordSeal = list(obj(shell.snapshot.wordPackage).signatures);
    const documents: WordFileAction[] = [
      ...(wordSeal.length ? [{
        label: local(['原始签名', 'Original signature']) + ' · ' + wordSeal.map(signature => wordSignatureStatus(signature, local)).join(' · '),
        icon: 'shield-check', disabled: true, disabledReason: local(['原始签名仅供查看', 'The original signature is read-only']), run: () => undefined,
      }] : []),
      {
        fileCommand: 'new' as const, label:local(['新建…','New…']),icon:'file-plus',run:files.newWordDraft,children:[
          ops.templates.choice(),...ops.templates.defaults(),
          ...(app.localRuntime?[{label:local(['从图片取字新建','New from picture text']),icon:'scan-line',run:()=>ops.workspace.wordView.wordImageText?.('document')}]:[]),
        ],
      },{
        fileCommand: 'open' as const, label:local(['打开','Open']), icon:'folder-open', run:files.chooseLocalWordDocument,
      },
    ];
    const actions: WordFileAction[] = [
      ...(window.mokrew?.wordPrintPdf ? [{fileCommand: 'pdf' as const, label:local(['导出 PDF','Export PDF']),
        icon:'file-down',run:()=>app.act(()=>ops.print(undefined, 'pdf'))},
        {fileCommand: 'image' as const, label:local(['导出页面图片','Export page images']),icon:'image',run:()=>app.act(()=>ops.print(undefined, 'images'))}]:[]),
      {
        fileCommand: 'protect' as const, label: local(['文档加密', 'Document encryption']), icon: 'lock', run: files.wordDetails('protection'),
        protectedCopy: {label:local(['保护 Word 副本','Protect a Word copy']),icon:'lock',run:files.encryptCopy},
        children: [
          {label:local(['文档加密','Document encryption']),icon:'shield',run:files.wordDetails('protection')},
          {label:local(['密码加密','Encrypt with password']),icon:'lock',run:files.encryptCopy},
          {label:local(['属性…','Properties…']),icon:'info',run:files.wordDetails('properties')},
        ],
      }, {
        label: local(['验证 XML 模式', 'Validate XML schema']), icon: 'file-check', run: () => app.act(async () => {
          await commitInput(true);
          await shell.pending;
          const { document, paintSignal: signal } = shell;
          if (document && signal) openOfficeSchemaValidation(app, scope, document.name, signal);
        }),
      }, {
        label: local(['转换一致性类别', 'Convert conformance class']), icon: 'git-compare', run: () => app.act(async () => {
          await commitInput(true);
          await shell.pending;
          const { document, paintSignal: signal } = shell;
          const family = obj(shell.snapshot.wordPackage).schemaFamily;
          if (document && signal && (family === 'strict' || family === 'transitional'))
            openWordConformanceDialog(app, scope, document, family, signal, files.openWordVersionCopy);
        }),
      }, {
        fileCommand: 'final' as const, label: local(ops.finalized()?['继续编辑','Edit anyway']:['文档定稿','Finalize document']),
        icon:'file-check',disabled:!ops.canMarkFinal(),run:()=>ops.finalPrompt(!ops.finalized()),
      }, {
        fileCommand: 'history' as const, label: local(['备份与恢复', 'Backup and recovery']), icon: 'history', run: files.wordVersions('history'),
        children: [
          {label:local(['本地备份','Local backup']),icon:'folder-open',run:files.wordVersions('backup')},
          {label:local(['备份管理','Manage backups']),icon:'files',run:files.wordVersions('manage')},
          {label:local(['本地历史版本','Local version history']),icon:'history',run:files.wordVersions('history')},
        ],
      }, {
        fileCommand:'compress' as const,label:local(['文件压缩','Compress file']),icon:'minimize-2',run:()=>ops.workspace.wordView.compressWordCopy?.(),
      }, {
        fileCommand: 'reviewCopy' as const, label: local(['保存审阅副本', 'Save reviewed copy']), icon: 'files', run: () => app.act(async () => {
          await commitInput(true);
          await shell.pending;
          const { document, paintSignal: signal } = shell;
          if (document && signal) saveOfficeVersionCopy(app, scope, document, 'word-reviewed', signal, files.openWordVersionCopy);
        }),
      }, {
        fileCommand: 'inspect' as const, label: local(['检查文档', 'Inspect document']), icon: 'clipboard-check', run: () => app.act(async () => {
          await commitInput(true);
          await shell.pending;
          const { document, paintSignal: signal } = shell;
          if (document && signal) openWordDocumentInspection(app, scope, document.name, signal, ops.reviewCaption,
            ops.editable() ? native => applyCommand({ command: native }) : undefined,
            document.path && /\.docx$/iu.test(document.name) ? {path:document.path,revision:document.revision} : undefined);
        }),
      }, {
        label: local(['自定义属性', 'Custom properties']), icon: 'list-plus', disabled: !ops.editable(),
        disabledReason: local(['进入编辑模式后可修改属性', 'Enter edit mode to edit properties']), run: () => app.act(async () => {
          await commitInput(true);
          await shell.pending;
          const { document, paintSignal: signal } = shell;
          if (document && signal) openOfficeCustomProperties(app, document.name, list(obj(obj(shell.snapshot.wordPackage).properties).custom),
            signal, native => applyCommand({ command: native }), draft => ({ kind: 'word.setCustomProperty', ...draft }));
        }),
      },
      {fileCommand: 'print' as const, label:local(['打印','Print']),icon:'printer',run:()=>app.act(()=>ops.print(undefined, 'print'))},
    ];
    const preferences: WordFileAction[] = [
      {fileCommand:'preferences' as const,label:local(['文字偏好设置…','Word preferences…']),
        icon:'settings',separated:true,run:()=>ops.preferences.open(tools,ribbon,ops.workspace.wordFileReturn())},
    ];
    return { documents, actions, preferences };
  }

  function menu(anchor: HTMLElement, actions: WordFileAction[]): void {
    const item = shell.document;
    if (!item) return;
    openWordFileMenu(app, anchor, actions, () => wordRecentDocuments(app, tab.workspaceId),
      path => app.act(() => files.openLocalWordDocument(path)), ops.workspace.wordFileReturn(), () => app.act(() => ops.print(undefined, 'manual')),
      files.extension(item.name));
  }

  return { sections, menu };
}
