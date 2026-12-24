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
import { readOpened } from './word-action-results.js';
import { readComparison } from './word-review-results.js';
import { wordSaveConflictCode } from '@mokrew/contracts/document-version';
import { wordFieldProfile } from './word-field-profile.js';
import { saveWordAs, wordFileExtension, wordSaveDestination } from './word-save.js';
import { wordFormatCopy } from './word-file-menu.js';
import { omitUndefined, optionalField, object, stringValue } from '@mokrew/contracts/field-values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { button } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openOfficeFileVersions, saveOfficeVersionCopy, type WordVersionPage } from '@mokrew/document/ui/office-file-versions';
import { openOfficePackageProtection } from '@mokrew/document/ui/document-protection';
import { openWordComparison } from './word-compare-dialog.js';
import { openWordFileDetails } from './word-file-details.js';
import { openWordDocument, rememberWordDocument } from './word-open-document.js';
import { wordVersionPreview } from './word-version-preview.js';
import type { WordEditorHost } from './word-editor.js';

type Source = NonNullable<WordEditorHost['document']>;
type FileHost = Pick<WordEditorHost, 'app' | 'scope' | 'tab' | 'document' | 'ribbon' | 'paintSignal' | 'snapshot' |
  'applyCommand' | 'commitInput' | 'pending' | 'lifetime' | 'disposed' | 'status' | 'reload'>;

export function createWordFileSession(shell: FileHost, wordDirtyStatus: HTMLElement, editable: () => boolean, fileReturn: (switching?: boolean) => () => void) {
  const { app, scope, tab, ribbon, applyCommand, commitInput, status } = shell;
  const { id } = scope;
  const local = (caption: Caption) => officeLabel(app, caption);
  let wordComparison: ReturnType<typeof openWordComparison> | undefined;
  const newWordDraft = () => app.act(async () => {
    await commitInput(true);
    await shell.pending;
    await app.newWordDraft(tab);
  });
  async function openLocalWordDocument(path: string) {
    await commitInput(true);
    await shell.pending;
    if (shell.disposed) return;
    await app.openPath(path, tab.workspaceId, undefined, tab);
    if (!shell.disposed && app.activeEditorFile()?.localFile === path) rememberWordDocument(app, tab.workspaceId, path);
  }
  function chooseLocalWordDocument() {
    openWordDocument(app, tab.workspaceId, openLocalWordDocument, fileReturn(true));
  }
  function wordSourceAction(run: (source: Source, signal: AbortSignal) => HTMLDialogElement | undefined) {
    return () => app.act(async () => {
      const id = shell.document?.id;
      const restore = fileReturn();
      await commitInput(true);
      await shell.pending;
      if (shell.document?.format !== 'docx' || shell.document.id !== id || !shell.paintSignal || shell.paintSignal.aborted) return;
      const signal = shell.paintSignal;
      const modal = run(shell.document, signal);
      modal?.addEventListener('close', () => {
        if (shell.document?.id === id && !signal.aborted && !window.document.querySelector('dialog[open]')) restore();
      }, { once:true, signal });
    });
  }
  const encryptCopy = wordSourceAction((source, signal) =>
    openOfficePackageProtection(app, scope, source, signal, path => app.openPath(path, tab.workspaceId, undefined, tab)));
  const wordDetails = (page: 'protection' | 'properties') => wordSourceAction((source, signal) => {
    const revision=source.revision;
    return openWordFileDetails(app, source, shell.snapshot, signal, page, encryptCopy, source.mode === 'edit'
      ? () => ribbon.querySelector<HTMLButtonElement>('[data-office-tab="review"]')?.click() : undefined, {
        ...optionalField('workspace', scope.workspace),
        ...(source.mode==='edit' && editable() ? {rename:async value=>{
          if (signal.aborted || shell.document?.id!==source.id || shell.document.revision!==revision || !editable())
            throw new Error(local(['文稿已改变，请重新打开属性。','The document changed. Reopen Properties.']));
          await applyCommand({command:{kind:'word.setCoreProperty',name:'title',value}});
        }} : {}),
      });
  });
  const wordVersions = (page: WordVersionPage) => wordSourceAction((source, signal) =>
    openOfficeFileVersions(app, scope, source, signal, openWordVersionCopy, {
      format: 'docx', compare: showWordDiskComparison, page, preview: wordVersionPreview,
    }));
  const wordBackupStatus=button(local(['本地备份开','Local backup on']),wordVersions('backup'),undefined,'flat-button word-backup-status');
  wordBackupStatus.textContent=local(['本地备份开','Local backup on']);
  wordBackupStatus.dataset.hint=local(['覆盖保存更改时保留上一版。查看本地备份。','Keep the previous version when overwriting a changed document. View local backup.']);
  wordBackupStatus.setAttribute('aria-haspopup','dialog');
  wordBackupStatus.hidden=true;
  wordBackupStatus.onmousedown=event=>{if(event.button===0)event.preventDefault()};
  status.insertBefore(wordBackupStatus,wordDirtyStatus);
  function chooseWordComparison(): void {
    let reference: Pick<Source, 'id'> | undefined;
    openPathPicker(app, {
      kind: 'file', title: local(['选择对照 DOCX', 'Choose DOCX to compare']), ...optionalField('workspace', scope.workspace), accept: app.tr('confirm'),
      confirm: async ([path]) => {
        if (!/\.docx$/iu.test(path)) throw new Error(local(['请选择 DOCX 文档', 'Choose a DOCX document']));
        const opened = await app.api('document.open', { ...scope, path, editor: Boolean(tab.localFile) }).then(readOpened);
        if (opened.id === id) throw new Error(local(['请选择另一份 DOCX 文档', 'Choose another DOCX document']));
        reference = opened;
      },
      accepted: () => {
        if (!reference || shell.disposed) return;
        const referenceId = reference.id;
        wordComparison?.dispose();
        wordComparison = openWordComparison(app, {
          editable: editable,
          allowSwap: true,
          createReport: async report => { await app.newWordDraft(tab,report) },
          read: (granularity, signal, reversed) => app.api('document.preview', {
            ...scope, view: 'compare-docx', granularity,
            ...(reversed ? { id: referenceId, referenceId: id } : { referenceId }),
          }, signal).then(readComparison),
          merge: (value, ids, granularity) => applyCommand({ command: { kind: 'word.mergeComparison', referenceId,
            originalRevision: value.document.revision, referenceRevision: value.reference.revision, ids, granularity } }),
        });
      },
    });
  }

  const openWordVersionCopy = (path: string) => app.openPath(path, tab.workspaceId, undefined, tab);
  function showWordDiskComparison(version?: string): void {
    if (!shell.document || !shell.paintSignal || shell.disposed) return;
    const source = shell.document;
    const active = shell.paintSignal;
    let expectedVersion = version;
    wordComparison?.dispose();
    wordComparison = openWordComparison(app, {
      title: ['磁盘版本冲突', 'Disk version conflict'],
      columns: [['编辑器版本', 'Editor version'], ['磁盘版本', 'Disk version']],
      editable: () => false,
      read: (granularity, signal) => {
        const fileVersion = expectedVersion;
        expectedVersion = undefined;
        return app.api('document.preview', {
          ...scope, view: 'compare-word-file-version', granularity, ...(fileVersion && { version: fileVersion }),
        }, signal).then(readComparison);
      },
      action: {
        caption: ['保存审阅副本', 'Save reviewed copy'],
        run() { saveOfficeVersionCopy(app, scope, source, 'word-reviewed', active, async path => {
          wordComparison?.dispose();
          await openWordVersionCopy(path);
        }) },
      },
    });
  }

  let savingCount = 0;
  let saveError: Error | undefined;
  const expectedExtension = () => stringValue(object(shell.snapshot.wordPackage).expectedExtension);
  const extension = (name: string) => wordFileExtension(name, expectedExtension());

  function saveAs(source: Source) {
    const destination=wordSaveDestination(source, true, expectedExtension());
    if(destination)saveWordAs(app, omitUndefined(scope), destination, () => shell.reload());
  }

  async function saving(commit: () => Promise<void>) {
    savingCount++;
    paintSaveStatus();
    try { await commit() }
    finally { savingCount--; paintSaveStatus() }
  }

  async function saveRevision<T extends Source>(source: T, write: () => Promise<T>): Promise<T | undefined> {
    if (source.dirty) {
      const destination = wordSaveDestination(source, false, expectedExtension());
      if (destination) {
        saveWordAs(app, omitUndefined(scope), destination, () => shell.reload());
        return;
      }
    }
    // A later failure may replace this error before a pending retry succeeds.
    const retry = saveError;
    let saved: T;
    try {
      saved = await write();
    } catch (error) {
      if (error instanceof Error && 'code' in error && error.code === wordSaveConflictCode) {
        showWordDiskComparison();
        return;
      }
      if (error instanceof Error) saveError = error;
      throw error;
    }
    if (retry && retry === saveError) {
      app.dismissError(retry);
      saveError = undefined;
    }
    wordFieldProfile(app, source).saved(saved);
    return saved;
  }

  function paintSaveStatus(): void {
    const saving = savingCount > 0;
    wordBackupStatus.hidden=shell.document?.format!=='docx'||!shell.document.path;
    wordBackupStatus.disabled=saving;
    wordDirtyStatus.hidden = shell.document?.format !== 'docx' || !shell.document.dirty && !saving;
    const label = saving ? local(['正在保存…', 'Saving…']) : local(['未保存', 'Unsaved']);
    if (wordDirtyStatus.textContent !== label) wordDirtyStatus.textContent = label;
    wordDirtyStatus.toggleAttribute('data-word-saving', saving);
  }

  function formatCopy() {
    const { document, paintSignal, snapshot } = shell;
    if (document && paintSignal && !paintSignal.aborted)
      wordFormatCopy(app, scope, document, object(snapshot.wordPackage), paintSignal, openWordVersionCopy);
  }
  shell.lifetime.addEventListener('abort', () => wordComparison?.dispose(), { once: true });
  return {
    encryptCopy, wordDetails, wordVersions, newWordDraft, chooseWordComparison, extension, saving, saveAs, saveRevision,
    chooseLocalWordDocument, openLocalWordDocument, openWordVersionCopy, paintSaveStatus, formatCopy,
  };
}
