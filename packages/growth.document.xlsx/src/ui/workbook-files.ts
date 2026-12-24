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
import { optionalField, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { SheetTabAction } from '@mokrew/contracts/workbook-window';
import { button, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openOfficeFileVersions } from '@mokrew/document/ui/office-file-versions';
import { openOfficePackageProtection } from '@mokrew/document/ui/document-protection';
import { openOfficeSchemaValidation } from '@mokrew/document/ui/word-schema-dialog';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { PrintPreviews } from '@mokrew/document/ui/office-print';
import { newWorkbook, chooseWorkbook, showSheetFiles } from './sheet-file-menu.js';
import { openSheetPreferences } from './sheet-preferences.js';
import { openWorkbookPackageInspection } from './workbook-package-inspection.js';
import { sheetCompressCopy } from './sheet-compress-copy.js';
import { workbookTools } from './sheet-local-data.js';
import { printWorkbook, type SheetPrintAction } from './sheet-print-preview.js';
import { openWorkbookSourceCompatibility } from './workbook-source-compatibility.js';
import type { SheetWorkbench, WorkbookContext } from './sheet-workbench.js';

type Host = {
  quickSave: HTMLButtonElement;
  undo: HTMLButtonElement;
  redo: HTMLButtonElement;
  officeRibbon: Pick<ReturnType<typeof createOfficeRibbon>, 'current' | 'activate' | 'attachSheet'>;
  printPreviews: PrintPreviews;
  saveCurrentAs(): void;
  showProperties(): void;
};

export function createWorkbookFiles(shared: WorkbookContext & { current: number }, view: SheetWorkbench, host: Host) {
  const { app, scope, tab, lifetime, pictureUrl, sheets } = shared;
  const { officeRibbon, quickSave, undo, redo, printPreviews } = host;
  const { tools, localData } = view;
  const local = (caption: Caption) => officeLabel(app, caption);
  const openPath = (path: string) => app.openPath(path, tab.workspaceId, undefined, tab);
  const readContent = async (fields: Fields) => (await shared.read(fields, shared.signal)).content;

  // A committed entry can replace the grid and its revision. Read both after
  // the write queue settles and never let a delayed preview focus a newer grid.
  async function print(action: SheetPrintAction = { kind: 'preview' }) {
    if (lifetime.aborted || !shared.document || printPreviews.visible) return;
    await shared.commitInput(true);
    await shared.pending;
    if (lifetime.aborted || !shared.document || printPreviews.visible || shared.grid?.hasDraft()) return;
    const { id, name, revision } = shared.document;
    const grid = shared.grid;
    await printWorkbook({
      app, previews: printPreviews, signal: lifetime, name, revision, sheets: sheets(),
      index: shared.current, ...optionalField('target', shared.selection), resource: pictureUrl, read: shared.read,
      valid: () => !lifetime.aborted && shared.document?.id === id && shared.document.revision === revision,
      focus() { if (!lifetime.aborted && shared.grid === grid) grid?.focus() },
      locate(sheetId, cell) { if (!lifetime.aborted && shared.grid === grid) grid?.locate(sheetId, cell) },
    }, action);
  }

  function preview() {
    shared.grid?.print();
    officeRibbon.activate('view');
  }
  const printActive = () => app.act(() => print({ kind: 'print', scope: 'sheet' }));
  const quickSheetPdf=button(local(['导出 PDF','Export PDF']),event=>{
    if (!(event.currentTarget instanceof HTMLElement)) return;
    app.form(event.currentTarget,[
      {id:'scope',value:'sheet',label:local(['导出范围','Export range']),options:[
        {value:'sheet',label:local(['当前工作表','Active sheet'])},
        {value:'workbook',label:local(['整个工作簿','Entire workbook'])},
        ...(shared.selection?[{value:'selection',label:local(['所选区域','Selection'])}]:[]),
      ]},
      {id:'pages',label:local(['页码（留空导出全部，例 1,3-5）','Pages (blank for all, e.g. 1,3-5)'])},
    ],v=>print({ kind: 'pdf', scope: v.scope ?? 'sheet', ...optionalField('range', v.pages) }),local(['导出','Export']));
  },'file-down');
  const previewSheet = button(app.tr('printPreview'), preview, 'file-search');
  const newSheetFile = button(local(['新建', 'New']), () => newWorkbook(app, tab), 'file-plus');
  const openSheetFile = button(local(['打开', 'Open']), () => chooseWorkbook(app, tab), 'folder-open');
  const directPrint = button(local(['直接打印', 'Quick print']), printActive, 'printer-check');
  const manualDuplex = button(local(['手动双面打印', 'Manual duplex printing']), event => {
    if (!(event.currentTarget instanceof HTMLElement)) return;
    app.form(event.currentTarget, [{ id: 'parity', label: local(['当前工作表页码', 'Active worksheet pages']),
      value: 'odd', options: [
        { value: 'odd', label: local(['第一遍 · 打印奇数页', 'First pass · Odd pages']) },
        { value: 'even', label: local(['翻面后 · 打印偶数页', 'After turning paper · Even pages']) },
      ] }], values => print({ kind: 'print', scope: 'sheet', parity: values.parity === 'even' ? 'even' : 'odd' }), local(['打印', 'Print']));
  }, 'files');
  officeRibbon.attachSheet([
    ['new', newSheetFile, false], ['open', openSheetFile, false], ['save', quickSave, true],
    ['pdf', quickSheetPdf, true], ['print', button(local(['打印', 'Print']), printActive, 'printer'), true],
    ['preview', previewSheet, true], ['direct', directPrint, false], ['duplex', manualDuplex, false],
    ['undo', undo, true], ['redo', redo, true],
  ], () => shared.grid?.focus());

  // A draft conflict must still allow opening version history without writing.
  function versions() {
    const { document, signal } = shared;
    if (document && signal && !lifetime.aborted) openOfficeFileVersions(app, scope, document, signal, openPath, 'xlsx');
  }

  function afterInput(open: (document: NonNullable<WorkbookContext['document']>, signal: AbortSignal) => void) {
    return () => app.act(async () => {
      await shared.commitInput(true);
      await shared.pending;
      const { document, signal, grid } = shared;
      if (document && signal && !signal.aborted && !lifetime.aborted && !grid?.hasDraft()) open(document, signal);
    });
  }

  function run(action: SheetTabAction) {
    if (lifetime.aborted || !shared.document) return;
    switch (action) {
      case 'save': quickSave.click(); break;
      case 'saveAs': host.saveCurrentAs(); break;
      case 'versions': afterInput(versions)(); break;
      case 'properties': host.showProperties(); break;
      case 'pdf':
      case 'image': app.act(() => print({ kind: 'export', format: action === 'pdf' ? 'pdf' : 'png' })); break;
    }
  }

  function menu(anchor: HTMLElement, actions: MenuAction[]) {
    showSheetFiles(app, tab, anchor, [...actions, {
      label: local(['表格偏好设置', 'Spreadsheet preferences']), icon: 'settings', run: afterInput(({ revision }) => {
        openSheetPreferences(tools, {
          ...optionalField('target', shared.selection), calculation: object(shared.workbook.calculation), signal: lifetime,
          valid: () => !lifetime.aborted && shared.document?.revision === revision, versions: () => run('versions'),
        });
      }),
    }, {
      label: local(['拆分与合并', 'Split and combine']), icon: 'combine', separated: true, disabled: !shared.selection,
      run: () => {
        const locked = object(shared.workbook.protection).lockStructure === true;
        const books = workbookTools(tools, localData, sheets(), () => shared.selection, locked);
        app.popups.menu(anchor, books.outputs(anchor));
      },
    }, {
      label: local(['备份与恢复', 'Backup and recovery']), icon: 'history',
      run: () => app.popups.menu(anchor, [
        { label: local(['本机备份', 'Local backups']), icon: 'archive-restore', run: () => run('versions') },
      ]),
    }, {
      ...sheetCompressCopy(tools, readContent), icon: 'archive',
    }, {
      label: local(['保护工作簿副本', 'Protect a workbook copy']), icon: 'lock', run: afterInput((document, signal) => {
        openOfficePackageProtection(app, scope, document, signal, openPath, 'xlsx');
      }),
    }, {
      label: local(['文件版本', 'File versions']), icon: 'history', run: () => run('versions'),
    }, {
      label: local(['检查工作簿封装', 'Inspect workbook package']), icon: 'clipboard-check', run: afterInput(document => {
        openWorkbookPackageInspection(app, scope, document.name, lifetime, document.mode !== 'edit' ? undefined : {
          file: view.file,
          resolveSheet: name => {
            const id = sheets().find(item=>item.name===name)?.id;
            if (typeof id!=='string') throw new Error(local(['未找到工作表','Worksheet not found'])+' '+name);
            return id;
          },
          dispatch: command => tools.dispatch(command),
        }, (name, ref) => {
          const target = sheets().find(item => item.name === name);
          if (target) shared.grid?.locate(stringValue(target.id), ref);
        });
      }),
    }, {
      label: local(['验证 XML 模式', 'Validate XML schema']), icon: 'file-check',
      run: afterInput((document, signal) => openOfficeSchemaValidation(app, scope, document.name, signal, 'xlsx')),
    }, {
      label: local(['源 XML 和兼容性', 'Source XML and compatibility']), icon: 'file-code',
      run: afterInput((document, signal) => openWorkbookSourceCompatibility(app, scope, document.name, signal)),
    }]);
  }
  return {
    print, menu, run, versions,
    exports: (): MenuAction[] => [
      { label: local(['输出为 PDF', 'Export PDF']), icon: 'file-down', separated: true, run: () => run('pdf') },
      { label: local(['输出为图片', 'Export image']), icon: 'image', run: () => run('image') },
    ],
    printActions: (): MenuAction[] => [
      { label: app.tr('printPreview'), icon: 'printer', separated: true, run: preview },
      { label: local(['打印', 'Print']), icon: 'printer', run: printActive },
      { label: local(['打印设置', 'Print settings']), icon: 'settings-2', run: () => app.act(() => print()) },
    ],
  };
}
