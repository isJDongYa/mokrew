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
import { readSpellingPage } from './sheet-action-results.js';
import { itemAt, object as obj, records as list } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WorkbookContext } from './sheet-workbench.js';
import type { Anchor } from '@mokrew/workbench/ui/elements';
import type { SheetSelection } from './sheet-workbench.js';
import { openSheetReview, type SheetReviewRequest } from './sheet-review.js';
import { openSheetRevisionHistory } from './sheet-revision-history.js';
import { openSheetSpelling } from './sheet-spelling.js';

export function createWorkbookReview(shared: WorkbookContext) {
  const { app, documentRoot, sheets } = shared;
  const local = (caption: Caption) => officeLabel(app, caption);

  function checkSheetSpelling(anchor:HTMLElement,selection:SheetSelection):void {
    const single=(!selection.ranges||selection.ranges.length<=1)&&[selection.cell,selection.cell+':'+selection.cell].includes(selection.range);
    const ranges=single?['A1:XFD1048576']:selection.ranges ?? [selection.range];
    const stale=()=>new Error(local(['工作簿已更改，请重新检查选区。','The workbook changed. Check the selection again.']));
    const book=shared.document?.id;
    openSheetSpelling(app,anchor,ranges,async (after,signal,all)=>{
      shared.commitInput();
      await shared.pending;
      signal.throwIfAborted();
      const current=shared.document;
      if(!current||current.id!==book) throw stale();
      const projection=await shared.read({view:'selection-spelling',sheet:selection.sheet,ranges:all?['A1:XFD1048576']:ranges,
        after,annotations:true,richText:true},signal);
      if (shared.document?.id!==current.id || shared.document.revision!==current.revision || projection.document.revision!==current.revision) throw stale();
      return readSpellingPage({...projection.content,id:current.id,revision:current.revision});
    },async (version,corrections)=>{
      shared.commitInput();
      await shared.pending;
      if (shared.document?.id!==version.id || shared.document.revision!==version.revision || shared.document.mode!=='edit' || shared.remoteRevision>version.revision) throw stale();
      const commands=corrections.map(correction=>{
        const base={sheetId:selection.sheet,cell:correction.cell};
        return correction.commentId
          ?{kind:'sheet.setThreadedCommentText',sheetId:selection.sheet,commentId:correction.commentId,text:correction.text}
          :correction.noteId?{...base,kind:'sheet.setComment',noteId:correction.noteId,author:correction.author,text:{kind:'plain',text:correction.text}}
          :{...base,kind:'sheet.setTypedCell',content:{kind:'inlineString',value:correction.value??{kind:'plain',text:correction.text}}};
      });
      await shared.write(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands});
      return shared.document.revision!==version.revision;
    },cell=>shared.grid?.spellingCell(selection.sheet,cell));
  }

  function hasSheetAnnotations(): boolean {
    return sheets().some(sheet => sheet.state !== 'hidden' && sheet.state !== 'veryHidden'
      && (list(obj(sheet.review).classicComments).length > 0 || list(obj(sheet.review).conversations).length > 0));
  }

  function showSheetAnnotations(anchor: HTMLElement, mode: SheetReviewRequest, target: Pick<SheetSelection, 'sheet' | 'cell'> | undefined = shared.selection): void {
    if (shared.document?.format !== 'xlsx' || !target) return;
    const active = mode==='newNote' ? documentRoot.querySelector<HTMLElement>(
      '.worksheet-grid:not([hidden]) td.worksheet-active-cell[data-cell="'+CSS.escape(target.cell)+'"]') : undefined;
    const rect=active?.getBoundingClientRect();
    openSheetReview(app, rect?.width ? rect : anchor.getBoundingClientRect(), target, mode, {
      sheets, editable: () => shared.document?.mode === 'edit',
      author: () => {
        const displayName = 'mokrew';
        return { displayName, userId: displayName, providerId: 'None' };
      },
      locate: point => shared.grid?.locate(point.sheet, point.cell) === true,
      write: command => shared.write(command),
    });
  }

  function showSheetRevisionHistory(anchor: Anchor): void {
    if (shared.document?.format !== 'xlsx' || !shared.workbook.revisionHistory) return;
    openSheetRevisionHistory(app, anchor, shared.selection, async (fields, signal) => {
      await shared.pending;
      return (await shared.read(fields, signal)).content;
    }, (sheet, start, end) => { shared.grid?.locate(sheet, start, end) });
  }

  return {
    spell: checkSheetSpelling, annotations: showSheetAnnotations,
    revisionHistory: showSheetRevisionHistory, hasAnnotations: hasSheetAnnotations,
  };
}
