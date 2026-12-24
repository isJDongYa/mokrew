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
import { isList, object as obj, records as list, stringValue as text, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import { wordCellRange } from './word-table-selection.js';
import { wordTableMergeTarget } from './word-table-tools.js';
import { wordNoteParagraphId, wordBoxParagraphId, wordBodySiblings, wordParagraphSelection } from './word-paragraphs.js';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordEditingContext } from './word-editing.js';

export function planWordInsertion(context: WordEditingContext, data: Fields, mutation: Fields) {
  const { host, wordTarget, graphics, pictures } = context;
  const lastWordEdit = mutation.kind === 'document.batch' ? list(mutation.commands).at(-1) : mutation;
  const newNote = lastWordEdit?.kind === 'word.insertNote' && lastWordEdit.text === ''
    ? { type: lastWordEdit.noteType === 'footnote' ? 'footnote' as const : 'endnote' as const,
      previous: new Set(list(context.model[text(lastWordEdit.noteType)+'s']).map(note=>note.id)) } : undefined;
  const drawingsBefore = data.selectPlacedDrawing === true
    ? new Set([...graphics.keys(),...pictures.keys()]) : undefined;
  const previousBoxes = mutation.kind === 'word.insertTextBox' && data.editInsertedTextBox === true
    ? new Set(graphics.keys()) : undefined;
  const appendTableRow = mutation.kind === 'word.insertTableRow' && data.editInsertedTableRow === true
    ? { tableId: text(mutation.tableId), after: text(mutation.referenceRowId) } : undefined;
  const tableForm=mutation.tableId ? host.querySelector('dialog.word-settings[open]') : undefined;
  const removedTableIndex = (mutation.kind==='word.deleteLastTableBand'||mutation.kind==='word.deleteTable')
    ? list(context.model.blocks).findIndex(block=>block.id===mutation.tableId) : -1;
  const reshaped = mutation.tableId && mutation.tableId===wordTarget.table?.id && !appendTableRow &&
    ['word.reshapeTable','word.insertTableRow','word.insertTableColumn','word.deleteTableRow','word.deleteTableColumn'].includes(text(mutation.kind)) ?
    {
      row:list(wordTarget.table?.rows).findIndex(item=>item.id===(mutation.referenceRowId ?? mutation.rowId ?? wordTarget.row?.id))
        + (mutation.kind==='word.insertTableRow' && mutation.position==='after' ? 1 : 0),
      column:number(wordTarget.cell?.gridColumnIndex) + (mutation.kind==='word.insertTableColumn' ? number(mutation.gridOffset) : 0),
    } : undefined;
  const tableCellAfter = mutation.tableId === wordTarget.table?.id
    ? mutation.kind === 'word.mergeTableCells' ? wordTableMergeTarget(wordTarget)?.primary
      : mutation.kind === 'word.splitTableCell' ? text(mutation.cellId) : undefined : undefined;
  // Section splitting creates fresh paragraph identities at compile time.
  // Resolve the destination against the refreshed AST, including an
  // oriented insertion at the very start of the document.
  const sectionAnchor = mutation.kind==='word.insertSectionBreak'
    && typeof mutation.offset==='number' && !data.direction
    ? list(context.model.blocks).findIndex(item=>item.id===mutation.paragraphId) : -1;

  return function focusInsertion(revision: number, changed: boolean, explicit: boolean): WordHistorySelection | undefined {
    const { wordEditable, app, lifetime, documentRoot } = context;
    const { wordNodes } = context.paragraphs;
    const local = (caption: Caption) => officeLabel(app, caption);
    let placed: WordHistorySelection | undefined;
    function place(id: string, offset = 0, dialog?: Element | null) {
      if (dialog !== undefined && !wordNodes.has(id)) return;
      const after = wordParagraphSelection(id, offset, offset);
      placed = after;
      const focus = () => {
        if (!lifetime.aborted && context.document?.revision === revision && wordEditable() && wordNodes.has(id)) context.place(after,true);
      };
      if (dialog) dialog.addEventListener('close', focus, { once: true, signal: lifetime });
      else if (dialog === null) focus();
      else context.place(after,true);
    }
    const settings = () => host.querySelector('dialog.word-settings[open]');
    if (changed && !data.direction && !explicit) {
      if (sectionAnchor >= 0) {
        const firstBlank = mutation.blankOrientation && sectionAnchor === 0 && mutation.offset === 0;
        const target = list(context.model.blocks)[sectionAnchor + (firstBlank ? 0 : 1)];
        const id = text(target?.id);
        if (target?.type === 'paragraph' && wordNodes.has(id)) place(id);
      }
      if (newNote) {
        const entry = list(context.model[newNote.type+'s']).find(note => !newNote.previous.has(note.id));
        const id = entry && wordNoteParagraphId(newNote.type, text(entry.id), 0);
        if (id) place(id, text(wordNodes.get(id)?.text).length, settings());
      }
      const operations = mutation.kind === 'document.batch' ? list(mutation.commands) : [mutation];
      const field = operations.at(-1);
      // A cross-reference can create a bookmark in a different paragraph first.
      if (field?.kind === 'word.insertField' && typeof field.offset === 'number' && typeof field.result === 'string'
          && operations.slice(0, -1).every(item => item.kind === 'word.insertBookmark')) {
        place(text(field.paragraphId), field.offset + field.result.length, settings());
      }
      if (field?.kind === 'word.insertHeadingContents' && !field.manual && !field.contentsPage) {
        if (operations.length === 1 && field.before) place(text(field.afterParagraphId), 0, settings());
        const prior = operations[0];
        if (operations.length === 2 && prior?.kind === 'word.splitAtSelection' && prior.paragraphId === field.afterParagraphId) {
          place(text(prior.newParagraphId), 0, settings());
        }
      }
    }

    if (removedTableIndex>=0 && changed) {
      const blocks = list(context.model.blocks);
      const paragraph = blocks.slice(removedTableIndex).find(block=>block.type==='paragraph')
        ?? blocks.slice(0,removedTableIndex).reverse().find(block=>block.type==='paragraph');
      if (paragraph?.id) {
        place(text(paragraph.id));
      }
    }
    if (reshaped && changed) {
      const moved = mutation.action==='transpose';
      const table = wordBodySiblings(list(context.model.blocks), text(mutation.tableId))?.find(block=>block.id===mutation.tableId);
      const rows=list(table?.rows);
      const row = rows[Math.min(rows.length-1,moved?reshaped.column:reshaped.row)];
      const cells=list(row?.cells).filter(cell=>cell.verticalMerge!=='continue');
      const column = moved ? reshaped.row : reshaped.column;
      const cell = cells.find(c=>number(c.gridColumnIndex)+Math.max(1,number(c.colSpan))>column) ?? cells.at(-1);
      const id = text(list(cell?.blocks).find(p=>p.type==='paragraph')?.id);
      if (id && mutation.action!=='splitColumn') {
        place(id, 0, tableForm);
        if (mutation.kind === 'word.insertTableColumn') {
          const tableNode = documentRoot.querySelector('[data-paragraph="' + CSS.escape(id) + '"]')?.closest('table');
          const page = tableNode?.closest<HTMLElement>('.office-page');
          if (tableNode && page?.offsetWidth) {
            const pageBox = page.getBoundingClientRect(), box = tableNode.getBoundingClientRect();
            const style = getComputedStyle(page), scale = pageBox.width / page.offsetWidth;
            // Ignore the half-border that a collapsed grid can paint outside its box.
            const left = pageBox.left + parseFloat(style.paddingLeft) * scale;
            const right = pageBox.right - parseFloat(style.paddingRight) * scale;
            if (box.left < left - 3 * scale || box.right > right + 3 * scale)
              app.alert(local(['插入列后表格超出版心。可在“自动调整”中选择“根据窗口调整”。',
                'The added column extends past the page margins. Choose AutoFit to Window to fit the table.']));
          }
        }
      }
    }
    if (tableCellAfter && changed) {
      const cell = documentRoot.querySelector<HTMLTableCellElement>('[data-word-cell="' + CSS.escape(tableCellAfter) + '"]');
      const paragraph = cell?.querySelector<HTMLElement>('[data-paragraph]');
      const id = paragraph?.dataset.paragraph;
      if (cell && paragraph && id) {
        if (mutation.kind === 'word.splitTableCell') {
          place(id);
        } else {
          const range = wordCellRange(cell, cell, true);
          if (range) context.selection.selectWordCells(cell, range);
        }
      }
    }
    if (drawingsBefore && changed) {
      const id = [...graphics.keys(),...pictures.keys()].find(key=>!drawingsBefore.has(key));
      const frame = id && documentRoot.querySelector<HTMLElement>('[data-word-picture="'+CSS.escape(id)+'"],[data-word-graphic="'+CSS.escape(id)+'"]');
      if (frame) {
        window.getSelection()?.removeAllRanges();
        context.selection.selectWord(frame);
        frame.focus({preventScroll:true});
        if (frame.hasAttribute('data-word-group-member') && ['word.insertShape', 'word.insertCanvas'].includes(text(mutation.kind))) context.chooseGroup(frame);
        else {
          context.activateDrawing(frame.hasAttribute('data-word-picture') ? 'picture' : 'word-text-box');
        }
      }
    }
    if (previousBoxes) {
      const addition = [...graphics].find(([id, graphic]) => !previousBoxes.has(id) && graphic.drawingKind === 'text-box');
      if (addition) {
        const id = wordBoxParagraphId(addition[0], 0);
        place(id);
      }
    }
    if (appendTableRow && changed) {
      const table = wordBodySiblings(list(context.model.blocks), appendTableRow.tableId)?.find(block => block.id === appendTableRow.tableId);
      const rows = list(table?.rows);
      const prior = rows.findIndex(row => row.id === appendTableRow.after);
      const firstCell = prior >= 0 ? list(rows[prior + 1]?.cells)[0] : undefined;
      const id = text(list(firstCell?.blocks).find(block => block.type === 'paragraph')?.id);
      if (id) {
        place(id);
      }
    }

    return placed;
  };
}

export function focusWordMath(context: WordEditingContext, mutation: Fields) {
  const { documentRoot, paragraphs: { wordNodes } } = context;
  if (['word.insertMath', 'word.editMathSlot', 'word.writeMathLinear'].includes(text(mutation.kind))) {
    const paragraph = documentRoot.querySelector<HTMLElement>(`[data-paragraph="${CSS.escape(text(mutation.paragraphId))}"]`);
    const requestedSlot = mutation.kind === 'word.editMathSlot' && isList(mutation.path)
      ? paragraph?.querySelector<MathMLElement>(`[data-word-math-ordinal="${number(mutation.ordinal)}"] [data-word-math-slot="${mutation.path.map(number).join('.')}"]`)
      : undefined;
    let insertedSlot: MathMLElement | undefined;
    if (mutation.kind==='word.editMathSlot' && mutation.expression && isList(mutation.path)) {
      const prefix=mutation.path.slice(0,-2).map(number).join('.');
      const parent=paragraph?.querySelector('[data-word-math-ordinal="'+number(mutation.ordinal)+'"]');
      insertedSlot=[...(parent?.querySelectorAll<MathMLElement>('[data-word-math-slot][tabindex]')??[])].find(item=>
        (!prefix || item.getAttribute('data-word-math-slot')?.startsWith(prefix+'.'))&&!item.querySelector('[data-word-math-slot][tabindex]'));
    }
    if (mutation.kind === 'word.insertMath' && obj(mutation.expression).kind !== 'text') {
      const id = text(mutation.paragraphId);
      const runs = list(wordNodes.get(id)?.runs);
      let position = 0;
      const inserted = runs.find(run => {
        const match = position === mutation.offset && run.math && typeof obj(run.math).ordinal === 'number';
        position += text(run.text).length;
        return match;
      });
      if (inserted) {
        const ordinal = number(obj(inserted.math).ordinal);
        const frame = documentRoot.querySelector(`[data-paragraph="${CSS.escape(id)}"] [data-word-equation-ordinal="${ordinal}"]`);
        const slot = '[data-word-math-slot][tabindex]';
        insertedSlot = [...(frame?.querySelectorAll<MathMLElement>(slot) ?? [])].find(node => !node.querySelector(slot));
      }
    }
    const source = insertedSlot || requestedSlot || paragraph;
    (insertedSlot ?? requestedSlot)?.focus({preventScroll:true});
    const page = Number(source?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
    if (page > 0 && page !== context.pagination.page) context.openPage(page);
    source?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
}
