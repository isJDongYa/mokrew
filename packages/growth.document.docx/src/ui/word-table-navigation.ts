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
import type { WordTools } from './word-tools.js';
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { WordHistorySelection } from './word-paper-input.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import type { TargetHost, wordSelectionTarget } from './word-selection-target.js';
import type { WordPreviewTableBorder, WordTablePen } from './word-table-border-panel.js';
import { clearWordTableSelection, wordAdjacentTableCell, wordCell, wordCellParagraph, wordCellRange, wordTableCells } from './word-table-selection.js';
import { wordTableSelectionToolbar } from './word-table-tools.js';

export type TableNavigationHost = Pick<TargetHost, 'documentRoot' | 'model' | 'wordTarget' | 'wordEditable' | 'surface'> & {
  app: Workbench;
  local(caption: Caption): string;
  tools: WordTools;
  pen: WordTablePen;
  readonly borderPreview: WordPreviewTableBorder;
  revealPage(page: number): void;
  place(range: WordHistorySelection, reveal: boolean): boolean | undefined;
  command(plan: { command: WordDocumentEditCommand; editInsertedTableRow?: boolean }): void;
  formatBar: (() => void) | undefined;
};

export function wordTableNavigation(host: TableNavigationHost, selection: ReturnType<typeof wordSelectionTarget>) {
  const { documentRoot, app, local, tools, wordTarget, wordEditable, surface: wordSurface, command } = host;
  function showWordTableSelectionTools(): void {
    host.formatBar?.();
    const word = host.model;
    if (!wordEditable() || word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true) return;
    const toolbar = wordTableSelectionToolbar(tools, wordTarget, word, host.borderPreview, host.pen);
    if (!toolbar) return;
    const anchor = () => {
      const first = [...documentRoot.querySelectorAll<HTMLElement>('[data-word-cell-selected]')]
        .find(cell => wordSurface.visibleAnchor(cell.getBoundingClientRect()));
      const bounds = first?.getBoundingClientRect();
      return bounds && wordSurface.visibleAnchor(new DOMRect(bounds.left + 12, bounds.top - 22, Math.max(4, bounds.width - 24), bounds.height + 44));
    };
    if (!anchor()) return;
    host.formatBar = app.popups.toolbar(anchor, toolbar,
      () => { host.formatBar = undefined }, undefined, documentRoot);
  }

  function selectWordTablePart(scope: 'cell' | 'row' | 'column' | 'table'): void {
    if (!wordEditable() || !wordTarget.table || !wordTarget.cell) return;
    const cells = wordTableCells(documentRoot, text(wordTarget.table.id));
    const cell = cells.find(node => node.dataset.wordCell === wordTarget.cell?.id);
    if (!cell) return;
    const column = Number(cell.dataset.wordColumn);
    const row = cell.closest('[data-word-row]')?.getAttribute('data-word-row');
    const selected = cells.filter(node => {
      if (scope === 'cell') return node === cell;
      if (scope === 'row') return node.closest('[data-word-row]')?.getAttribute('data-word-row') === row;
      const left = Number(node.dataset.wordColumn);
      return scope === 'table' || left <= column && column < left + node.colSpan;
    });
    const range = wordCellRange(selected[0], selected.at(-1), true);
    if (range) {
      selection.selectWordCells(cell, scope === 'column' ? { ...range, gridColumn: column }
        : scope === 'row' && row ? { ...range, gridRowId: row } : range);
      showWordTableSelectionTools();
    }
  }

  function enterWordTableCell(cell: HTMLTableCellElement, direct?: HTMLElement): void {
    const target = direct ?? wordCellParagraph(cell) ?? cell;
    const id = target.dataset.paragraph;
    if (id && host.place(wordParagraphSelection(id, 0, 0), true)) return;
    if (!direct) selection.selectWord(target);
    if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
    target.focus({ preventScroll: true });
    target.scrollIntoView({ block: 'nearest' });
  }

  function clearWordCells(): void {
    const { table, cellRange } = wordTarget;
    if (!table || !cellRange || !wordEditable()) return;
    const plan = clearWordTableSelection(documentRoot, table, cellRange, host.model);
    if (plan && 'blocked' in plan) app.alert(local(plan.blocked));
    else if (plan) command(plan);
  }

  function wordTableSelectionKey(event: KeyboardEvent): boolean {
    const range = wordTarget.cellRange;
    const tableId = text(wordTarget.table?.id);
    if (!range || !tableId || !wordEditable() || event.target !== documentRoot || event.metaKey || event.ctrlKey || event.altKey) return false;
    const key = event.key;
    const arrow = key === 'ArrowLeft' || key === 'ArrowRight' || key === 'ArrowUp' || key === 'ArrowDown';
    if (!arrow && key !== 'Tab' && (event.shiftKey || !['Enter', 'Escape', 'Delete', 'Backspace'].includes(key))) return false;
    const cells = wordTableCells(documentRoot, tableId);
    const start = cells.find(cell => cell.dataset.wordCell === range.startCellId);
    const end = cells.find(cell => cell.dataset.wordCell === range.endCellId);
    if (!start || !end) return false;
    if (key === 'Escape' && host.formatBar) {
      host.formatBar();
      return true;
    }
    if (key === 'Delete' || key === 'Backspace') {
      if (!event.repeat) clearWordCells();
      return true;
    }
    if (key === 'Enter' || key === 'Escape') {
      host.formatBar?.();
      enterWordTableCell(start);
      return true;
    }
    if (key === 'Tab') {
      const direction = event.shiftKey ? -1 : 1;
      const anchor = event.shiftKey ? start : end;
      host.formatBar?.();
      enterWordTableCell(cells[cells.indexOf(anchor) + direction] ?? anchor);
      return true;
    }
    if (arrow) {
      const rows = list(wordTarget.table?.rows).map(row => text(row.id));
      const next = wordAdjacentTableCell(cells, rows, end, key);
      if (!next) return true;
      host.formatBar?.();
      if (event.shiftKey) {
        const extended = wordCellRange(start, next, true);
        if (extended) {
          selection.selectWordCells(next, extended);
          next.scrollIntoView({ block: 'nearest', inline: 'nearest' });
          showWordTableSelectionTools();
        }
      } else enterWordTableCell(next);
    }
    return true;
  }

  function cellKey(event: KeyboardEvent): boolean {
    if (event.key === 'Escape' && wordEditable() && wordTarget.table?.id) {
      const id = CSS.escape(text(wordTarget.table.id));
      const selected = documentRoot.querySelector<HTMLTableElement>('table[data-word-table="' + id + '"]');
      const outer = wordCell(selected?.parentElement);
      const range = wordCellRange(outer, outer, true);
      if (outer && range) {
        event.preventDefault();
        window.getSelection()?.removeAllRanges();
        documentRoot.focus({ preventScroll: true });
        selection.selectWord(outer, undefined, { start: 0, end: 0 }, range);
        showWordTableSelectionTools();
        return true;
      }
    }
    if (event.key === 'Tab' && wordEditable() && event.target instanceof Element
      && (event.target === documentRoot || !event.target.closest('input,textarea,select,[contenteditable]'))) {
      const owner = event.target === documentRoot ? wordSurface.bodyParagraph(window.getSelection()?.focusNode ?? null) : event.target;
      const current = owner && wordCell(owner);
      const tableId = current?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
      if (current && tableId) {
        const positions = wordTableCells(documentRoot, tableId);
        const index = positions.findIndex(cell => cell.dataset.wordCell === current.dataset.wordCell);
        const next = index >= 0 ? positions[index + (event.shiftKey ? -1 : 1)] : undefined;
        if (next) {
          event.preventDefault();
          const page = Number(next.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
          if (page) host.revealPage(page);
          enterWordTableCell(next, next.querySelector<HTMLElement>('[data-inline-editable]') ?? next);
        }
        if (!next && !event.shiftKey && index >= 0 && index === positions.length - 1
          && obj(obj(host.model.settings).documentProtection).enforcement !== true) {
          const rowId = current.closest<HTMLElement>('tr[data-word-row]')?.dataset.wordRow;
          if (rowId) {
            event.preventDefault();
            if (!event.repeat) command({ editInsertedTableRow: true,
              command: { kind: 'word.insertTableRow', tableId, referenceRowId: rowId, position: 'after' } });
          }
        }
        if (event.defaultPrevented) return true;
      }
    }
    return false;
  }

  return { cellKey, showWordTableSelectionTools, selectWordTablePart, clearWordCells, wordTableSelectionKey };
}
