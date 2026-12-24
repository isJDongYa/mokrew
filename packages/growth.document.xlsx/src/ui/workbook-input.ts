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
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import { sheetFontToggle, sheetSelectionStyle } from './sheet-edit-controls.js';
import type { createSheetSearch } from './sheet-search.js';
import type { createSheetSelectionActions } from './sheet-selection-actions.js';
import type { WorkbookContext } from './sheet-workbench.js';
import { workbookFinalized } from './workbook-view.js';

type Host = { properties: HTMLElement; inspector: HTMLElement; mode: HTMLElement; view: OfficeView };

export function createWorkbookInput(shared: WorkbookContext, actions: ReturnType<typeof createSheetSelectionActions>,
  search: ReturnType<typeof createSheetSearch>, { properties, inspector, mode, view }: Host) {
  const { app, ribbon } = shared;
  mode.addEventListener('pointerdown', event => {
    if (shared.grid?.hasComposition()) event.preventDefault();
  }, { signal: shared.lifetime });

  function keydown(event: KeyboardEvent) {
    if (event.defaultPrevented || event.isComposing) return;
    if (event.key === 'Escape' && actions.painter) {
      actions.cancelPainting();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    const { grid } = shared;
    const target = event.target;
    if (!grid || grid.hasComposition() || event.altKey || event.metaKey || event.ctrlKey ||
        !(target instanceof Element) || target.closest('dialog[open]')) return;
    if (event.key === 'Escape' && !properties.hidden && properties.contains(target)) {
      event.preventDefault();
      view.toggle('properties');
    } else if (event.key === 'F6' && grid.cycleFocus(target, event.shiftKey ? -1 : 1, properties.hidden ? undefined : inspector)) {
      event.preventDefault();
      event.stopPropagation();
    }
  }

  function shortcut(event: KeyboardEvent, key: string, target: Element | undefined, textInput: boolean) {
    if (event.altKey || event.shiftKey) return false;
    const { selection, grid } = shared;
    if (key === 'f' || key === 'h' || key === 'g' && !textInput) {
      event.preventDefault();
      if (key === 'g') search.special();
      else search.show(ribbon, key === 'h');
    } else if (selection && !textInput && (key === 'd' || key === 'r') && target?.closest('.worksheet-grid')) {
      event.preventDefault();
      if (selection.writable !== false && !workbookFinalized(shared.workbook)) {
        app.act(() => actions.fill({ mode: 'direction', direction: key === 'd' ? 'down' : 'right' }));
      }
    } else if (key === 'e' && !textInput) {
      event.preventDefault();
      if (!grid?.groupedSheets().length && !workbookFinalized(shared.workbook)) actions.smartFill();
    } else if (selection && (key === 'b' || key === 'i' || key === 'u')
        && target?.matches('.worksheet-grid[data-entry-mode="ready"] :is(.worksheet-cell-input,.worksheet-scroll)')) {
      event.preventDefault();
      if (workbookFinalized(shared.workbook)) return true;
      const property = key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline';
      const style = sheetFontToggle(selection.style, selection.mixedStyles, property);
      const edit = sheetSelectionStyle(selection, actions.protection(selection.sheet), style.format);
      if (edit) app.act(() => shared.write(edit));
    } else return false;
    return true;
  }

  return {
    keydown, shortcut,
    // The focused cell input doubles as the selection cursor in ready mode.
    readyCell: (target?: Element | null) => target?.matches('.worksheet-grid[data-entry-mode="ready"] .worksheet-cell-input'),
    get drafting() { return !!shared.grid?.hasDraft() },
    changeMode(edit: boolean) {
      if (shared.grid?.hasDraft()) return false;
      if (!edit) search.close();
      shared.grid?.remember();
      return true;
    },
    leave() {
      if (shared.document?.mode !== 'edit') return false;
      shared.grid?.remember();
      return true;
    },
  };
}
