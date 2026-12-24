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
import { ComposerReferences } from '@mokrew/workbench/composer-references';
import type { ReferenceCandidate, ReferenceContext } from '@mokrew/workbench/composer-references';
import { button, element, icon, resourceIcon } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

let nextList = 0;

function caretRect(textarea: HTMLTextAreaElement): DOMRect | undefined {
  if (!textarea.isConnected || !textarea.getClientRects().length) return undefined;
  const bounds = textarea.getBoundingClientRect();
  const style = getComputedStyle(textarea);
  const mirror = element('div');
  mirror.style.cssText = 'position:fixed;top:0;left:0;visibility:hidden;pointer-events:none;box-sizing:border-box;white-space:pre-wrap;overflow-wrap:break-word';
  Object.assign(mirror.style, { width: textarea.offsetWidth + 'px', font: style.font, letterSpacing: style.letterSpacing,
    tabSize: style.tabSize, padding: style.padding, border: style.border, direction: style.direction });
  const marker = element('span', '', '\u200b');
  mirror.append(textarea.value.slice(0, textarea.selectionStart), marker, textarea.value.slice(textarea.selectionStart));
  document.body.append(mirror);
  const measured = marker.getBoundingClientRect();
  mirror.remove();
  const x = Math.max(bounds.left, Math.min(bounds.right - 1, bounds.left + measured.left - textarea.scrollLeft));
  const height = Math.max(1, Math.min(measured.height, bounds.height));
  const y = Math.max(bounds.top, Math.min(bounds.bottom - height, bounds.top + measured.top - textarea.scrollTop));
  return new DOMRect(x, y, 1, height);
}

export function composerReferenceMenu(app: Workbench, textarea: HTMLTextAreaElement,
  context: () => ReferenceContext, enabled: () => boolean, change: (item: ReferenceCandidate['value'], text: string) => Promise<boolean>) {
  const panel = element('div', 'menu menu--session composer-reference-menu');
  const header = element('div', 'composer-reference-header');
  const title = element('span');
  const scope = button('', () => references.toggleScope(), undefined, 'composer-reference-scope');
  scope.tabIndex = -1;
  header.append(title, scope);
  const rows = element('div', 'composer-reference-rows');
  rows.id = `composer-reference-list-${++nextList}`;
  rows.setAttribute('role', 'listbox');
  const status = element('div', 'menu-label composer-reference-status');
  status.setAttribute('role', 'status');
  panel.append(header, rows, status);
  panel.addEventListener('pointerdown', event => event.preventDefault());
  textarea.setAttribute('aria-autocomplete', 'list');
  textarea.setAttribute('aria-haspopup', 'listbox');
  let disposePopup: (() => void) | undefined;
  let previousItems: ReferenceCandidate[] | undefined;
  let composing = false;
  const references = new ComposerReferences((action, input, signal) => app.api(action, input, signal), render);

  function hide(): void {
    const dismiss = disposePopup;
    disposePopup = undefined;
    dismiss?.();
    textarea.removeAttribute('aria-controls');
    textarea.removeAttribute('aria-activedescendant');
  }
  function choose(item?: ReferenceCandidate): void {
    if (!enabled()) return;
    const result = references.take(item);
    if (!result) return;
    app.act(async () => {
      if (!await change(result.reference, result.text) || !textarea.isConnected) return;
      textarea.focus({ preventScroll: true });
      textarea.setSelectionRange(result.caret, result.caret);
    });
  }
  function render(): void {
    const trigger = references.trigger;
    if (!trigger || !enabled()) { hide(); return }
    title.textContent = app.tr(trigger.kind === 'directive' ? 'directive'
      : trigger.kind === 'skill' ? 'chooseSkillReference' : trigger.kind === 'file' ? 'referenceFiles' : 'referenceDirectory');
    rows.setAttribute('aria-label', title.textContent);
    scope.hidden = trigger.kind === 'skill' || trigger.kind === 'directive';
    const scopeLabel = app.tr(references.shownScope === 'global' ? 'referenceGlobalScope' : 'referenceWorkspaceScope');
    scope.disabled = !references.canSwitchScope;
    scope.textContent = scopeLabel + (scope.disabled ? '' : ' ⇄');
    scope.setAttribute('aria-label', scopeLabel + (scope.disabled ? '' : ' · Ctrl+G'));
    if (previousItems !== references.items) {
      previousItems = references.items;
      const session = trigger.kind === 'directive' && context().session;
      const existingGoal = session && app.session(session)?.goal;
      rows.replaceChildren(...references.items.map((item, index) => {
        const detail = existingGoal ? app.tr('goalExisting') : item.detail;
        const row = button(detail ? `${item.name} · ${detail}` : item.name, () => choose(item));
        row.id = `${rows.id}-${index}`;
        row.tabIndex = -1;
        row.setAttribute('role', 'option');
        if (item.value.kind === 'directive') row.dataset.directive = item.id;
        else if (item.value.kind === 'skill') row.dataset.skillReference = item.id;
        else row.dataset.referencePath = item.id;
        row.replaceChildren(trigger.kind === 'directive' ? icon('target')
          : trigger.kind === 'skill' ? icon('book-open') : trigger.kind === 'directory' ? icon('folder') : resourceIcon(item.name),
          element('span', 'composer-reference-name', item.name), element('span', 'composer-reference-detail', detail));
        return row;
      }));
      rows.scrollTop = 0;
    }
    for (const [index, row] of Array.from(rows.children).entries()) row.setAttribute('aria-selected', String(index === references.selection));
    status.textContent = references.pending ? app.tr('referenceSearching') : references.error ? app.tr('referenceSearchFailed')
      : references.limited ? app.tr('referenceLimited') : references.items.length ? '' : app.tr('none');
    status.hidden = !status.textContent;
    const selected = rows.children[references.selection];
    textarea.setAttribute('aria-controls', rows.id);
    if (selected) {
      textarea.setAttribute('aria-activedescendant', selected.id);
      const { top, bottom } = selected.getBoundingClientRect();
      const viewport = rows.getBoundingClientRect();
      if (top < viewport.top) rows.scrollTop -= viewport.top - top;
      if (bottom > viewport.bottom) rows.scrollTop += bottom - viewport.bottom;
    } else textarea.removeAttribute('aria-activedescendant');
    if (!disposePopup) disposePopup = app.popups.toolbar(() => caretRect(textarea), panel, () => {
      if (!disposePopup) return;
      disposePopup = undefined;
      references.close(true);
    }, textarea);
  }

  function update(): void {
    if (composing || document.activeElement !== textarea || !enabled()) { references.close(); return }
    references.update(textarea.value, textarea.selectionStart, textarea.selectionEnd, context());
  }
  textarea.addEventListener('compositionstart', () => { composing = true; references.close() });
  textarea.addEventListener('compositionend', () => { composing = false; update() });
  textarea.addEventListener('select', update);
  textarea.addEventListener('click', update);
  textarea.addEventListener('keyup', event => {
    if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) update();
  });
  textarea.addEventListener('blur', () => references.close(true));

  return { update, close: () => references.close(), key(event: KeyboardEvent): boolean {
    if (composing || event.isComposing || event.keyCode === 229 || !references.trigger) return false;
    const delta = new Map([['ArrowDown', 1], ['ArrowUp', -1], ['PageDown', 6], ['PageUp', -6]]).get(event.key);
    if (delta !== undefined && !event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey) references.move(delta);
    else if (event.ctrlKey && event.key.toLowerCase() === 'g' && references.canSwitchScope) references.toggleScope();
    else if (event.key === 'Escape') references.close(true);
    else if (event.key === 'Enter' && !event.shiftKey || event.key === 'Tab' && !event.shiftKey && references.items.length) choose();
    else return false;
    event.preventDefault();
    return true;
  } };
}
