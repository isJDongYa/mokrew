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
import { element } from '@mokrew/workbench/ui/elements';

// The two native buttons remain independent Tab stops, even when a group
// moves to the compact ribbon. Never activate a disabled half via its sibling.
export function wordSplitButton(main: HTMLButtonElement, arrow: HTMLButtonElement, className = 'word-command-split') {
  const group = element('div', className);
  group.setAttribute('role', 'group');
  group.setAttribute('aria-label', main.getAttribute('aria-label') ?? '');
  arrow.dataset.wordSplitArrow = '';
  if (!arrow.hasAttribute('aria-haspopup')) arrow.setAttribute('aria-haspopup', 'dialog');
  arrow.setAttribute('aria-expanded', 'false');
  group.append(main, arrow);
  group.addEventListener('keydown', event => {
    if (event.isComposing || event.defaultPrevented || event.metaKey || event.ctrlKey || event.shiftKey) return;
    const target = event.target;
    if (target !== main && target !== arrow) return;
    const open = event.key === 'ArrowDown';
    const next = open || event.key === 'ArrowRight' && !event.altKey ? arrow
      : event.key === 'ArrowLeft' && !event.altKey ? main : undefined;
    if (!next || next.disabled || !next.getClientRects().length) return;
    event.preventDefault();
    event.stopPropagation();
    next.focus({ preventScroll: true });
    if (open) next.click();
  });
  return group;
}
