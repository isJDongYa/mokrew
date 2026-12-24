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
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function mountSlideStyleGallery(app: Workbench, panel: HTMLElement, grid: HTMLElement, cards: readonly HTMLButtonElement[],
  compactCount = cards.length, mixed = false): void {
  grid.classList.add('office-slide-style-gallery');
  grid.tabIndex = -1;
  if (mixed) {
    const status = element('div', 'office-slide-gallery-mixed', officeLabel(app, ['选中项的样式不同', 'Selected items have mixed styles']));
    status.setAttribute('role', 'status');
    panel.append(status);
  }
  grid.append(...cards);
  panel.append(grid);
  if (cards.length <= compactCount) return;
  const more = button('', () => expand(more.getAttribute('aria-expanded') !== 'true'), 'chevron-down', 'office-slide-gallery-more');
  const expand = (open: boolean) => {
    cards.forEach((card,index) => {
      card.hidden = !open && index >= compactCount && card.getAttribute('aria-current') !== 'true'
        && card.getAttribute('aria-pressed') !== 'true';
    });
    const title = officeLabel(app, open ? ['收起更多样式', 'Show fewer styles'] : ['展开更多样式', 'Show more styles']);
    more.setAttribute('aria-label', title);
    more.setAttribute('aria-expanded', String(open));
    more.replaceChildren(icon(open ? 'chevron-up' : 'chevron-down'), element('span', '', title));
    if (!open) grid.scrollTop = 0;
  };
  expand(false);
  panel.append(more);
}

export function slideStyleThumbnail(frame: HTMLElement, render: () => void): void {
  frame.classList.add('office-slide-style-thumbnail');
  frame.dataset.slideStyleLoading = '';
  window.requestIdleCallback(() => {
    if (!frame.isConnected) return;
    render();
    delete frame.dataset.slideStyleLoading;
  }, { timeout: 140 });
}
