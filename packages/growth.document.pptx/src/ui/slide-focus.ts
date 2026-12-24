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
import { itemAt } from '@mokrew/contracts/field-values';
import type { SlidePanelState } from './slide-editor-host.js';

type SlideFocusHost = {
  panel: HTMLElement;
  navigation: HTMLElement;
  navContent: HTMLElement;
  documentRoot: HTMLElement;
  notes: HTMLElement;
  properties: HTMLElement;
  inspector: HTMLElement;
  ribbon: HTMLElement;
  reading: HTMLElement;
  signal: AbortSignal;
  panes: SlidePanelState;
  currentSlideSurface(): HTMLElement | null;
  focusCurrentSlide(surface: HTMLElement): void;
  scheduleRibbon(): void;
};

export function mountSlideFocus(host: SlideFocusHost) {
  const { panel, navigation, navContent, documentRoot, notes, properties, inspector, ribbon, reading,
    signal, currentSlideSurface, focusCurrentSlide, scheduleRibbon } = host;
  let slideClipboardThumbnail: string | undefined;
  const recentSlideFocus = new WeakMap<HTMLElement, HTMLElement>();
  const slideFocusAreas = [navigation, documentRoot, notes, properties, ribbon, reading];
  panel.addEventListener('focusin', event => {
    if (!(event.target instanceof HTMLElement)) return;
    const target = event.target;
    const area = slideFocusAreas.find(scope => scope.contains(target));
    if (area) recentSlideFocus.set(area, target);
    if (ribbon.contains(target)) return;
    const next = navContent.contains(target) ? target.dataset.slideId : undefined;
    const changedTarget = Boolean(next) !== Boolean(slideClipboardThumbnail);
    slideClipboardThumbnail = next;
    if (changedTarget) scheduleRibbon();
  }, { signal });
  panel.addEventListener('keydown', event => {
    if (event.key !== 'F6' || event.defaultPrevented || event.isComposing
      || event.ctrlKey || event.metaKey || event.altKey || !(event.target instanceof HTMLElement)) return;
    const visible = (node: HTMLElement | undefined | null) => Boolean(node?.isConnected
      && !node.matches(':disabled') && !node.closest('[hidden], [inert]') && node.getClientRects().length);
    const activePage = host.panes.master ? documentRoot.querySelector<HTMLElement>('.office-master-paper') : currentSlideSurface();
    const usable = (area: HTMLElement, selector: string) => [...area.querySelectorAll<HTMLElement>(selector)].find(visible);
    const regions = [
      { area: navigation, control: usable(navigation, '[data-slide-number][aria-current="page"], [data-master-part][aria-current="page"], .office-nav-item[tabindex="0"]') },
      { area: documentRoot, control: activePage },
      { area: notes, control: usable(notes, 'textarea') },
      { area: properties, control: usable(inspector, 'input,textarea,button,select') ?? usable(properties, 'button') },
      { area: ribbon.hidden ? reading : ribbon, control: ribbon.hidden ? usable(reading, 'button')
        : usable(ribbon, '[role=tab][aria-selected="true"]') ?? usable(ribbon, 'button') },
    ].filter(region => visible(region.control));
    if (regions.length < 2) return;
    const target = event.target;
    const index = regions.findIndex(({ area }) => area.contains(target));
    const origin = regions[index];
    if (origin) recentSlideFocus.set(origin.area, target);
    const step = event.shiftKey ? -1 : 1;
    const destination = itemAt(regions, index < 0 ? event.shiftKey ? regions.length - 1 : 0
      : (index + step + regions.length) % regions.length);
    const prior = recentSlideFocus.get(destination.area);
    const label = prior?.getAttribute('aria-label');
    const remembered = !prior || visible(prior) || !label || destination.area === documentRoot ? prior
      : usable(destination.area, prior.localName + '[aria-label="' + CSS.escape(label) + '"]');
    event.preventDefault();
    event.stopPropagation();
    if (event.repeat) return;
    if (remembered && visible(remembered) && (destination.area !== documentRoot || activePage?.contains(remembered))) {
      remembered.focus({ preventScroll: true });
    } else if (destination.area === documentRoot && activePage) {
      if (!activePage.hasAttribute('tabindex')) activePage.tabIndex = -1;
      focusCurrentSlide(activePage);
    } else destination.control?.focus({ preventScroll: true });
  }, { capture: true, signal });

  function focusedSlideThumbnail(): string | undefined {
    const focused = panel.ownerDocument.activeElement;
    return focused instanceof HTMLElement && navContent.contains(focused) ? focused.dataset.slideId : undefined;
  }
  function clipboardSlideThumbnail(): string | undefined {
    const focused = panel.ownerDocument.activeElement;
    return focusedSlideThumbnail() ?? (ribbon.contains(focused) ? slideClipboardThumbnail : undefined);
  }

  return { focusedSlideThumbnail, clipboardSlideThumbnail };
}
