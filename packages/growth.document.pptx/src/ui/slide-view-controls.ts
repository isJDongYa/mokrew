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
import type { SlideCommand } from './slide-command.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element, updateIconButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { object as obj, records as list, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import { mountSlideNavigationWidth } from './slide-navigation.js';
import { slideReadingText } from './slide-review.js';
import type { SlideRoute } from './slide-player.js';
import type { createSlideSearch } from './slide-search.js';

type ViewPanes = {
  host: HTMLElement; workspace: HTMLElement; center: HTMLElement; documentRoot: HTMLElement;
  navigation: HTMLElement; notes: HTMLElement; reading: HTMLElement; findField: HTMLElement;
  find: HTMLInputElement; signal: AbortSignal;
};

type ViewActions = {
  currentSlide(): Fields;
  search: ReturnType<typeof createSlideSearch>;
  printDocument(): Promise<void>;
  saveCurrentAs(): void;
  comments(): void;
  presentSlides(route: SlideRoute): void;
  showSlideSorter(): void;
  showSlideCompanion(): void;
};

// The same controls move between the reader, the editor footer and their
// overflow panels. Close the panel before changing their owning container.
export function createSlideViewControls(app: Workbench, view: OfficeView<SlideCommand>, panes: ViewPanes, actions: ViewActions) {
  const { host, workspace, center, documentRoot, navigation, notes, reading, findField, find, signal } = panes;
  const { currentSlide, search, printDocument, saveCurrentAs, comments, presentSlides,
    showSlideSorter, showSlideCompanion } = actions;
  const { toggle, pageTools } = view;
  const local = (caption: Caption) => officeLabel(app, caption);
  const resizeNavigation = mountSlideNavigationWidth(app, workspace, navigation, signal);
  const slideZoomTools = element('div', 'office-slide-view-zoom');
  const slideStatusTools = element('div', 'slide-status-tools office-page-tools');
  slideStatusTools.hidden = true;
  const slidePrintButton = button(app.tr('printPreview'), () => app.act(() => printDocument()), 'printer');
  const presentationFind = button(local(['全稿查找', 'Find in presentation']), () => {
    const anchor = presentationFind;
    if (find.value.trim()) app.act(() => search.show(anchor, find.value.trim()));
    else search.prompt(anchor, find);
  }, 'list-filter');
  function copySlideReadingOrder(): void {
    const value = slideReadingText(currentSlide());
    if (value) app.act(() => navigator.clipboard.writeText(value));
  }
  const slideNavigation = button(local(['幻灯片导航', 'Slide navigation']), () => toggle('navigation'), 'panel-left');
  const slideNotesButton = button(local(['显示讲者备注', 'Show speaker notes']), () => toggle('notes'), 'notebook-pen');
  slideNotesButton.setAttribute('aria-controls', notes.id);
  const slideProtectedCopy = button(local(['另存受保护副本', 'Save protected copy as']), saveCurrentAs, 'save-all');
  const slideCopyReads = button(local(['按阅读顺序复制', 'Copy in reading order']), copySlideReadingOrder, 'copy');
  const slideStatusSorter = button(local(['幻灯片浏览', 'Slide sorter']), showSlideSorter, 'layout-grid');
  const slideStatusStart = button(local(['放映起点', 'Start show options']), () =>
    app.popups.menu(slideStatusStart, [
      { label: local(['从头放映', 'From beginning']), icon: 'play', run: () => presentSlides('beginning') },
      { label: local(['从当前页放映', 'From current slide']), icon: 'presentation', run: () => presentSlides('current') },
    ]), 'chevron-down');
  slideStatusStart.setAttribute('aria-haspopup', 'menu');
  const slideReadPresent = button(local(['从当前页放映', 'From current slide']), () => presentSlides('current'), 'presentation');
  slideReadPresent.setAttribute('aria-keyshortcuts','Shift+F5');
  const slideReviewButton = button(local(['批注窗格', 'Comments pane']), comments, 'message-square');
  const slideFullScreen = button(local(['全屏阅读', 'Full-screen reading']), () => app.act(async () => {
    if (host.ownerDocument.fullscreenElement === host) await host.ownerDocument.exitFullscreen();
    else await host.requestFullscreen();
  }), 'maximize');
  host.ownerDocument.addEventListener('fullscreenchange', () => {
    const active = host.ownerDocument.fullscreenElement === host;
    updateIconButton(slideFullScreen, local(active ? ['退出全屏阅读', 'Exit full-screen reading'] : ['全屏阅读', 'Full-screen reading']),
      active ? 'minimize' : 'maximize');
    slideFullScreen.setAttribute('aria-pressed', String(active));
  }, { signal });
  slideFullScreen.setAttribute('aria-pressed', 'false');
  const slideExtraView = button(local(['打开第二视图', 'Open second view']), showSlideCompanion, 'columns-2');
  const slideReadOptions = element('div', 'slide-view-options');
  const slideReadActions = element('div', 'slide-reader-actions');
  const slideReadPageView = element('div', 'slide-page-view');
  const slideEditPageView = element('div', 'slide-page-view');
  slideReadOptions.append(slideReadActions, slideReadPageView);
  let closeSlideViewOptions: (() => void) | undefined;
  function slideViewMenu(options: HTMLElement, caption: Caption, className: string): HTMLButtonElement {
    const title = local(caption);
    const trigger = button(title, () => {
      const home = trigger.parentElement;
      const panel = element('div', 'menu slide-view-overflow');
      panel.setAttribute('role', 'dialog');
      panel.setAttribute('aria-label', title);
      panel.append(options);
      trigger.setAttribute('aria-expanded', 'true');
      closeSlideViewOptions = app.popups.open(trigger, panel, true, false, 'bottom', () => {
        closeSlideViewOptions = undefined;
        trigger.setAttribute('aria-expanded', 'false');
        if (trigger.parentElement === home) home?.insertBefore(options, trigger);
      });
    }, 'ellipsis', className);
    trigger.setAttribute('aria-haspopup', 'dialog');
    trigger.setAttribute('aria-expanded', 'false');
    return trigger;
  }
  const slideReadMore = slideViewMenu(slideReadOptions, ['更多阅读工具', 'More reading tools'], 'slide-reader-more');
  const slideEditMore = slideViewMenu(slideEditPageView, ['页面与缩放', 'Page view and zoom'], 'slide-status-more');
  slideReadActions.addEventListener('click', () => closeSlideViewOptions?.());

  function mode(editable: boolean, snapshot: Fields) {
    closeSlideViewOptions?.();
    slideStatusTools.hidden = !editable;
    if (editable) return;
    const slides = list(obj(snapshot.presentation).slides);
    slideReadActions.replaceChildren(slideNotesButton, slideCopyReads, slideReadPresent, slidePrintButton, slideFullScreen, slideExtraView,
      ...(snapshot.modificationProtection ? [slideProtectedCopy] : []),
      ...(slides.some(item => list(item.comments).length || list(item.modernComments).length) ? [slideReviewButton] : []));
    reading.replaceChildren(findField, presentationFind, slideNavigation, pageTools, slideReadOptions, slideReadMore);
  }
  function reset(keepFooter: boolean) {
    closeSlideViewOptions?.();
    slideReadPageView.replaceChildren();
    // Keep the footer sized while the viewport restores its scroll position.
    if (!keepFooter) {
      slideEditPageView.replaceChildren();
      slideStatusTools.replaceChildren();
    }
  }
  function attachPages(editable: boolean, select: HTMLSelectElement) {
    pageTools.append(select);
    const slidePageView = pageTools.querySelectorAll('.page-mode-controls, .slide-zoom-controls');
    if (editable) {
      slideEditPageView.replaceChildren(...slidePageView);
      slideStatusTools.replaceChildren(...pageTools.querySelectorAll(':scope > .page-controls'), slideNotesButton, slideReviewButton,
        slideStatusSorter, slideReadPresent, slideStatusStart, slideEditPageView, slideEditMore);
    } else slideReadPageView.append(...slidePageView, select);
  }
  function sync(master: boolean, reviewing: boolean) {
    notes.hidden = master || !view.show('notes');
    resizeNavigation(!master && !navigation.hidden);
    slideNavigation.setAttribute('aria-pressed', String(!navigation.hidden));
    slideNotesButton.setAttribute('aria-pressed', String(!notes.hidden));
    slideNotesButton.setAttribute('aria-expanded', String(!notes.hidden));
    slideReviewButton.setAttribute('aria-pressed', String(reviewing));
  }
  function restoreFocus(area: 'navigation' | 'properties') {
    (area === 'navigation' ? slideNavigation : slideReviewButton).focus({ preventScroll: true });
  }

  return {
    status: slideStatusTools, zoomTools: slideZoomTools, mode, sync, restoreFocus,
    reset, attachPages, copyReadingOrder: copySlideReadingOrder,
    dismiss: () => closeSlideViewOptions?.(),
    currentView() {
      const zoom = slideStatusTools.querySelector<HTMLInputElement>('.slide-zoom-slider');
      const percent = (size:number, total:number) => Math.round(10000 * size / total) / 100;
      return {
        ...(zoom ? {zoomPercent:zoom.valueAsNumber} : {}),
        paneLayout: {
          verticalSplitter:navigation.hidden ? 'minimized' : 'restored',
          horizontalSplitter:notes.hidden ? 'minimized' : 'restored',
          ...(!navigation.hidden && workspace.clientWidth ? {left:percent(navigation.offsetWidth,workspace.clientWidth)} : {}),
          ...(!notes.hidden && center.clientHeight ? {top:percent(documentRoot.offsetHeight,center.clientHeight)} : {}),
        },
      };
    },
  };
}
