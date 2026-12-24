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
import { installWindowStyles } from '@mokrew/document/ui/child-window-styles';
import { element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type SlideAudience = { window: Window; root: HTMLElement };

export async function selectSlideAudience(app: Workbench, anchor: HTMLElement, open: (audience: SlideAudience) => void,
  context: { valid: () => boolean; restoreFocus: () => void }, preferredDisplay?: string): Promise<void> {
  const bridge = window.mokrew;
  if (!bridge?.presentationDisplays) return;
  const displays = await bridge.presentationDisplays();
  if (!anchor.isConnected || !context.valid() || !displays.length) return;
  app.form(anchor, [{ id: 'display', label: officeLabel(app, ['放映屏幕', 'Audience display']),
    value: String(displays.find(d => String(d.id) === preferredDisplay)?.id ?? displays.find(display => !display.current)?.id ?? itemAt(displays, 0).id),
    options: displays.map((display, index) => ({ value: String(display.id),
      label: `${display.label || officeLabel(app, ['屏幕', 'Display']) + ' ' + (index + 1)} · ${display.width} × ${display.height}` })),
  }], async ({ display }) => {
    if (!context.valid()) return;
    const available = await bridge.presentationDisplays();
    if (!context.valid()) return;
    if (!available.some(d => String(d.id) === display)) throw new Error(officeLabel(app,
      ['放映屏幕已断开，请重新选择。', 'The display was disconnected. Select a display again.']));
    const frameName = await bridge.presentationWindow(Number(display));
    if (!context.valid()) return;
    const child = window.open('about:blank', frameName);
    if (!child) throw new Error(officeLabel(app, ['无法打开所选屏幕的放映画面', 'Could not open the selected audience display']));
    child.document.title = officeLabel(app, ['mokrew 放映', 'mokrew Slide Show']);
    child.document.documentElement.lang = document.documentElement.lang;
    child.document.documentElement.className = document.documentElement.className;
    const loaded = await installWindowStyles(document, child, 'pptx');
    if (child.closed) return;
    if (!loaded || !context.valid()) {
      child.close();
      if (!loaded) throw new Error(officeLabel(app, ['放映屏幕样式加载失败', 'Could not load audience display styles']));
      return;
    }
    for (const font of document.fonts) child.document.fonts.add(font);
    const root = child.document.createElement('main');
    root.className = 'office-slideshow office-slideshow-audience';
    root.setAttribute('open', '');
    root.setAttribute('aria-label', child.document.title);
    child.document.body.append(root);
    child.document.body.classList.add('office-slideshow-audience-body');
    try { open({ window: child, root }) } catch (error) { child.close(); throw error }
  }, undefined, undefined, { label: officeLabel(app, ['放映屏幕', 'Audience display']), restoreFocus: context.restoreFocus });
}

export function mountSlidePresenter(app: Workbench) {
  const root = element('section', 'office-slide-presenter');
  const section = (kind: string, chinese: string, english: string) => {
    const section = element('section', 'office-presenter-' + kind);
    const heading = element('h2', '', officeLabel(app, [chinese, english]));
    const body = element('div', 'office-presenter-preview');
    section.append(heading, body);
    root.append(section);
    return body;
  };
  const current = section('current', '当前幻灯片', 'Current slide');
  const next = section('next', '下一张幻灯片', 'Next slide');
  const notes = section('notes', '演讲者备注', 'Presenter notes');
  const timer = element('time', 'office-presenter-timer');
  timer.setAttribute('aria-label', officeLabel(app, ['放映耗时', 'Elapsed presentation time']));
  root.append(timer);
  const beganAt = performance.now();
  const update = () => {
    const seconds = Math.floor((performance.now() - beganAt) / 1000);
    timer.dateTime = `PT${seconds}S`;
    timer.textContent = [Math.floor(seconds / 3600), Math.floor(seconds / 60) % 60, seconds % 60].map(value => String(value).padStart(2, '0')).join(':');
  };
  update();
  const clock = window.setInterval(update, 250);
  return { root, timer, set(active: HTMLElement, following: HTMLElement | undefined, narration: string) {
    current.replaceChildren(active);
    next.replaceChildren(following ?? element('p', 'muted', officeLabel(app, ['已是最后一张', 'Last slide'])));
    notes.replaceChildren(element('p', '', narration));
  }, dispose() { window.clearInterval(clock) } };
}
