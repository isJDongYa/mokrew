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
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { isList, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function slideDisplayPicker(app: Workbench, signal: AbortSignal) {
  const control = element('select', 'office-slide-display');
  const local = (label: Caption) => officeLabel(app, label);
  control.setAttribute('aria-label', local(['放映屏幕', 'Audience display']));
  let previous: string | undefined;
  let current = '';
  let refreshing = false;
  const refresh = async () => {
    if (refreshing || signal.aborted) return;
    refreshing = true;
    try {
      const displays = await window.mokrew?.presentationDisplays?.().catch(() => []) ?? [];
      if (signal.aborted) return;
      const state = JSON.stringify(displays);
      if (previous === state) return;
      previous = state;
      control.replaceChildren();
      for (const [i, display] of displays.entries()) {
        const label = display.label || local(['屏幕', 'Display']) + ' ' + (i + 1);
        control.append(new Option(label + ' · ' + display.width + ' × ' + display.height
          + (display.current ? local(['（当前）', ' (current)']) : ''), String(display.id)));
      }
      if (!displays.length) control.append(new Option(local(['当前屏幕', 'Current display']), ''));
      if (!displays.some(d => String(d.id) === current)) current = String(displays.find(d => !d.current)?.id ?? displays[0]?.id ?? '');
      control.value = current;
      control.title = control.selectedOptions[0]?.text ?? '';
      control.disabled = displays.length < 2;
    } finally { refreshing = false }
  };
  control.onchange = () => { current = control.value; control.title = control.selectedOptions[0]?.text ?? '' };
  let timer: number | undefined;
  const observer = new IntersectionObserver(entries => {
    window.clearInterval(timer);
    if (!entries.at(-1)?.isIntersecting || signal.aborted) return;
    void refresh();
    timer = window.setInterval(() => void refresh(), 2000);
  });
  observer.observe(control);
  signal.addEventListener('abort', () => { observer.disconnect(); window.clearInterval(timer) }, { once: true });
  return control;
}

export function slideCustomShows(tools: OfficeTools<SlideCommand>, shows: Fields[], slides: Fields[], page: number,
  parse: (source: string | undefined) => string[], play: (ids: string[]) => void) {
  const edit = (anchor: HTMLElement, show?: Fields) => tools.app.form(anchor, [
    { id: 'name', label: tools.label(['名称', 'Name']), value: stringValue(show?.name) },
    { id: 'pages', label: tools.label(['页号（逗号分隔）', 'Slides (comma-separated)']),
      value: isList(show?.slideIds) ? show.slideIds.map(id => slides.findIndex(p => p.id === id) + 1).filter(Boolean).join(', ') : String(page) },
  ], values => tools.dispatch({ kind: show ? 'presentation.updateCustomShow' : 'presentation.addCustomShow',
    ...(show ? { customShowId: stringValue(show.id) } : {}), name: values.name?.trim() ?? '', slideIds: parse(values.pages) }));
  const create = tools.action(['新建放映方案', 'New custom show'], 'list-video', anchor => edit(anchor), { disabled: !slides.length });
  const update = tools.action(['编辑放映方案', 'Edit custom show'], 'list-ordered', anchor => {
    tools.app.popups.menu(anchor, shows.map(show => ({ label: stringValue(show.name), run: () => edit(anchor, show) })));
  }, { disabled: !shows.length });
  const run = (show: Fields) => play(isList(show.slideIds) ? show.slideIds.map(stringValue) : []);
  const launch = tools.menu(['放映指定方案', 'Play custom show'], 'list-video',
    shows.map(show => ({ label: stringValue(show.name), run: () => run(show) })));
  const menu = tools.action(['自定义放映', 'Custom slide show'], 'list-video', anchor => {
    tools.app.popups.menu(anchor, [
      { label: tools.label(['新建放映方案', 'New custom show']), icon: 'plus', run: () => edit(anchor) },
      ...shows.flatMap(show => [
        { label: tools.label(['放映 · ', 'Play · ']) + stringValue(show.name), icon: 'play', run: () => run(show) },
        { label: tools.label(['编辑 · ', 'Edit · ']) + stringValue(show.name), icon: 'pencil', run: () => edit(anchor, show) },
      ]),
    ]);
  }, { disabled: !slides.length });
  menu.setAttribute('aria-haspopup', 'menu');
  return { menu, advanced: tools.group(['放映方案', 'Custom shows'], launch, create, update) };
}

// The audience canvas keeps its full size as controls fade. Browsing,
// recording and rehearsing retain the persistent controls beneath the stage.
export function mountSlideshowChrome(dialog:HTMLDialogElement, controls:HTMLElement) {
  if (dialog.dataset.showMode==='kiosk') {
    controls.hidden=true;
    dialog.addEventListener('contextmenu',event=>{ event.preventDefault();event.stopImmediatePropagation() },true);
    return ()=>{};
  }
  if (dialog.dataset.showMode!=='present') return ()=>{};
  let idle:number|undefined;
  const reveal=(event?:Event)=>{
    window.clearTimeout(idle);
    controls.classList.remove('is-idle');
    if (event instanceof PointerEvent) {
      // The first move over a hidden bar hits the stage. Keep it interactive
      // even when the system cursor stays still after that one movement.
      const box=controls.getBoundingClientRect();
      if (event.clientX>=box.left && event.clientX<=box.right && event.clientY>=box.top && event.clientY<=box.bottom) return;
    }
    idle=window.setTimeout(()=>controls.classList.add('is-idle'),2200);
  };
  dialog.addEventListener('pointermove',reveal);
  controls.addEventListener('focusin',reveal);
  reveal();
  return ()=>window.clearTimeout(idle);
}
