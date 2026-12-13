import { button, element, field, input, textButton } from './dom.js';
import { officeLabel, stringValue, type Caption, type Fields, type OfficeTools } from './office-ribbon.js';
import type { Workbench } from './web.js';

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

export function openSlideCountdown(app: Workbench, parent: AbortSignal, start: () => void) {
  if (parent.aborted) return;
  const local = (label: Caption) => officeLabel(app, label);
  const dialog = element('dialog', 'office-slide-countdown');
  const label = local(['放映倒计时', 'Slide show countdown']);
  dialog.setAttribute('aria-label', label);
  const form = element('form');
  const caption = local(['倒计时（秒）', 'Countdown (seconds)']);
  const seconds = input(caption, '5', 'number');
  seconds.min = '1'; seconds.max = '3600'; seconds.required = true;
  const setup = field(caption, seconds);
  const output = element('output');
  output.hidden = true;
  const go = textButton(local(['开始倒计时', 'Start countdown']), () => {}, 'timer', 'primary-button');
  go.type = 'submit';
  const cancel = button(app.tr('cancel'), () => dialog.close(), 'x');
  const row = element('div', 'office-row');
  row.append(cancel, go);
  form.append(element('strong', '', label), setup, output, row);
  dialog.append(form);
  let timer: number | undefined;
  const close = () => { window.clearInterval(timer); dialog.close(); dialog.remove() };
  parent.addEventListener('abort', close, { once: true });
  dialog.addEventListener('close', () => { parent.removeEventListener('abort', close); close() }, { once: true });
  form.onsubmit = event => {
    event.preventDefault();
    if (timer !== undefined) return;
    const deadline = performance.now() + seconds.valueAsNumber * 1000;
    go.hidden = setup.hidden = true;
    output.hidden = false;
    cancel.focus();
    const tick = () => {
      if (!dialog.open || parent.aborted) return;
      const left = Math.ceil((deadline - performance.now()) / 1000);
      if (left > 0) output.value = String(left);
      else { close(); start() }
    };
    timer = window.setInterval(tick, 100);
    tick();
  };
  document.body.append(dialog);
  dialog.showModal();
  seconds.select();
}

export function slideCustomShows(tools: OfficeTools, shows: Fields[], slides: Fields[], page: number,
  parse: (source: string | undefined) => string[], play: (ids: string[]) => void) {
  const edit = (anchor: HTMLElement, show?: Fields) => tools.app.form(anchor, [
    { id: 'name', label: tools.label(['名称', 'Name']), value: stringValue(show?.name) },
    { id: 'pages', label: tools.label(['页号（逗号分隔）', 'Slides (comma-separated)']),
      value: Array.isArray(show?.slideIds) ? show.slideIds.map(id => slides.findIndex(p => p.id === id) + 1).filter(Boolean).join(', ') : String(page) },
  ], values => tools.dispatch({ kind: show ? 'presentation.updateCustomShow' : 'presentation.addCustomShow',
    ...(show ? { customShowId: show.id } : {}), name: values.name?.trim(), slideIds: parse(values.pages) }));
  const create = tools.action(['新建放映方案', 'New custom show'], 'list-video', anchor => edit(anchor), { disabled: !slides.length });
  const update = tools.action(['编辑放映方案', 'Edit custom show'], 'list-ordered', anchor => {
    tools.app.popups.menu(anchor, shows.map(show => ({ label: stringValue(show.name), run: () => edit(anchor, show) })));
  }, { disabled: !shows.length });
  const run = (show: Fields) => play(Array.isArray(show.slideIds) ? show.slideIds.map(stringValue) : []);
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
