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
import { omitUndefined, object, isList } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Fields = Record<string, unknown>;
type Direction = -1 | 1;
type Layers = Record<string, boolean>;
type Position = { page: number; node?: Fields; transition?: Fields };
type PresentationOptions = {
  page: number;
  count: number;
  signal: AbortSignal;
  read: (page: number, signal: AbortSignal, layers?: Layers) => Promise<HTMLCanvasElement>;
  settings: (page: number) => Fields;
  layers: Layers;
  radioGroups: string[][];
  closed: () => void;
};

export const pdfTransitionChoices = [
  ['R', ['直接切换', 'Replace']], ['Fade', ['淡化', 'Fade']], ['Wipe', ['擦除', 'Wipe']],
  ['Push', ['推进', 'Push']], ['Cover', ['覆盖', 'Cover']], ['Uncover', ['揭开', 'Uncover']],
  ['Split', ['分割', 'Split']], ['Box', ['盒状', 'Box']],
] as const;

const seconds = (value: unknown): number | undefined => typeof value === 'number' && Number.isFinite(value) && value >= 0 ? value : undefined;
const fields = object;
const records = (value: unknown): Fields[] => isList(value) ? value.map(fields) : [];

export function startPdfPresentation(app: Workbench, options: PresentationOptions): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  const overlay = element('div', 'pdf-presentation');
  overlay.role = 'dialog';
  overlay.setAttribute('aria-label', local(['PDF 全屏放映', 'PDF full-screen presentation']));
  overlay.setAttribute('aria-modal', 'true');
  const stage = element('div', 'pdf-presentation-stage');
  const toolbar = element('div', 'pdf-presentation-controls');
  toolbar.setAttribute('role', 'toolbar');
  const pageLabel = element('span', 'pdf-presentation-counter');
  pageLabel.setAttribute('aria-live', 'polite');
  const previous = button(app.tr('previousPage'), () => move(-1), 'chevron-left');
  const next = button(app.tr('nextPage'), () => move(1), 'chevron-right');
  const automatic = button(local(['按文档停留时间翻页', 'Advance by page duration']), () => {
    timed = !timed;
    timedPositions.clear();
    automatic.setAttribute('aria-pressed', String(timed));
    schedule();
  }, 'timer');
  const exit = button(local(['退出全屏放映', 'Exit full-screen presentation']), close, 'minimize');
  toolbar.append(previous, pageLabel, next, automatic, exit);
  overlay.append(stage, toolbar);

  const lifecycle = new AbortController();
  let finished = false;
  let current: Position = { page: options.page };
  const visibility = new Map(Object.entries(options.layers));
  const timedPositions = new Set<string>();
  let ready = false;
  let timed = true;
  let frame: HTMLElement | undefined;
  let pending: AbortController | undefined;
  let activeEffects: Animation[] = [];
  let timer = 0;
  automatic.setAttribute('aria-pressed', 'true');
  const listen = { signal: lifecycle.signal };

  function close(): void {
    if (finished) return;
    finished = true;
    pending?.abort();
    window.clearTimeout(timer);
    for (const effect of activeEffects) effect.cancel();
    lifecycle.abort();
    const exited = document.fullscreenElement === overlay ? document.exitFullscreen().catch(() => {}) : Promise.resolve();
    void exited.then(() => {
      overlay.remove();
      options.closed();
    });
  }

  function schedule(): void {
    window.clearTimeout(timer);
    const dwell = seconds(current.node?.duration) ?? seconds(options.settings(current.page).duration);
    if (!timed || !ready || document.hidden || !hasDestination(1) || dwell === undefined) return;
    const end = performance.now() + dwell * 1000;
    const tick = () => {
      const remaining = end - performance.now();
      if (remaining <= 0) {
        timedPositions.add(positionKey(current));
        move(1, true);
      }
      else timer = window.setTimeout(tick, Math.min(remaining, 2_147_483_647));
    };
    timer = window.setTimeout(tick, Math.min(dwell * 1000, 2_147_483_647));
  }

  const positionKey = ({ page, node }: Position) => page + ':' + String(node?.id ?? '');
  const validPage = (value: unknown): value is number => typeof value === 'number'
    && Number.isInteger(value) && value >= 1 && value <= options.count;
  const actions = (node: Fields | undefined, direction: Direction) => records(node?.[direction === 1 ? 'forward' : 'backward']);
  const adjacent = (page: number, id: unknown) => records(fields(options.settings(page).steps).nodes).find(node => node.id === id);
  const neighbor = (page: number, node: Fields | undefined, direction: Direction) =>
    adjacent(page, node?.[direction === 1 ? 'next' : 'previous']);
  function sequentialPage(page: number, direction: Direction): number | undefined {
    for (let candidate=page+direction;validPage(candidate);candidate+=direction) {
      if (options.settings(candidate).hidden!==true) return candidate;
    }
    return undefined;
  }
  function hasDestination(direction: Direction): boolean {
    const page = current.page;
    return Boolean(sequentialPage(page,direction) || neighbor(page,current.node,direction))
      || actions(current.node, direction).some(action => validPage(action.page) && action.page !== page);
  }

  function applyActions(sequence: Fields[]): Pick<Position, 'transition'> & { destination?: number } {
    let destination: number | undefined;
    let transition: Fields | undefined;
    for (const action of sequence) {
      if (action.type === 'GoTo' && validPage(action.page)) destination = action.page;
      if (action.type === 'Trans' && action.transition) transition = fields(action.transition);
      if (action.type !== 'SetOCGState') continue;
      for (const { groupId, operation } of records(action.states)) {
        if (typeof groupId !== 'string' || !visibility.has(groupId)) continue;
        const shown = operation === 'Toggle' ? !visibility.get(groupId) : operation === 'ON';
        visibility.set(groupId, shown);
        if (shown && action.preserveRadioButtons !== false) for (const group of options.radioGroups) {
          if (group.includes(groupId)) for (const other of group) {
            if (other !== groupId && visibility.has(other)) visibility.set(other, false);
          }
        }
      }
    }
    return omitUndefined({ destination, transition });
  }

  function enter(page: number, direction: Direction): Position {
    const visited = new Set<number>();
    let position: Position;
    do {
      const settings = options.settings(page);
      const root = adjacent(page, fields(settings.steps).entry);
      const { destination, transition } = applyActions(actions(root, direction));
      position = omitUndefined({ page, node: neighbor(page, root, direction) ?? root,
        transition: settings.transition ? fields(settings.transition) : transition });
      visited.add(page);
      if (!destination || visited.has(destination)) break;
      page = destination;
    } while (true);
    return position;
  }

  function move(direction: Direction, scheduled = false): void {
    if (finished) return;
    if (!scheduled) timedPositions.clear();
    const { page, node } = current;
    const { destination, transition } = applyActions(actions(node, direction));
    const sibling = neighbor(page, node, direction);
    const following = sequentialPage(page,direction);
    const position = destination && destination !== page ? enter(destination, direction)
      : sibling ? { page, node: sibling, ...(transition !== undefined && { transition }) }
      : following ? enter(following, direction) : { page, ...(node !== undefined && { node }), ...(transition !== undefined && { transition }) };
    if (!scheduled || !timedPositions.has(positionKey(position))) show(position);
  }

  function show(position: Position): void {
    if (finished) return;
    window.clearTimeout(timer);
    pending?.abort();
    const controller = new AbortController();
    pending = controller;
    for (const effect of activeEffects) effect.cancel();
    activeEffects = [];
    if (frame) stage.replaceChildren(frame);
    current = position;
    const { page, node, transition } = position;
    ready = false;
    pageLabel.textContent = `${page} / ${options.count}`;
    previous.disabled = !hasDestination(-1) && !actions(node, -1).length;
    next.disabled = !hasDestination(1) && !actions(node, 1).length;
    stage.setAttribute('aria-busy', 'true');
    const shiftedLayers = [...visibility].some(([id, shown]) => options.layers[id] !== shown);
    void options.read(page, controller.signal, shiftedLayers ? Object.fromEntries(visibility) : undefined).then(async canvas => {
      if (controller.signal.aborted) return;
      const old = frame;
      const incoming = element('div', 'pdf-presentation-page');
      incoming.dataset.page = String(page);
      if (typeof node?.id === 'string') incoming.dataset.step = node.id;
      const ink = canvas.getContext('2d');
      if (ink) {
        ink.save();
        ink.globalCompositeOperation = 'destination-over';
        ink.fillStyle = '#fff';
        ink.fillRect(0, 0, canvas.width, canvas.height);
        ink.restore();
      }
      canvas.style.removeProperty('width');
      canvas.style.removeProperty('height');
      incoming.append(canvas);
      stage.append(incoming);
      frame = incoming;
      if (old && transition && !window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
        activeEffects = runTransition(old, incoming, transition);
        await Promise.all(activeEffects.map(effect => effect.finished.catch(() => undefined)));
      }
      if (controller.signal.aborted) return;
      old?.remove();
      for (const effect of activeEffects) effect.cancel();
      activeEffects = [];
      stage.setAttribute('aria-busy', 'false');
      ready = true;
      schedule();
    }).catch(() => {
      if (controller.signal.aborted) return;
      stage.setAttribute('aria-busy', 'false');
      frame = element('div', 'pdf-presentation-page', app.tr('pdfPageUnavailable'));
      frame.append(button(app.tr('retryDocumentPage'), () => show(position), 'rotate-ccw'));
      stage.replaceChildren(frame);
    });
  }

  document.addEventListener('fullscreenchange', () => { if (document.fullscreenElement !== overlay) close() }, listen);
  document.addEventListener('visibilitychange', schedule, listen);
  overlay.addEventListener('keydown', event => {
    if (event.key === 'Escape') { event.preventDefault(); close(); return }
    if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault();
      timedPositions.clear();
      const first = event.key === 'Home';
      const destination = first ? sequentialPage(0,1) : sequentialPage(options.count+1,-1);
      if (destination) show(enter(destination,1));
    } else if (['ArrowRight', 'ArrowDown', 'PageDown', 'ArrowLeft', 'ArrowUp', 'PageUp'].includes(event.key)) {
      event.preventDefault();
      move(['ArrowRight', 'ArrowDown', 'PageDown'].includes(event.key) ? 1 : -1);
    }
  }, listen);
  options.signal.addEventListener('abort', close, listen);
  document.body.append(overlay);
  void overlay.requestFullscreen().then(() => {
    if (finished) return;
    exit.focus({ preventScroll: true });
    show(enter(current.page, 1));
  }).catch((error: unknown) => { close(); app.alert(error) });
}

function runTransition(old: HTMLElement, current: HTMLElement, transition: Fields): Animation[] {
  const duration = Math.min((seconds(transition.duration) ?? 1) * 1000, 2_147_483_647);
  if (!duration) return [];
  const timing: KeyframeAnimationOptions = { duration, fill: 'both' };
  const move = (node: HTMLElement, from: string, to: string) => node.animate([{ transform: from }, { transform: to }], timing);
  const clip = (node: HTMLElement, from: string, to: string) => node.animate([{ clipPath: from }, { clipPath: to }], timing);
  const center = 'translate(0, 0)';
  const offscreen = ({ 0: ['-100%, 0', '100%, 0'], 90: ['0, 100%', '0, -100%'],
    180: ['100%, 0', '-100%, 0'], 270: ['0, -100%', '0, 100%'] } as const)[Number(transition.direction)]
    ?? ['-100%, 0', '100%, 0'] as const;
  const from = 'translate(' + offscreen[0] + ')';
  const to = 'translate(' + offscreen[1] + ')';
  const full = 'inset(0%)';
  switch (transition.style) {
    case 'Fade': return [current.animate([{ opacity: 0 }, { opacity: 1 }], timing)];
    case 'Wipe': {
      const edge = ({ 90: '100% 0 0 0', 180: '0 0 0 100%', 270: '0 0 100% 0' })[Number(transition.direction)] ?? '0 100% 0 0';
      return [clip(current, `inset(${edge})`, full)];
    }
    case 'Push': return [move(old, center, to), move(current, from, center)];
    case 'Cover': return [move(current, from, center)];
    case 'Uncover': old.style.zIndex = '1'; return [move(old, center, to)];
    case 'Split':
    case 'Box': {
      const inner = transition.style === 'Box' ? 'inset(50%)' : transition.axis === 'V' ? 'inset(0 50%)' : 'inset(50% 0)';
      if (transition.motion === 'O') return [clip(current, inner, full)];
      old.style.zIndex = '1';
      return [clip(old, full, inner)];
    }
    default: return [];
  }
}
