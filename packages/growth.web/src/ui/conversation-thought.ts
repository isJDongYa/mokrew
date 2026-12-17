import { element, icon } from './dom.js';
import { markdownPlainText } from './markdown-engine.js';
import type { Workbench } from './web.js';

export interface ThoughtView {
  element: HTMLElement;
  update: (text: string, live: boolean, durationMs?: number) => void;
  dispose: () => void;
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const measure = document.createElement('canvas').getContext('2d')!;

// Only parse the end of long streams. Tokens, newlines and graphemes have independent boundaries.
function previewText(source: string, target: HTMLElement): string {
  const width = target.clientWidth - 1;
  if (width <= 0) return '';
  const text = source.trimEnd();
  const tail = text.slice(-4096);
  const plain = (markdownPlainText(tail) || tail).replace(/\s+/gu, ' ').trim();
  const style = getComputedStyle(target);
  measure.font = style.fontWeight + ' ' + style.fontSize + ' ' + style.fontFamily;
  measure.letterSpacing = style.letterSpacing === 'normal' ? '0px' : style.letterSpacing;
  const fits = (value: string) => measure.measureText(value).width <= width;
  if (text === tail && fits(plain)) return plain;

  const segments = graphemes.segment(plain);
  let start = 0;
  let end = plain.length;
  while (start < end) {
    const part = segments.containing(Math.floor((start + end) / 2))!;
    if (fits('…' + plain.slice(part.index))) end = part.index;
    else start = part.index + part.segment.length;
  }
  return '…' + plain.slice(start);
}

export function createThought(app: Workbench): ThoughtView {
  const panel = element('section', 'assistant-thought');
  const toggle = element('button', 'assistant-thought-expand');
  const label = element('span', 'assistant-thought-label');
  const preview = element('span', 'assistant-thought-preview');
  const viewport = element('div', 'assistant-thought-viewport');
  const textBlock = element('div', 'assistant-thought-content');
  const content = document.createTextNode('');
  viewport.id = 'mokrew-thought-' + crypto.randomUUID();
  viewport.tabIndex = 0;
  viewport.setAttribute('role', 'region');
  viewport.setAttribute('aria-label', app.tr('modelReasoning'));
  textBlock.append(content);
  viewport.append(textBlock);
  viewport.hidden = true;
  toggle.type = 'button';
  toggle.setAttribute('aria-controls', viewport.id);
  toggle.append(icon('brain'), label, preview, icon('chevron-right'));
  panel.append(toggle, viewport);

  let text = '';
  let live = false;
  let pinned = true;
  let frame = 0;
  function schedule(): void {
    if (frame) return;
    frame = requestAnimationFrame(() => {
      frame = 0;
      if (viewport.hidden) {
        const next = previewText(text, preview);
        if (preview.textContent !== next) preview.textContent = next;
      } else if (pinned) viewport.scrollTop = viewport.scrollHeight;
    });
  }
  function disclosure(): void {
    const action = app.tr(viewport.hidden ? 'expandReasoning' : 'foldReasoning');
    toggle.setAttribute('aria-label', action + ' · ' + label.textContent);
    toggle.setAttribute('aria-expanded', String(!viewport.hidden));
    panel.toggleAttribute('data-expanded', !viewport.hidden);
    preview.hidden = !viewport.hidden;
    schedule();
  }
  toggle.addEventListener('click', () => {
    viewport.hidden = !viewport.hidden;
    if (!viewport.hidden) {
      pinned = live;
      if (!live) viewport.scrollTop = 0;
    }
    disclosure();
  });
  viewport.addEventListener('scroll', () => {
    if (!viewport.hidden) pinned = viewport.scrollHeight - viewport.scrollTop - viewport.clientHeight < 8;
  });
  const resize = new ResizeObserver(schedule);
  resize.observe(preview);
  resize.observe(textBlock);
  document.fonts.addEventListener('loadingdone', schedule);
  return {
    element: panel,
    update(next, streaming, durationMs) {
      const title = streaming ? app.tr('thinkingNow') : durationMs === undefined ? app.tr('modelReasoning')
        : app.tr('thoughtDuration', { seconds: durationMs < 1000 ? Math.max(1, Math.round(durationMs / 100)) / 10 : Math.round(durationMs / 1000) });
      // Subsequent answer tokens also refresh prior steps. Only measure a changed preview.
      if (text === next && live === streaming && label.textContent === title) return;
      if (next !== text) {
        if (next.startsWith(text)) content.appendData(next.slice(text.length));
        else content.data = next;
        text = next;
      }
      live = streaming;
      panel.toggleAttribute('data-live', live);
      if (label.textContent !== title) label.textContent = title;
      disclosure();
    },
    dispose() {
      cancelAnimationFrame(frame);
      resize.disconnect();
      document.fonts.removeEventListener('loadingdone', schedule);
    },
  };
}
