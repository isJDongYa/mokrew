import { numeric, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

type Point = { clientX: number; clientY: number };
type Bounds = Pick<DOMRect, 'left' | 'right' | 'top' | 'bottom'>;
type Placement = { editInsertedTextBox: boolean; selectPlacedDrawing: boolean; command: Fields };

type PlacementTool = {
  root: HTMLElement;
  controller: AbortController;
  viewSignal: AbortSignal;
  vertical: boolean;
  drawing?: Fields;
  mode: string;
  label(caption: Caption): string;
  anchorAt(x: number, y: number): HTMLElement | undefined;
  commit(change: Placement): void;
};

export function wordAnchorParagraphAt(root: HTMLElement, paragraphs: ReadonlyMap<string, Fields>, x: number, y: number) {
  return root.ownerDocument.elementsFromPoint(x, y).map(node => node.closest<HTMLElement>('[data-paragraph]'))
    .find((node): node is HTMLElement => !!node && root.contains(node) && paragraphs.has(node.dataset.paragraph ?? ''));
}

// The page may be zoomed. Keep the preview in viewport pixels and commit in page points.
export function wordPlacementBox(bounds: Bounds, factor: number, start: Point, end: Point) {
  const x = Math.max(bounds.left, Math.min(bounds.right, end.clientX));
  const y = Math.max(bounds.top, Math.min(bounds.bottom, end.clientY));
  return {
    left: Math.min(start.clientX, x), top: Math.min(start.clientY, y),
    width: Math.max(24 / factor, Math.abs(x - start.clientX)),
    height: Math.max(24 / factor, Math.abs(y - start.clientY)),
  };
}

export function wordPlacementChange(bounds: Bounds, factor: number, start: Point, end: Point | undefined,
  afterParagraphId: string, vertical: boolean, drawing?: Fields): Placement {
  const target = end ? wordPlacementBox(bounds, factor, start, end) : {
    left: start.clientX, top: start.clientY, width: (numeric(drawing?.width) || (vertical ? 64 : 180)) / factor,
    height: (numeric(drawing?.height) || (vertical ? 180 : 64)) / factor,
  };
  return {
    editInsertedTextBox: !drawing, selectPlacedDrawing: !!drawing,
    command: {
      ...(drawing ?? { kind: 'word.insertTextBox', direction: vertical ? 'eaVert' : 'horz' }),
      afterParagraphId, placement: 'floating',
      horizontalOffset: Math.max(0, (target.left - bounds.left) * factor),
      verticalOffset: Math.max(0, (target.top - bounds.top) * factor),
      width: Math.min(1200, target.width * factor), height: Math.min(1200, target.height * factor),
    },
  };
}

export function beginWordPlacement({ root, controller, viewSignal, vertical, drawing, mode, label, anchorAt, commit }: PlacementTool): void {
  if (viewSignal.aborted) {
    controller.abort();
    return;
  }
  const { signal } = controller;
  const ghost = element('div', 'word-text-box-placement');
  root.dataset.wordPlaceTextBox = mode;
  ghost.textContent = drawing ? stringValue(drawing.text ?? drawing.name) : vertical ? label(['竖排', 'Vertical']) : label(['横排', 'Horizontal']);
  if (drawing?.geometry) ghost.dataset.geometry = stringValue(drawing.geometry);
  if (drawing?.kind === 'word.insertImage') {
    const img = element('img');
    img.src = 'data:' + stringValue(drawing.mimeType) + ';base64,' + stringValue(drawing.base64);
    ghost.append(img);
  }
  if (vertical) ghost.style.writingMode = 'vertical-rl';
  viewSignal.addEventListener('abort', () => controller.abort(), { once: true, signal });
  signal.addEventListener('abort', () => {
    ghost.remove();
    delete root.dataset.wordPlaceTextBox;
  }, { once: true });
  window.addEventListener('blur', () => controller.abort(), { signal });
  window.addEventListener('pointerdown', event => {
    if (event.target instanceof Element && !root.contains(event.target)
      && !event.target.closest('[data-word-insert-text-box]')) controller.abort();
  }, { signal, capture: true });
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    controller.abort();
  }, { signal, capture: true });
  let tracking = false;
  root.addEventListener('pointerdown', start => {
    if (tracking || start.button !== 0 || !(start.target instanceof Element)) return;
    const page = start.target.closest<HTMLElement>('.office-page');
    const owner = page && (anchorAt(start.clientX, start.clientY) ?? page.querySelector<HTMLElement>('p[data-paragraph]'));
    const afterParagraphId = owner?.dataset.paragraph;
    if (!page || !afterParagraphId || !page.contains(owner ?? null) || owner?.closest('table')) return;
    const bounds = page.getBoundingClientRect();
    if (!bounds.width || !page.offsetWidth) return;
    tracking = true;
    start.preventDefault();
    start.stopImmediatePropagation();
    const factor = .75 * page.offsetWidth / bounds.width;
    let placed = false;
    let captureLost = 0;
    window.addEventListener('pointermove', event => {
      if (event.pointerId !== start.pointerId) return;
      if (!placed) {
        if (Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
        placed = true;
        page.setPointerCapture(start.pointerId);
        root.append(ghost);
      }
      event.preventDefault();
      event.stopPropagation();
      const target = wordPlacementBox(bounds, factor, start, event);
      Object.assign(ghost.style, { left: target.left + 'px', top: target.top + 'px',
        width: target.width + 'px', height: target.height + 'px' });
    }, { signal, capture: true });
    window.addEventListener('pointerup', event => {
      if (event.pointerId !== start.pointerId) return;
      event.preventDefault();
      event.stopPropagation();
      const change = wordPlacementChange(bounds, factor, start, placed ? event : undefined, afterParagraphId, vertical, drawing);
      controller.abort();
      commit(change);
    }, { signal, capture: true });
    root.addEventListener('pointercancel', event => {
      if (event.pointerId === start.pointerId) controller.abort();
    }, { signal });
    page.addEventListener('lostpointercapture', event => {
      if (event.target !== page || event.pointerId !== start.pointerId) return;
      // Some desktop input paths release capture immediately before delivering pointerup.
      captureLost = requestAnimationFrame(() => controller.abort());
    }, { signal });
    signal.addEventListener('abort', () => {
      cancelAnimationFrame(captureLost);
      if (page.hasPointerCapture(start.pointerId)) page.releasePointerCapture(start.pointerId);
    }, { once: true });
  }, { signal, capture: true });
}
