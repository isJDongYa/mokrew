import { button, element } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import type { Workbench } from './web.js';

type Frame = { x: number; y: number; width: number; height: number };
export type SlideMergeOperation = 'union' | 'intersect' | 'subtract';
export type SlideMergePreview = { bounds: Frame; view: Pick<Frame, 'width' | 'height'>; paths: string[]; revision: number };

export function openSlideShapeMerge(app: Workbench, anchor: HTMLElement, operation: Caption, parent: HTMLElement, frame: Frame,
  signal: AbortSignal, request: () => Promise<SlideMergePreview>, commit: (revision: number) => Promise<void>, close: () => void): void {
  const local = (label: Caption) => officeLabel(app, label);
  const panel = element('div', 'menu form-popover office-slide-merge-dialog');
  const label = local(['预览形状合并', 'Preview shape merge']);
  panel.setAttribute('aria-label', label);
  const heading = element('strong', '', local(operation));
  const status = element('p', '', local(['正在计算轮廓…', 'Calculating the contour…']));
  status.setAttribute('role', 'status');
  const option = element('label', 'office-slide-merge-option');
  const show = element('input');
  show.type = 'checkbox';
  show.checked = true;
  show.disabled = true;
  option.append(show, local(['显示结果轮廓', 'Show result contour']));
  const actions = element('div', 'office-slide-merge-actions');
  const cancel = button(local(['取消', 'Cancel']), () => {
    dismiss();
    anchor.focus({ preventScroll: true });
  });
  const apply = button(local(['应用合并', 'Apply merge']), () => {
    if (!result || signal.aborted) return;
    const { revision } = result;
    dismiss();
    app.act(() => commit(revision));
  }, undefined, 'primary-button');
  apply.disabled = true;
  actions.append(cancel, apply);
  panel.append(heading, status, option, actions);
  const namespace = 'http://www.w3.org/2000/svg';
  const overlay = document.createElementNS(namespace, 'svg');
  overlay.classList.add('office-slide-merge-preview');
  overlay.setAttribute('viewBox', [frame.x, frame.y, frame.width, frame.height].join(' '));
  overlay.setAttribute('preserveAspectRatio', 'none');
  overlay.setAttribute('aria-hidden', 'true');
  const outline = document.createElementNS(namespace, 'g');
  overlay.append(outline);
  let result: SlideMergePreview | undefined;
  const dismiss = app.popups.dialog(anchor, panel, () => { overlay.remove(); close() });
  signal.addEventListener('abort', dismiss, { once: true });
  show.addEventListener('change', () => { if (show.checked) parent.append(overlay); else overlay.remove() });
  void request().then(preview => {
    if (signal.aborted || !parent.isConnected) return;
    result = preview;
    const { x,y,width,height } = preview.bounds;
    outline.setAttribute('transform', `translate(${x} ${y}) scale(${width / preview.view.width} ${height / preview.view.height})`);
    for (const d of preview.paths) {
      const path = document.createElementNS(namespace, 'path');
      path.setAttribute('d', d);
      path.setAttribute('vector-effect', 'non-scaling-stroke');
      outline.append(path);
    }
    parent.append(overlay);
    status.hidden = true;
    apply.disabled = false;
    show.disabled = false;
  }, () => {
    if (signal.aborted) return;
    status.textContent = local(['所选形状无法生成有效轮廓。调整选区或选择其他合并方式。', 'The selected shapes have no valid result. Change the selection or choose a different operation.']);
    status.setAttribute('role', 'alert');
  });
}
