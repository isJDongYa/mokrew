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
import { finite, list, optional, reader, shape, strings } from '@mokrew/contracts/response-checks';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Frame = { x: number; y: number; width: number; height: number };
export type SlideMergeOperation = 'union' | 'intersect' | 'subtract' | 'combine' | 'fragment';
type Outline = { bounds:Frame; view:Pick<Frame,'width'|'height'>; paths:string[] };
type SlideMergePreview = Outline & { revision:number; fragments?:Outline[] };

const frame = shape<Frame>({ x:finite, y:finite, width:finite, height:finite });
const outline = { bounds:frame, view:shape({ width:finite, height:finite }), paths:strings };
export const readSlideMergePreview = reader(shape<SlideMergePreview>({
  ...outline, revision:finite, fragments:optional(list(shape<Outline>(outline))),
}), 'PPTX shape merge preview');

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
    for (const [index,piece] of [preview,...(preview.fragments ?? [])].entries()) {
      const { x,y,width,height } = piece.bounds;
      const group = index ? document.createElementNS(namespace,'g') : outline;
      group.setAttribute('transform', `translate(${x} ${y}) scale(${width / piece.view.width} ${height / piece.view.height})`);
      for (const d of piece.paths) {
        const path = document.createElementNS(namespace, 'path');
        path.setAttribute('d', d);
        path.setAttribute('vector-effect', 'non-scaling-stroke');
        group.append(path);
      }
      if (index) overlay.append(group);
    }
    if (preview.fragments) heading.textContent += ' · '+local([String(preview.fragments.length+1)+' 个对象',String(preview.fragments.length+1)+' objects']);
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
