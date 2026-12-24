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
import { pictureLayout, pictureStitchPlan } from '@mokrew/pptx-shared/pptx-picture-effects';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { pictureSurface } from '@mokrew/workbench/ui/picture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openPictureLayout(app: Workbench, page: { width: number; height: number },
  selected: Fields[], images: ImageBitmap[], signal: AbortSignal,
  apply: (ids: string[], options: { mode: 'layout'; columns: number; gap: number } |
    { mode: 'stitch'; direction: 'horizontal' | 'vertical'; name: string }) => Promise<void>,
  stitchSizes?: { width: number; height: number }[]) {
  const label = (zh: string, en: string) => officeLabel(app, [zh,en]);
  const dialog = element('dialog', 'office-picture-background pptx-picture-adjustment');
  const title = stitchSizes ? label('拼接所选图片', 'Stitch selected pictures') : label('多图排版', 'Arrange pictures');
  dialog.setAttribute('aria-label', title);
  const close = () => dialog.close();
  const header = element('header');
  header.append(element('strong', '', title), button(app.tr('close'), close, 'x'));
  const body = element('div', 'pptx-adjustment-body');
  const controls = element('div', 'pptx-adjustment-fields');
  const count = element('select');
  const columns = element('select');
  const reverse = input(label('反转顺序', 'Reverse order'), '', 'checkbox');
  const gap = input(label('间距（页面短边 %）', 'Spacing (% of short side)'), '2', 'number');
  gap.min = '0'; gap.max = '10'; gap.step = '0.25';
  const countLabel = label('使用前几张图片', 'Pictures from selection');
  count.setAttribute('aria-label', countLabel);
  const columnsLabel = label('排列方式', 'Arrangement');
  columns.setAttribute('aria-label', columnsLabel);
  for (let i = 2; i <= selected.length; i++) count.add(new Option(String(i), String(i)));
  count.value = String(selected.length);
  const choices = () => {
    const n = Number(count.value);
    columns.replaceChildren();
    for (let i = 1; i <= n; i++) {
      const caption = i === 1 ? label('纵向一列', 'One column') : i === n ? label('横向一行', 'One row')
        : i + label(' 列 × ', ' columns × ') + Math.ceil(n/i) + label(' 行', ' rows');
      columns.add(new Option(caption, String(i)));
    }
    columns.value = String(Math.ceil(Math.sqrt(n)));
  };
  choices();
  count.addEventListener('input', choices);
  const direction = element('label');
  direction.append(reverse, reverse.placeholder);
  const stitchDirection = element('select');
  stitchDirection.setAttribute('aria-label', label('拼接方向', 'Stitch direction'));
  stitchDirection.add(new Option(label('水平', 'Horizontal'), 'horizontal'));
  stitchDirection.add(new Option(label('垂直', 'Vertical'), 'vertical'));
  const name = input(label('新图片名称', 'New picture name'), label('拼接图片', 'Stitched pictures'));
  name.maxLength = 120;
  controls.append(field(countLabel, count));
  if (stitchSizes) controls.append(field(label('拼接方向', 'Stitch direction'), stitchDirection), field(name.placeholder, name), direction,
    element('small', '', label('按图片源像素生成新的 PNG，保留所有原图。', 'Create a PNG from source pixels and keep the original pictures.')));
  else controls.append(field(columnsLabel, columns),
    field(gap.placeholder, gap), direction,
    element('small', '', label('按选择顺序调整位置和大小，图片仍可单独编辑。', 'Resize and move in selection order. Each picture stays editable.')));
  const view = element('div', 'office-picture-background-canvas');
  const scale = 1000 / Math.max(page.width, page.height);
  const context = pictureSurface(Math.max(1, Math.round(page.width * scale)), Math.max(1, Math.round(page.height * scale)));
  view.append(context.canvas);
  const status = element('span');
  status.setAttribute('role', 'status');
  let ids: string[] = [];
  const save = textButton(stitchSizes ? label('插入拼接图片', 'Insert stitched picture') : label('应用排版', 'Apply layout'), () => app.act(async () => {
    save.disabled = true;
    controls.inert = true;
    try {
      await apply(ids, stitchSizes ? { mode: 'stitch', direction: stitchDirection.value === 'vertical' ? 'vertical' : 'horizontal',
        name: name.value.trim() } : { mode: 'layout', columns: Number(columns.value), gap: gap.valueAsNumber });
      close();
    }
    finally { controls.inert = false; save.disabled = false }
  }), 'check');
  const footer = element('footer');
  footer.append(status, textButton(label('取消', 'Cancel'), close, 'x'), save);
  const render = () => {
    const order = selected.map((_,i) => i).slice(0, Number(count.value));
    if (reverse.checked) order.reverse();
    const shapes = order.map(index => itemAt(selected, index));
    context.setTransform(1,0,0,1,0,0);
    context.fillStyle = '#fff';
    context.fillRect(0,0,context.canvas.width,context.canvas.height);
    if (stitchSizes) {
      const plan = pictureStitchPlan(order.map(i => itemAt(stitchSizes, i)), stitchDirection.value === 'horizontal');
      const factor = Math.min(context.canvas.width / plan.width, context.canvas.height / plan.height);
      context.translate((context.canvas.width - plan.width * factor) / 2, (context.canvas.height - plan.height * factor) / 2);
      context.scale(factor, factor);
      for (const [i, box] of plan.boxes.entries()) {
        context.drawImage(itemAt(images, itemAt(order, i)), box.x, box.y, box.width, box.height);
      }
      ids = shapes.map(shape => String(shape.id));
      save.disabled = !name.value.trim();
      status.textContent = save.disabled ? label('请输入图片名称', 'Enter a picture name')
        : ids.length + label(' 张 · ', ' pictures · ') + plan.width + ' × ' + plan.height + ' px';
      return;
    }
    context.scale(scale, scale);
    try {
      const boxes = pictureLayout(page, shapes.map(shape => {
        const box = object(shape.bounds);
        return { bounds: { width: numeric(box.width), height: numeric(box.height) }, rotation: numeric(shape.rotation) };
      }), Number(columns.value), gap.valueAsNumber);
      for (const [i, box] of boxes.entries()) {
        const source = itemAt(images, itemAt(order, i)), shape = itemAt(shapes, i);
        const crop = object(shape.crop);
        const left = numeric(crop.left)/100, top = numeric(crop.top)/100;
        const w = 1 - left - numeric(crop.right)/100, h = 1 - top - numeric(crop.bottom)/100;
        context.save();
        context.translate(box.x + box.width/2, box.y + box.height/2);
        context.rotate(numeric(shape.rotation) * Math.PI / 180);
        context.scale(shape.flipHorizontal ? -1 : 1, shape.flipVertical ? -1 : 1);
        context.globalAlpha = 1 - numeric(shape.transparency)/100;
        context.drawImage(source, left*source.width, top*source.height, w*source.width, h*source.height,
          -box.width/2, -box.height/2, box.width, box.height);
        context.restore();
      }
      ids = shapes.map(shape => String(shape.id));
      status.textContent = ids.length + ' / ' + selected.length + label(' 张 · 位置预览', ' pictures · layout preview');
      save.disabled = false;
    } catch {
      status.textContent = label('请减小间距', 'Reduce the spacing');
      save.disabled = true;
    }
  };
  controls.addEventListener('input', render);
  body.append(view, controls);
  dialog.append(header, body, footer);
  signal.addEventListener('abort', close, { once: true });
  dialog.addEventListener('close', () => {
    signal.removeEventListener('abort', close);
    images.forEach(image => image.close());
    dialog.remove();
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  render();
}
