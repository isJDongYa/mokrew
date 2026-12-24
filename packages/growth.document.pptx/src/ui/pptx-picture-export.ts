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
import { pictureExportNames } from '@mokrew/document/drawing/picture-export';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { itemAt, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { canProcessPictures, type PictureExportSettings } from './pptx-picture-batch.js';
import { pictureScope } from './pptx-picture-scope.js';
import { slidePictureResources } from './slide-picture-sources.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PictureExportMode = 'export' | 'rename' | 'convert';

export function openPictureExport(app: Workbench, anchor: HTMLElement, mode: PictureExportMode,
  slides: Fields[], slideId: string, shapes: Fields[], run: (pictures: Fields[], settings: PictureExportSettings) => Promise<void>) {
  const t = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const panel = element('div', 'menu form-popover pptx-picture-export');
  panel.setAttribute('aria-label', t('导出所选图片', 'Export selected pictures'));
  const form = element('form');
  const addSelect = (caption: string) => {
    const select = element('select');
    select.setAttribute('aria-label', caption);
    form.append(field(caption, select));
    return select;
  };
  const range = pictureScope(app,form,slides,slideId,shapes,mode === 'convert' ? 'convert' : 'export');
  const format = addSelect(t('输出格式', 'Output format'));
  format.add(new Option(t('原始格式', 'Original format'), 'source'));
  if (canProcessPictures(shapes)) {
    for (const label of ['PNG', 'JPEG', 'WebP']) format.add(new Option(label, 'image/' + label.toLowerCase()));
  }
  if (mode === 'convert') format.value = 'image/png';
  const warning = element('small', 'muted', t('JPEG 会将透明区域填为白色', 'JPEG fills transparent regions with white'));
  form.append(warning);
  const names = addSelect(t('文件命名', 'File naming'));
  names.add(new Option(t('图片名称', 'Picture names'), 'original'));
  names.add(new Option(t('前缀加序号', 'Prefix and sequence'), 'numbered'));
  if (mode === 'rename') names.value = 'numbered';
  const prefix = input(t('序号前缀', 'Sequence prefix'), 'picture');
  const start = input(t('起始序号', 'Start number'), '1', 'number');
  const interval = input(t('序号间隔', 'Number interval'), '1', 'number');
  for (const item of [start, interval]) {
    item.min = '1'; item.max = '999999'; item.step = '1'; item.required = true;
  }
  const options = element('div','pptx-name-options');
  options.append(...[prefix,start,interval].map(item => field(item.placeholder,item)));
  const preview = element('div', 'pptx-export-names');
  preview.setAttribute('aria-live', 'polite');
  const error = element('p', 'form-popover-error');
  error.setAttribute('role', 'alert');
  const actions = element('div','actions form-popover-actions');
  const cancel = button(app.tr('cancel'), () => close(), undefined,'flat-button');
  const submit = element('button','primary-button', t('导出','Export'));
  submit.type = 'submit';
  const local = element('button','flat-button',t('另存到本机…','Save locally…'));
  local.type = 'submit';
  actions.append(cancel,local,submit);
  form.append(options,preview,error,actions);
  let order = [...range.pictures()];
  range.select.oninput = () => {
    order = [...range.pictures()];
    const raster = order.every(shape => canProcessPictures([shape]));
    for (const option of Array.from(format.options)) option.disabled = !raster && option.value !== 'source';
    if (!raster) format.value = 'source';
  };
  function refresh() {
    error.hidden = true;
    const numbered = names.value === 'numbered';
    options.hidden = !numbered;
    prefix.disabled = start.disabled = interval.disabled = !numbered;
    warning.hidden = format.value !== 'image/jpeg';
    preview.replaceChildren();
    const settings = { format: format.value, names: names.value, prefix: prefix.value,
      start: numbered ? start.valueAsNumber : 1, interval: numbered ? interval.valueAsNumber : 1 };
    if (numbered && (!prefix.value.trim() || !start.validity.valid || !interval.validity.valid)) {
      error.textContent = t('请输入前缀，起始序号和间隔须为 1 至 999999 的整数',
        'Enter a prefix and whole numbers between 1 and 999999 for start and interval');
      error.hidden = false;
      return;
    }
    const items = order.map(shape => ({ name: stringValue(shape.name), part: slidePictureResources(shape).resource }));
    const planned = pictureExportNames(items, settings);
    preview.append(element('strong','',t('导出预览','Preview') + ' · ' + order.length));
    planned.forEach((name,i) => {
      const row = element('div');
      const label = element('span','',name);
      label.title = t('第 '+itemAt(order, i).sourcePage+' 页','Slide '+itemAt(order, i).sourcePage)+' · '+itemAt(items, i).name + ' → ' + name;
      row.append(label);
      if (order.length > 1) for (const direction of [-1,1]) {
        const move = button((direction < 0 ? t('上移','Move up') : t('下移','Move down')) + ' ' + name, () => {
          order.splice(i + direction, 0, ...order.splice(i,1));
          refresh();
        }, direction < 0 ? 'chevron-up' : 'chevron-down');
        move.disabled = !order[i + direction];
        row.append(move);
      }
      preview.append(row);
    });
    return settings;
  }
  form.oninput = refresh;
  form.onsubmit = event => {
    event.preventDefault();
    if (submit.disabled) return;
    const settings = refresh();
    if (!settings) return;
    submit.disabled = cancel.disabled = local.disabled = true;
    run([...order],{...settings,local:event.submitter===local}).then(close, (failure:unknown) => {
      error.textContent = String(failure);
      error.hidden = false;
      submit.disabled = cancel.disabled = local.disabled = false;
    });
  };
  refresh();
  panel.append(form);
  const close = app.popups.dialog(anchor.getBoundingClientRect(), panel, () => anchor.focus({ preventScroll: true }));
}
