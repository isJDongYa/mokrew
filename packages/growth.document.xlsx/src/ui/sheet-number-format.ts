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
import { element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Preview = { text: string; color?: string; sample?: boolean };

export function openSheetNumberFormat(app: Workbench, anchor: HTMLElement, initial: string,
  preview: (code: string, signal: AbortSignal) => Promise<Preview>, apply: (code: string) => Promise<void>): void {
  const label = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const panel = element('div', 'menu form-popover');
  const form = element('form');
  const code = input('', initial);
  code.maxLength = 255;
  code.setAttribute('aria-label', label('格式代码', 'Format code'));
  const example = element('output', 'sheet-format-preview');
  example.setAttribute('aria-label', label('格式预览', 'Format preview'));
  example.setAttribute('aria-live', 'polite');
  const status = element('div', 'muted');
  status.setAttribute('role', 'status');
  const submit = element('button', 'primary-button', app.tr('confirm'));
  submit.type = 'submit';
  const sample = element('div', 'field');
  sample.append(element('span', '', label('格式预览', 'Format preview')), example);
  form.append(field(label('格式代码', 'Format code'), code), sample, status, submit);
  panel.append(form);
  let request: AbortController | undefined;
  let validCode: string | undefined;
  async function refresh(): Promise<void> {
    request?.abort();
    const current = new AbortController();
    request = current;
    validCode = undefined;
    submit.disabled = true;
    if (!code.value.trim()) {
      example.value = '';
      example.style.color = '';
      status.textContent = label('请输入格式代码', 'Enter a format code');
      return;
    }
    const value = code.value;
    try {
      const result = await preview(value, current.signal);
      if (current.signal.aborted) return;
      example.value = result.text;
      example.style.color = result.color ?? '';
      status.textContent = result.sample ? label('预览使用示例数值', 'Preview uses a sample value') : '';
      validCode = value;
      submit.disabled = false;
    } catch {
      if (current.signal.aborted) return;
      example.value = '';
      example.style.color = '';
      status.textContent = label('格式代码无效', 'Invalid format code');
    }
  }
  code.addEventListener('input', () => void refresh());
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (submit.disabled || validCode !== code.value) return;
    const value = validCode;
    submit.disabled = true;
    app.act(async () => {
      try {
        await apply(value);
        if (panel.isConnected) app.popups.close();
      } finally { if (panel.isConnected) submit.disabled = validCode !== code.value }
    });
  });
  app.popups.open(anchor.getBoundingClientRect(), panel, true, false, 'bottom', () => request?.abort());
  code.focus();
  code.select();
  void refresh();
}
