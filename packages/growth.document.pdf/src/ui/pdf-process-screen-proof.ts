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
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function showPdfProcessScreenProof(app: Workbench, page: number, signal: AbortSignal,
  load: (colorant: string, signal: AbortSignal) => Promise<Fields>,
  reset?: (resource: string, colorant: string, revision: number) => Promise<unknown>): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const title = local('过程色色版预览', 'Process plate preview');
  const dialog = element('dialog', 'pdf-scan-preview pdf-output-proof pdf-process-screen-proof');
  dialog.setAttribute('aria-label', title);
  const header = element('header');
  header.append(element('strong', '', title), button(local('关闭', 'Close'), () => dialog.close(), 'x'));
  const controls = element('div', 'office-row pdf-output-proof-controls');
  const channel = element('select', 'office-select');
  channel.setAttribute('aria-label', local('色版', 'Plate'));
  for (const [name, label] of [['Cyan', '青色'], ['Magenta', '品红'], ['Yellow', '黄色'], ['Black', '黑色']] as const) {
    channel.add(new Option(local(label, name), name));
  }
  const stage = element('div', 'pdf-output-proof-paper');
  const status = element('footer', 'muted');
  status.setAttribute('role', 'status');
  controls.append(channel);
  dialog.append(header, controls, stage, status);
  let pending: AbortController | undefined;

  async function refresh() {
    pending?.abort();
    const controller = new AbortController();
    pending = controller;
    const cancel = AbortSignal.any([signal, controller.signal]);
    const selected = channel.value;
    stage.replaceChildren();
    controls.replaceChildren(channel);
    stage.setAttribute('aria-busy', 'true');
    status.textContent = local('正在渲染色版…', 'Rendering plate…');
    try {
      const result = await load(selected, cancel);
      if (cancel.aborted || !dialog.open) return;
      const image = element('img');
      image.src = 'data:image/png;base64,' + stringValue(result.image);
      image.alt = local('网点色版', 'Screened plate');
      stage.append(image);
      const screen = local('专用网屏', 'Named screen');
      const fallback = local('默认网屏', 'Default screen');
      const definitions = records(result.screens);
      status.textContent = [local(`第 ${page} 页`, `Page ${page}`), `${numeric(result.dpi)} DPI`, ...definitions.map(item =>
        `${stringValue(item.resource)} · ${item.named ? screen : fallback} · ${numeric(item.frequency)} LPI · ${numeric(item.angle)}°`)].join(' · ');
      if (reset) for (const item of definitions.filter(candidate => candidate.named === true)) {
        const resource = stringValue(item.resource);
        const caption = local('使用默认网屏', 'Use default screen');
        controls.append(button(definitions.length === 1 ? caption : `${caption} · ${resource}`, () => app.act(async () => {
          await reset(resource, selected, numeric(result.revision));
          if (dialog.open) dialog.close();
        }), undefined, 'flat-button'));
      }
    } catch (error) {
      if (!cancel.aborted) status.textContent = error instanceof Error ? error.message : local('无法渲染色版', 'Could not render the plate');
    } finally {
      if (controller === pending) stage.setAttribute('aria-busy', 'false');
    }
  }

  const abort = () => dialog.open && dialog.close();
  channel.addEventListener('change', () => app.act(refresh));
  dialog.addEventListener('close', () => {
    pending?.abort();
    signal.removeEventListener('abort', abort);
    dialog.remove();
  }, { once: true });
  signal.addEventListener('abort', abort, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  app.act(refresh);
}
