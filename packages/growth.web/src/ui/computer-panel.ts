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
import { flag, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { element, textButton } from '@mokrew/workbench/ui/elements';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const readStatus = reader(shape<Status>({
  platform: text, capture: flag, input: flag, windowList: flag, accessibility: flag,
  permissionSettings: optional(flag), detail: optional(text), backend: optional(text),
  sharing: optional(flag), canRequestInput: optional(flag),
}), 'computer.status');

type Status = {
  platform: string; capture: boolean; input: boolean; windowList: boolean; accessibility: boolean;
  permissionSettings?: boolean; detail?: string; backend?: string; sharing?: boolean; canRequestInput?: boolean;
};
const features = [
  ['capture', 'computerCapture'], ['input', 'computerInput'], ['windowList', 'computerWindows'], ['accessibility', 'computerAccessibility'],
] as const;
const platforms: Record<string, string> = { darwin: 'macOS', win32: 'Windows', linux: 'Linux' };

function actionLabel(button: HTMLButtonElement, text: string) {
  button.setAttribute('aria-label', text);
  if (button.lastChild) button.lastChild.textContent = text;
}

export function createComputerPanel(app: Workbench, host: HTMLElement): Panel {
  const controls = element('div', 'environment-controls');
  const platform = element('div', 'environment-host muted');
  const refresh = textButton(app.tr('reload'), () => { void load() }, 'refresh-cw', 'flat-button');
  controls.append(platform, refresh);
  const overview = element('p', 'environment-feedback muted', app.tr('computerUseModes'));
  const message = element('div', 'environment-feedback muted');
  message.setAttribute('role', 'status');
  const rows = element('div', 'environment-rows');
  const settings = element('section', 'environment-row');
  const settingsActions = element('div', 'environment-actions');
  const settingsHint = element('p', 'environment-feedback muted');
  const capture = textButton(app.tr('computerAllowCapture'), () => { void load('capture') }, 'monitor', 'flat-button');
  const input = textButton(app.tr('computerAllowInput'), () => { void load('input') }, 'accessibility', 'flat-button');
  const stop = textButton(app.tr('computerStopSharing'), () => { void load('stop') }, 'square', 'flat-button');
  settingsActions.append(capture, input, stop);
  settings.append(settingsHint, settingsActions);
  settings.hidden = true;
  host.append(controls, overview, message, rows, settings);
  let request: AbortController | undefined;

  async function load(permission?: 'capture' | 'input' | 'stop'): Promise<void> {
    request?.abort();
    const controller = request = new AbortController();
    refresh.disabled = capture.disabled = input.disabled = stop.disabled = true;
    message.textContent = app.tr('computerChecking');
    message.classList.remove('danger');
    try {
      if (permission) await app.api('computer.requestPermission', { permission }, controller.signal);
      const status = readStatus(await app.api('computer.status', {}, controller.signal));
      if (controller.signal.aborted) return;
      platform.textContent = platforms[status.platform] ?? status.platform;
      message.textContent = status.detail ?? '';
      rows.replaceChildren(...features.map(([key, label]) => {
        const row = element('section', 'environment-row');
        const heading = element('div', 'environment-heading');
        heading.append(element('h3', '', app.tr(label)),
          element('span', 'muted', app.tr(status[key] ? 'computerAvailable' : 'computerUnavailable')));
        row.append(heading);
        return row;
      }));
      const wayland = status.backend === 'wayland';
      settingsHint.textContent = app.tr(wayland ? 'computerWaylandPermissions' : 'computerMacPermissions');
      actionLabel(capture, app.tr(wayland ? 'computerShareDisplay' : 'computerAllowCapture'));
      actionLabel(input, app.tr(wayland ? 'computerShareInput' : 'computerAllowInput'));
      settings.hidden = !status.permissionSettings || (!wayland && status.capture && status.input);
      capture.hidden = status.capture;
      input.hidden = status.input || (wayland && !status.canRequestInput);
      stop.hidden = !status.sharing;
    } catch (error) {
      if (controller.signal.aborted) return;
      message.textContent = error instanceof Error ? error.message : String(error);
      message.classList.add('danger');
    } finally {
      if (request === controller) refresh.disabled = capture.disabled = input.disabled = stop.disabled = false;
    }
  }
  void load();
  return { key: 'computer', dispose: () => request?.abort() };
}
