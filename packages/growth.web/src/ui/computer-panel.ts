import { element, textButton } from './dom.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

type Status = {
  platform: string; capture: boolean; input: boolean; windowList: boolean; accessibility: boolean;
  permissionSettings?: boolean; detail?: string;
};
const features = [
  ['capture', 'computerCapture'], ['input', 'computerInput'], ['windowList', 'computerWindows'], ['accessibility', 'computerAccessibility'],
] as const;
const platforms: Record<string, string> = { darwin: 'macOS', win32: 'Windows', linux: 'Linux' };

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
  const capture = textButton(app.tr('computerAllowCapture'), () => { void load('capture') }, 'monitor', 'flat-button');
  const input = textButton(app.tr('computerAllowInput'), () => { void load('input') }, 'accessibility', 'flat-button');
  settingsActions.append(capture, input);
  settings.append(element('p', 'environment-feedback muted', app.tr('computerMacPermissions')), settingsActions);
  settings.hidden = true;
  host.append(controls, overview, message, rows, settings);
  let request: AbortController | undefined;

  async function load(permission?: 'capture' | 'input'): Promise<void> {
    request?.abort();
    const controller = request = new AbortController();
    refresh.disabled = capture.disabled = input.disabled = true;
    message.textContent = app.tr('computerChecking');
    message.classList.remove('danger');
    try {
      if (permission) await app.api('computer.requestPermission', { permission }, controller.signal);
      const status = await app.api<Status>('computer.status', {}, controller.signal);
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
      settings.hidden = !status.permissionSettings || (status.capture && status.input);
      capture.hidden = status.capture;
      input.hidden = status.input;
    } catch (error) {
      if (controller.signal.aborted) return;
      message.textContent = error instanceof Error ? error.message : String(error);
      message.classList.add('danger');
    } finally {
      if (request === controller) refresh.disabled = capture.disabled = input.disabled = false;
    }
  }
  void load();
  return { key: 'computer', dispose: () => request?.abort() };
}
