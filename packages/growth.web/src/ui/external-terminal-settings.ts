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
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import { element, textButton } from '@mokrew/workbench/ui/elements';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

export function createExternalTerminalSettings(app: Workbench, root: HTMLElement): Panel {
  const view = element('div', 'management-library');
  root.append(view);
  let rendered = '';
  const action = (name: string, args: Record<string, unknown>) => app.act(async () => {
    await app.api('terminal.external.' + name, args);
    await app.refresh();
  });
  const update = () => {
    const status = app.state?.externalTerminal;
    const terminals = app.state?.terminals.filter(item => item.presentation === 'external') ?? [];
    const counts = {
      attached: terminals.filter(item => item.active && item.attached).length,
      detached: terminals.filter(item => item.active && !item.attached).length,
      running: terminals.filter(item => item.status === 'running').length,
      exited: terminals.filter(item => !item.active).length,
    };
    const key = JSON.stringify([status, counts]);
    if (key === rendered) return;
    rendered = key;
    if (status?.pending) {
      const { id, application, sessionId } = status.pending;
      const heading = element('p', '', app.tr('externalTerminalConfirm', { name: application.name }));
      const session = app.state?.sessions.find(item => item.id === sessionId);
      const buttons = element('div', 'actions');
      buttons.append(textButton(app.tr('cancel'), () => action('resolve', { id, allow: false }), 'x'),
        textButton(app.tr('connect'), () => action('resolve', { id, allow: true }), 'plug'));
      view.replaceChildren(heading, element('p', '', [session?.name, status.host].filter(Boolean).join(' · ')),
        element('p', 'muted', app.tr('externalTerminalScope')), buttons);
    } else if (status?.connection) {
      const { application } = status.connection;
      view.replaceChildren(element('p', '', [application.name, status.host, app.tr('externalConnected')].join(' · ')),
        element('p', '', app.tr('externalTerminalCounts', counts)),
        element('p', 'muted', app.tr('externalTerminalDetachHint')),
        textButton(app.tr('sshDisconnect'), () => action('disconnect', {}), 'unlink'));
    } else {
      view.replaceChildren(element('p', '', [status?.host, app.tr('externalDisconnected')].filter(Boolean).join(' · ')));
      if (terminals.length) view.append(element('p', '', app.tr('externalTerminalCounts', counts)));
      if (counts.detached) view.append(element('p', 'muted', app.tr('externalTerminalResumeHint')));
      if (status?.candidates.length) view.append(...status.candidates.map(candidate => textButton(candidate.name, () => action('request', {
        application: candidate.id, ...toolOwnerArgs(app.toolOwner),
      }), 'square-terminal')));
      else view.append(element('p', 'muted', app.tr('noExternalTerminal')));
    }
  };
  update();
  return { key: '', update };
}
