import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import { element, textButton } from './dom.js';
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
    const key = JSON.stringify(status);
    if (key === rendered) return;
    rendered = key;
    if (status?.pending) {
      const { id, application, sessionId } = status.pending;
      const heading = element('p', '', app.tr('externalTerminalConfirm', { name: application.name }));
      const session = app.state?.sessions.find(item => item.id === sessionId);
      const buttons = element('div', 'actions');
      buttons.append(textButton(app.tr('cancel'), () => action('resolve', { id, allow: false }), 'x'),
        textButton(app.tr('connect'), () => action('resolve', { id, allow: true }), 'plug'));
      view.replaceChildren(heading, ...(session ? [element('p', 'muted', session.name)] : []), buttons);
    } else if (status?.connection) {
      const { application } = status.connection;
      view.replaceChildren(element('p', '', application.name),
        textButton(app.tr('sshDisconnect'), () => action('disconnect', {}), 'unlink'));
    } else if (status?.candidates.length) {
      view.replaceChildren(...status.candidates.map(candidate => textButton(candidate.name, () => action('request', {
        application: candidate.id, ...toolOwnerArgs(app.toolOwner),
      }), 'square-terminal')));
    } else view.replaceChildren(element('p', 'muted', app.tr('noExternalTerminal')));
  };
  update();
  return { key: '', update };
}
