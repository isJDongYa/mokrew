import type { ApprovalTarget, Session, ToolAuthorization, ToolCall, Turn } from '@mokrew/contracts/schema';
import { approvalCapability, describeTool } from './conversation-tools.js';
import { button, element, icon } from './dom.js';
import type { Workbench } from './web.js';

function pending(session: Session) {
  const turn = session.turns.find(item => item.id === session.activeTurnId);
  if (turn?.status !== 'waiting') return undefined;
  for (const step of turn.steps) {
    if (step.kind !== 'assistant') continue;
    for (const call of step.tools) {
      const request = call.authorization;
      if (call.state === 'permission' && request && 'targets' in request) return { turn, call, request };
    }
  }
}

export function createApprovalCard(app: Workbench) {
  const card = element('section', 'session-approval');
  card.dataset.approvalCard = '';
  card.hidden = true;
  const heading = element('h3', 'session-approval-title');
  heading.id = 'echo-approval-' + crypto.randomUUID();
  const title = element('span', '', app.tr('approvalRequired'));
  heading.append(icon('shield-check'), title);
  card.setAttribute('aria-labelledby', heading.id);
  const operation = element('p', 'session-approval-operation');
  const coverage = element('p', 'session-approval-coverage muted');
  const contents = element('div', 'session-approval-content');
  const paths = element('div', 'session-approval-targets');
  const detail = element('details', 'session-approval-detail');
  const detailBody = element('pre');
  detail.append(element('summary', '', app.tr('approvalCommandDetails')), detailBody);
  contents.append(operation, paths, coverage, detail);

  const controls = element('div', 'session-approval-controls');
  const target = element('select');
  target.name = 'target';
  const scope = element('select');
  scope.name = 'scope';
  const targetControl = element('label', 'session-approval-select');
  targetControl.append(element('span', '', app.tr('approvalTarget')), target);
  const scopeControl = element('label', 'session-approval-select');
  scopeControl.append(element('span', '', app.tr('approvalScope')), scope);
  const actions = element('div', 'session-approval-actions');
  const deny = button(app.tr('approvalReject'), () => decide('deny'), undefined, 'flat-button session-approval-deny');
  deny.dataset.approvalDeny = '';
  const allow = button(app.tr('approvalAllow'), () => decide('allow'), undefined, 'flat-button session-approval-allow');
  allow.dataset.approvalAllow = '';
  actions.append(deny, allow);
  controls.append(targetControl, scopeControl, actions);
  const feedback = element('p', 'session-approval-feedback');
  feedback.setAttribute('role', 'alert');
  feedback.hidden = true;
  card.append(heading, contents, controls, feedback);
  let active: { session: Session; turn: Turn; call: ToolCall; request: ToolAuthorization } | undefined;

  function option(value: string, label: string): HTMLOptionElement {
    const item = element('option', '', label);
    item.value = value;
    return item;
  }

  function drawTargets(): void {
    if (!active) return;
    const request = active.request;
    const authorized = target.value === 'directory' ? request.directoryTargets ?? request.targets : request.targets;
    const description = describeTool(app, active.session, active.call);
    paths.replaceChildren(...authorized.map((entry, index) => {
      const label = entry.label ?? (entry.kind === 'operation' ? index === 0 ? description.target : '' : entry.value);
      return element('div', 'session-approval-target', label);
    }).filter(row => row.textContent));
  }
  target.addEventListener('change', drawTargets);

  function decide(decision: 'allow' | 'deny'): void {
    if (!active || allow.disabled) return;
    const { session, turn, call, request } = active;
    const data = {
      sessionId: session.id, turnId: turn.id, callId: call.id, approvalId: request.id,
      decision, target: request.once ? undefined : target.value, scope: request.once ? undefined : scope.value,
    };
    feedback.hidden = true;
    allow.disabled = deny.disabled = target.disabled = scope.disabled = true;
    app.act(async () => {
      try {
        await app.api('approval.resolve', data);
        await app.refresh();
      } catch (error) {
        if (active?.request.id !== request.id) return;
        feedback.textContent = error instanceof Error ? error.message : String(error);
        feedback.hidden = false;
      } finally {
        if (active?.request.id === request.id) allow.disabled = deny.disabled = target.disabled = scope.disabled = false;
      }
    });
  }

  function update(session?: Session): boolean {
    const next = session && pending(session);
    card.hidden = !next;
    if (!session || !next) { active = undefined; return false }
    if (active?.request.id === next.request.id) return true;
    active = { ...next, session };
    title.textContent = app.tr(next.request.once ? 'confirmSessionStop' : 'approvalRequired');
    allow.textContent = app.tr(next.request.once ? 'confirmStopAction' : 'approvalAllow');
    targetControl.hidden = scopeControl.hidden = Boolean(next.request.once);
    const description = describeTool(app, session, next.call);
    operation.textContent = description.title;
    const capability = approvalCapability(next.request.targets[0]);
    coverage.textContent = capability ? app.tr(capability[1]) : '';
    coverage.hidden = !capability;
    const has = (kind: ApprovalTarget['kind']) => next.request.targets.some(entry => entry.kind === kind);
    target.replaceChildren();
    if (has('file')) {
      target.append(option('file', app.tr('approvalTargetFile')), option('directory', app.tr('approvalTargetDirectory')));
    } else {
      const isDirectory = has('directory');
      target.append(option(isDirectory ? 'directory' : 'operation',
        app.tr(isDirectory ? 'approvalDirectoryOnly' : capability?.[0] ?? 'approvalTargetOperation')));
    }
    scope.replaceChildren(option('session', app.tr('approvalScopeSession')));
    const workspace = app.state?.workspaces.find(item => item.id === session.workspaceId);
    if (workspace) scope.append(option('workspace', app.tr('approvalScopeWorkspace') + ' · ' + workspace.name));
    const parameters = next.call.input;
    detail.hidden = !has('operation') || !Object.keys(parameters).length;
    detail.open = false;
    detailBody.textContent = detail.hidden ? '' : JSON.stringify(parameters, null, 2);
    feedback.hidden = true;
    allow.disabled = deny.disabled = target.disabled = scope.disabled = false;
    drawTargets();
    return true;
  }

  return { element: card, update, focus: () => (active?.request.once ? allow : target).focus({ preventScroll: true }) };
}
