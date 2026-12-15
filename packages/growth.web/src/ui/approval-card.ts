import { approvalDecision, approvalLabels, approvalOptions, pendingApproval } from '@mokrew/workbench/session-ui';
import type { ApprovalTarget, Session, ToolAuthorization, ToolCall, Turn } from '@mokrew/contracts/schema';
import { approvalTargetLabel } from '@mokrew/contracts/schema';
import { approvalCapability, describeTool } from './conversation-tools.js';
import { button, element, icon } from './dom.js';
import type { Workbench } from './web.js';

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
      const label = approvalTargetLabel(entry, entry.kind === 'operation' ? index === 0 ? description.target : '' : entry.value);
      return element('div', 'session-approval-target', label);
    }).filter(row => row.textContent));
  }
  target.addEventListener('change', drawTargets);

  function decide(decision: 'allow' | 'deny'): void {
    if (!active || allow.disabled) return;
    const { request } = active;
    const data = approvalDecision(active, decision, target.value as ApprovalTarget['kind'], scope.value as 'session' | 'workspace');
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
    const next = pendingApproval(session);
    card.hidden = !next;
    if (!session || !next) { active = undefined; return false }
    if (active?.request.id === next.request.id) return true;
    active = next;
    const confirmation = approvalLabels(next);
    title.textContent = app.tr(confirmation.title);
    allow.textContent = app.tr(confirmation.allow);
    allow.setAttribute('aria-label', allow.textContent);
    targetControl.hidden = scopeControl.hidden = Boolean(next.request.once);
    const description = describeTool(app, session, next.call);
    operation.textContent = description.title;
    const capability = approvalCapability(next.request.targets[0]);
    coverage.textContent = capability ? app.tr(capability[1]) : '';
    coverage.hidden = !capability;
    const options = approvalOptions(next, app.state?.workspaces ?? []);
    const labels = {
      file: 'approvalTargetFile', directory: options.targets.length === 1 ? 'approvalDirectoryOnly' : 'approvalTargetDirectory',
      operation: capability?.[0] ?? 'approvalTargetOperation',
    } as const;
    target.replaceChildren(...options.targets.map(kind => option(kind, app.tr(labels[kind]))));
    scope.replaceChildren(...options.scopes.map(value => option(value, value === 'session'
      ? app.tr('approvalScopeSession') : app.tr('approvalScopeWorkspace') + ' · ' + options.workspace?.name)));
    const parameters = next.call.input;
    detail.hidden = !next.request.targets.some(entry => entry.kind === 'operation') || !Object.keys(parameters).length;
    detail.open = false;
    detailBody.textContent = detail.hidden ? '' : JSON.stringify(parameters, null, 2);
    feedback.hidden = true;
    allow.disabled = deny.disabled = target.disabled = scope.disabled = false;
    drawTargets();
    return true;
  }

  return { element: card, update, focus: () => (active?.request.once ? allow : target).focus({ preventScroll: true }) };
}
