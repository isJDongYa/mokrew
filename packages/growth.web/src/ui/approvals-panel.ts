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
import { strings } from '@mokrew/contracts/field-values';
import type { ApprovalRule } from '@mokrew/contracts/schema';
import { tabKey } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { workspacePicker } from './explorer.js';
import { workspacePathLabel } from './file-search-hit.js';
import { approvalCapability, toolTitle } from './conversation-tools.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const targetIcons = { file: 'file', directory: 'folder', operation: 'shield-check' } as const;

export function createApprovalsPanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const body = element('div', 'file-panel approvals-panel');
  const list = element('div', 'file-list approvals-tree');
  list.setAttribute('role', 'region');
  list.setAttribute('aria-label', app.tr('approvals'));
  const picker = workspacePicker(app, tab, 'approvalsWorkspace', update);
  body.append(picker.head, list);
  host.append(body);

  let stamp = '';
  let foldKey: string | undefined;
  let folded = new Set<string>();
  const pending = new Set<string>();

  function branch(key: string, name: string, glyph: string, depth: number, entries: HTMLElement[], sessionId?: string): HTMLElement {
    const node = element('div', 'approval-branch');
    if (sessionId) node.dataset.approvalSession = sessionId;
    else node.dataset.approvalBranch = key;
    const children = element('div', 'approval-children');
    children.id = 'approval-group-' + crypto.randomUUID();
    children.append(...(entries.length ? entries : [element('p', 'approval-empty', app.tr('approvalsNone'))]));
    children.style.setProperty('--approval-depth', String(depth + 1));
    const disclosure = element('span', 'file-disclosure');
    disclosure.dataset.expandable = '';
    disclosure.setAttribute('aria-hidden', 'true');
    const row = button(name, () => {
      if (!folded.delete(key)) folded.add(key);
      if (foldKey) localStorage.setItem(foldKey, JSON.stringify([...folded]));
      showChildren();
    }, undefined, 'file-row approval-branch-toggle');
    row.dataset.approvalNode = key;
    row.style.setProperty('--approval-depth', String(depth));
    row.setAttribute('aria-controls', children.id);
    row.replaceChildren(disclosure, icon(glyph), element('span', 'file-name', name));
    function showChildren(): void {
      children.hidden = folded.has(key);
      row.setAttribute('aria-expanded', String(!children.hidden));
    }
    showChildren();
    node.append(row, children);
    return node;
  }

  function entry(rule: ApprovalRule, root: string | undefined, depth: number): HTMLElement {
    const { target } = rule;
    const capability = approvalCapability(target);
    const expiredTab = target.capability === 'browser.tab' && !app.state?.browser.some(tab => tab.id === target.value);
    const title = capability ? app.tr(capability[0]) : toolTitle(app, rule.tool);
    const name = target.kind === 'operation' ? target.label ?? title : workspacePathLabel(target.value, root);
    const row = element('div', 'approval-rule');
    row.dataset.approvalRule = rule.id;
    row.dataset.approvalScope = rule.scope;
    row.style.setProperty('--approval-depth', String(depth));
    const text = element('div', 'approval-rule-copy');
    const primary = element('span', 'approval-rule-target', name);
    primary.title = target.kind === 'operation' ? name : target.value;
    text.append(primary);
    if (name !== title) text.append(element('span', 'approval-rule-tool muted',
      expiredTab ? title + ' · ' + app.tr('approvalClosedTab') : title));
    const revoke = button(app.tr('revokeApproval'), () => app.act(async () => {
      if (pending.has(rule.id)) return;
      const focused = document.activeElement === revoke;
      pending.add(rule.id);
      revoke.disabled = true;
      try {
        await app.api('approval.revoke', { id: rule.id });
        await app.refresh();
        if (focused && !revoke.isConnected && document.activeElement === document.body) {
          const group = rule.scope === 'workspace' ? 'workspace' : 'session:' + rule.sessionId;
          (list.querySelector<HTMLElement>('[data-approval-node="' + CSS.escape(group) + '"]')
            ?? list.querySelector<HTMLElement>('[data-approval-node="sessions"]'))?.focus();
        }
      } finally {
        pending.delete(rule.id);
        list.querySelector<HTMLButtonElement>('[data-approval-rule="' + CSS.escape(rule.id) + '"] [data-approval-revoke]')
          ?.removeAttribute('disabled');
      }
    }), 'shield-minus', 'approval-revoke');
    revoke.dataset.approvalRevoke = '';
    revoke.setAttribute('aria-label', app.tr('revokeApproval') + ' · ' + name);
    revoke.disabled = pending.has(rule.id);
    row.append(icon(targetIcons[target.kind]), text, revoke);
    return row;
  }

  function update(): void {
    const workspace = picker.update();
    const key = workspace && app.storage(':approval-folds:' + tabKey({ ...tab, workspaceId: workspace.id }));
    if (key !== foldKey) {
      foldKey = key;
      try {
        const saved:unknown=JSON.parse(key ? localStorage.getItem(key) ?? '[]' : '[]');
        folded=new Set(strings(saved)?saved:[]);
      }
      catch { folded = new Set<string>() }
    }
    if (!workspace) {
      if (stamp !== 'no-workspace') list.replaceChildren(element('div', 'navigator-feedback', app.tr('chooseWorkspace')));
      stamp = 'no-workspace';
      return;
    }
    const shared: ApprovalRule[] = [];
    const direct = new Map<string, ApprovalRule[]>();
    for (const rule of app.state?.approvals ?? []) {
      if (rule.scope === 'workspace' && rule.workspaceId === workspace.id) shared.push(rule);
      if (rule.scope !== 'session' || !rule.sessionId) continue;
      const group = direct.get(rule.sessionId);
      if (group) group.push(rule);
      else direct.set(rule.sessionId, [rule]);
    }
    const own = (app.state?.sessions ?? []).filter(session => session.workspaceId === workspace.id)
      .flatMap(({ id, name }) => {
        const rules = direct.get(id);
        return rules ? [{ id, name, rules }] : [];
      });
    const next = JSON.stringify([workspace.id, workspace.path, shared, own,
      app.state?.browser.map(tab => tab.id)]);
    if (next === stamp) return;
    stamp = next;
    const scroll = list.scrollTop;
    const active = document.activeElement instanceof HTMLElement && list.contains(document.activeElement) ? document.activeElement : undefined;
    const ruleId = active?.closest<HTMLElement>('[data-approval-rule]')?.dataset.approvalRule;
    const nodeId = active?.dataset.approvalNode ?? active?.closest<HTMLElement>('[data-approval-session]')?.dataset.approvalSession;
    const rows = (rules: ApprovalRule[], depth: number) => rules.map(rule => entry(rule, workspace.path, depth));
    list.replaceChildren(
      branch('workspace', app.tr('workspace'), 'folder', 0, rows(shared, 1)),
      branch('sessions', app.tr('approvalsSessions'), 'messages-square', 0,
        own.map(session => branch('session:' + session.id, session.name, 'message-square', 1, rows(session.rules, 2), session.id))),
    );
    list.scrollTop = scroll;
    const restored = ruleId && list.querySelector<HTMLElement>('[data-approval-rule="' + CSS.escape(ruleId) + '"] [data-approval-revoke]');
    const branchControl = nodeId && [...list.querySelectorAll<HTMLElement>('[data-approval-node]')]
      .find(node => node.dataset.approvalNode === nodeId || node.dataset.approvalNode === 'session:' + nodeId);
    (restored || branchControl || undefined)?.focus({ preventScroll: true });
  }

  return { key: tabKey(tab), update };
}
