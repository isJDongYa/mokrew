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
import type { Session, Turn } from '@mokrew/contracts/schema';
import { executionElapsed, toolOutcome, turnActivity } from '@mokrew/workbench/tool-ui';
import { messageCards } from './growth-views.js';
import { renderToolExecution, type ToolExecution } from './conversation-tools.js';
import { element, icon, syncChildren } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

// A single disclosure owns the chronological list. Text is readable immediately;
// selecting a tool inspects just its result, leaving the other rows compact.
function thoughtView(app: Workbench) {
  const panel = element('div', 'assistant-thought');
  const label = element('span', 'assistant-thought-label');
  const viewport = element('div', 'assistant-thought-viewport');
  const content = document.createTextNode('');
  viewport.tabIndex = 0;
  viewport.setAttribute('role', 'region');
  label.id = 'mokrew-thought-' + crypto.randomUUID();
  viewport.setAttribute('aria-labelledby', label.id);
  viewport.append(content);
  panel.append(icon('brain'), label, viewport);
  let follow = true;
  let live = false;
  viewport.addEventListener('scroll', () => {
    follow = viewport.scrollHeight - viewport.clientHeight - viewport.scrollTop < 8;
  });
  return {
    element: panel,
    update(text: string, streaming: boolean, duration?: number) {
      const title = streaming ? app.tr('thinkingNow') : duration === undefined ? app.tr('modelReasoning')
        : app.tr('thoughtDuration', { seconds: duration < 1000 ? Math.max(1, Math.round(duration / 100)) / 10 : Math.round(duration / 1000) });
      if (title !== label.textContent) label.textContent = title;
      if (content.data !== text) {
        if (text.startsWith(content.data)) content.appendData(text.slice(content.length));
        else content.data = text;
        if (streaming || live) queueMicrotask(() => { if (follow && panel.isConnected) viewport.scrollTop = viewport.scrollHeight });
      }
      live = streaming;
    },
  };
}

export function createExecution(app: Workbench) {
  const root = element('section', 'turn-activity');
  const toggle = element('button', 'activity-toggle');
  const label = element('span', 'activity-title');
  const elapsed = element('span', 'activity-elapsed');
  const list = element('div', 'tool-event-list');
  list.hidden = true;
  list.id = 'mokrew-activity-' + crypto.randomUUID();
  toggle.type = 'button';
  toggle.append(icon('chevron-right'), label, elapsed);
  toggle.setAttribute('aria-controls', list.id);
  toggle.setAttribute('aria-expanded', 'false');
  const messages = element('div', 'growth-messages');
  const cards = messageCards(app, messages);
  root.append(toggle, list, messages);
  let tools = new Map<string, { stamp: string; view: ToolExecution }>();
  let thoughts = new Map<number, ReturnType<typeof thoughtView>>();
  let session: Session;
  let turn: Turn;
  let clock: ReturnType<typeof setInterval> | undefined;
  const tr = (key: Parameters<Workbench['tr']>[0], values?: Record<string, string | number>) => app.tr(key, values);

  function clear() {
    for (const { view } of tools.values()) view.dispose();
    tools.clear();
    thoughts.clear();
    list.replaceChildren();
  }

  function renderList() {
    const rows: HTMLElement[] = [];
    const nextTools = new Map<string, { stamp: string; view: ToolExecution }>();
    const nextThoughts = new Map<number, ReturnType<typeof thoughtView>>();
    const terminal = app.state?.terminalStreams[session.id];
    const stream = app.state?.streams[session.id];
    const thought = (index: number, text: string, live: boolean, duration?: number) => {
      const view = thoughts.get(index) ?? thoughtView(app);
      view.update(text, live, duration);
      nextThoughts.set(index, view);
      rows.push(view.element);
    };
    for (const [index, step] of turn.steps.entries()) {
      if (step.kind !== 'assistant') continue;
      if (step.reasoning?.trim()) thought(index, step.reasoning, false, step.reasoningDurationMs);
      for (const call of step.tools) {
        const tool = call.completion ? { ...call, result: call.completion } : call;
        const key = index + ':' + call.id;
        const old = tools.get(key);
        const pages = tool.result?.views?.filter(view => view.type === 'webpage'
          && app.state?.browser.some(page => page.sessionId === session.id && page.id === view.resource));
        const stamp = JSON.stringify([app.language, session.workspaceId, tool, pages]);
        const entry = old?.stamp === stamp ? old : { stamp, view: renderToolExecution(app, session, tool, old?.view.state()) };
        entry.view.setLiveOutput(tool.state === 'running' && terminal?.turnId === turn.id && terminal.callId === tool.id ? terminal.text : '');
        nextTools.set(key, entry);
        rows.push(entry.view.element);
      }
    }
    if (turn.stage === 'model' && stream?.turnId === turn.id && stream.reasoning?.trim()) {
      thought(turn.steps.length, stream.reasoning, turn.status === 'running' && !stream.text && stream.reasoningDurationMs === undefined,
        stream.reasoningDurationMs);
    }
    for (const [key, entry] of tools) if (nextTools.get(key) !== entry) entry.view.dispose();
    tools = nextTools;
    thoughts = nextThoughts;
    syncChildren(list, rows);
  }

  toggle.addEventListener('click', () => {
    list.hidden = !list.hidden;
    toggle.setAttribute('aria-expanded', String(!list.hidden));
    if (list.hidden) clear();
    else renderList();
  });
  list.addEventListener('tool-inspect', event => {
    for (const { view } of tools.values()) if (view.element !== event.target) view.close();
  });
  list.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.defaultPrevented) return;
    event.stopPropagation();
    toggle.focus({ preventScroll: true });
    toggle.click();
  });

  function tick() {
    const value = executionElapsed(turn.startedAt, turn.endedAt, tr);
    if (elapsed.textContent !== value) elapsed.textContent = value;
  }
  return {
    element: root,
    update(current: Session, next: Turn, visible: boolean) {
      session = current;
      turn = next;
      root.setAttribute('aria-label', app.tr('executionHistory'));
      const active = ['running', 'waiting', 'stopping'].includes(turn.status);
      const calls = turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools : []);
      cards.update(visible ? calls : [], session.workspaceId);
      const failures = calls.filter(tool => {
        const status = toolOutcome(tool.completion ? { ...tool, result: tool.completion } : tool).status;
        return status === 'failed' || status === 'uncertain';
      }).length;
      const parts: string[] = [];
      if (active) parts.push(turnActivity(turn, app.state?.streams[session.id], tr));
      if (calls.length) parts.push(calls.length === 1 ? app.tr('executionSingle') : app.tr('executionCount', { count: calls.length }));
      if (failures) parts.push(app.tr('executionFailures', { count: failures }));
      label.textContent = parts.join(' · ') || app.tr('modelReasoning');
      toggle.title = label.textContent;
      root.toggleAttribute('data-live', active);
      root.toggleAttribute('data-issues', !!failures);
      if (active && !clock) clock = setInterval(tick, 1000);
      if (!active) { clearInterval(clock); clock = undefined }
      if (active || turn.endedAt) tick();
      else elapsed.textContent = '';
      if (!list.hidden) renderList();
    },
    dispose() { clearInterval(clock); cards.dispose(); clear() },
  };
}
