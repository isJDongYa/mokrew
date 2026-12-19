import type { Session, WorkbenchRecord } from '@mokrew/contracts/schema';
import { pendingMessages, queueCommand, queueOrder, type PendingAction, type PendingItem } from '@mokrew/contracts/pending';
import { referenceLabel } from '@mokrew/contracts/references';
import { activeTurn, editQueuedDraft, pendingLabels as kinds } from '@mokrew/workbench/session-ui';
import { button, element, icon, textButton, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';
import type { ComposerDraft } from './composer.js';

export function createQueueBar(app: Workbench, draft: ComposerDraft, focus: () => void, stop: (id?: string) => Promise<void>) {
  const root = element('section', 'queued');
  const line = element('div', 'queue-line');
  const panel = element('div', 'queue-items');
  panel.id = 'queue-' + crypto.randomUUID();
  panel.hidden = true;
  const toggle = button(app.tr('tuiQueue'), () => expand(panel.hidden), undefined, 'queue-toggle');
  toggle.setAttribute('aria-controls', panel.id);
  const preview = element('span', 'queue-preview');
  const stopButton = textButton(app.tr('queueStop'), () => app.act(() => stop(stopButton.dataset.turn)), 'square', 'queue-stop');
  line.append(toggle, preview, stopButton);
  root.append(line, panel);
  let stamp = '';
  let live: Session | undefined;
  let mutating = false;
  let confirming = '';
  function expand(open: boolean) {
    panel.hidden = !open;
    confirming = '';
    stamp = '';
    update(live);
  }
  panel.addEventListener('keydown', e => {
    if (e.key !== 'Escape') return;
    e.stopPropagation();
    expand(false);
    toggle.focus();
  });
  function update(session?: Session) {
    live = session;
    if (!session) { root.hidden = true; return }
    const active = activeTurn(session);
    const turnId = active?.id ?? session.goal?.checkingTurnId;
    const items = pendingMessages(session);
    const queued = items.filter(item => item.kind === 'queued');
    const paused = !!session.queuePaused;
    if (confirming && confirming !== queueOrder(session)) confirming = '';
    root.hidden = !items.length && !turnId && !paused;
    if (root.hidden) panel.hidden = true;
    const key = JSON.stringify([app.language, items.map(i => [i.kind, i.input.requestId, i.input.pendingVersion]),
      turnId, active?.status, paused, draft.pending, draft.value.queueEdit?.target.requestId, mutating, confirming, panel.hidden]);
    if (stamp === key) return;
    stamp = key;
    const busy = !!draft.pending || mutating;
    stopButton.hidden = !turnId || !!session.replacement;
    stopButton.disabled = busy || active?.status === 'stopping';
    stopButton.dataset.turn = turnId;
    stopButton.dataset.hint = app.tr(queued.length ? 'queueStopPending' : 'queueStop');
    toggle.setAttribute('aria-expanded', String(!panel.hidden));
    toggle.replaceChildren(icon(panel.hidden ? 'chevron-up' : 'chevron-down'));
    for (const [kind, label] of Object.entries(kinds)) {
      const count = items.filter(item => item.kind === kind).length;
      if (count) toggle.append(element('span', 'queue-count ' + kind, app.tr(label) + ' ' + count));
    }
    if (paused) toggle.append(element('span', 'queue-count paused', app.tr('queuePaused')));
    if (!items.length && !paused) toggle.append(app.tr('tuiQueue'));
    toggle.setAttribute('aria-label', toggle.textContent ?? app.tr('tuiQueue'));
    const next = queued[0]?.input;
    preview.textContent = next ? app.tr('queueNext') + '  ' + (next.text.trim() || next.references.map(referenceLabel).join('、')) : '';
    const previous = panel.scrollTop;
    panel.replaceChildren();
    if (panel.hidden) return;
    const run = (action: PendingAction, item?: PendingItem, position?: number) => app.act(async () => {
      if (busy || mutating || draft.pending) return;
      const prior = draft.value;
      if (action === 'withdraw' && (prior.queueEdit || prior.submission || prior.pendingRequestId || prior.replace || prior.directive)) {
        throw new Error(app.tr('queueConflict'));
      }
      mutating = true;
      if (action === 'withdraw') { draft.restoring = true; draft.update?.() }
      confirming = '';
      update(live);
      try {
        const saved = action === 'withdraw' ? await app.flushDraft(session.id, prior, true) : undefined;
        if (action === 'withdraw' && prior !== draft.value) throw new Error(app.tr('queueConflict'));
        const result = await app.api<{ restored?: WorkbenchRecord }>('message.queue', {
          ...queueCommand(session, action, item, position), destination: 'composer', draftRevision: saved?.revision ?? 0 });
        if (result.restored) {
          delete draft.restoring;
          app.restoredDraft(result.restored);
          if (root.isConnected) { expand(false); focus() }
        }
        await app.refresh();
      } finally {
        mutating = false;
        if (draft.restoring) { delete draft.restoring; draft.update?.() }
        update(live);
      }
    });
    const header = element('div', 'queue-manage');
    const pause = button(app.tr(paused ? 'resumeQueue' : 'pauseQueue'), () => run(paused ? 'resume' : 'pause'), undefined, 'queue-pause');
    pause.disabled = busy;
    header.append(pause);
    if (queued.length) {
      const clear = button(app.tr(confirming ? 'clearQueueConfirm' : 'clearQueue'), () => {
        if (confirming) run('clear');
        else { confirming = queueOrder(session); update(live) }
      }, undefined, 'queue-clear');
      clear.disabled = busy;
      header.append(clear);
      if (confirming) header.append(button(app.tr('cancel'), () => { confirming = ''; update(live) }));
    }
    panel.append(header);
    if (!items.length) panel.append(element('span', 'queue-empty', app.tr('queueEmpty')));
    for (const item of items) {
      const row = element('div', 'queue-item');
      row.dataset.request = item.input.requestId;
      row.dataset.kind = item.kind;
      const title = element('span', 'queue-kind', app.tr(kinds[item.kind]) + ' ' + (item.position ?? ''));
      title.dataset.hint = item.id;
      const content = element('div', 'queue-content', item.input.source.kind === 'goal' ? app.tr('goalContinuation') : item.input.text);
      for (const ref of item.input.references) {
        const link = button(referenceLabel(ref), () => app.act(() => app.openConversationReference(ref, session)), undefined, 'queue-ref');
        link.dataset.hint = 'path' in ref && ref.path || referenceLabel(ref);
        content.append(link);
      }
      const controls = element('div', 'queue-controls');
      if (item.kind === 'queued') {
        if (active?.status === 'running' && !session.replacement) {
          controls.append(button(app.tr('queueSteer'), () => run('steer', item), undefined, 'queue-steer'));
        }
        controls.append(button(app.tr('edit'), () => app.act(async () => {
          const value = editQueuedDraft(draft.value, item);
          if (!value) throw new Error(app.tr('queueConflict'));
          delete draft.feedback;
          app.putDraft(session.id, value);
          expand(false);
          focus();
        }), 'pencil', 'queue-edit'));
      }
      if (item.kind === 'undelivered') controls.append(button(app.tr('queueRecover'), () => run('recover', item), undefined, 'queue-recover'));
      if (item.kind === 'queued' || item.kind === 'supplement' || item.kind === 'undelivered') {
        const options: MenuAction[] = [];
        const pos = item.position;
        if (pos && pos > 1) {
          options.push({ label: app.tr('queueFirst'), run: () => run('move', item, 1) },
            { label: app.tr('queueUp'), run: () => run('move', item, pos - 1) });
        }
        if (pos && pos < queued.length) options.push({ label: app.tr('queueDown'), run: () => run('move', item, pos + 1) });
        options.push({ label: app.tr('queueWithdraw'), run: () => run('withdraw', item) },
          { label: app.tr('queueRemove'), danger: true, run: () => run('remove', item) });
        if (item.kind === 'supplement') controls.append(button(app.tr('queueWithdraw'), () => run('withdraw', item), 'undo-2', 'queue-withdraw'));
        const more = button(app.tr('more'), () => app.popups.menu(more, options, { session: true }), 'ellipsis', 'queue-more');
        controls.append(more);
      }
      for (const control of controls.querySelectorAll('button')) control.disabled = busy;
      row.append(title, content, controls);
      panel.append(row);
    }
    panel.scrollTop = previous;
  }
  return { element: root, update, reveal: () => expand(true), get busy() { return mutating } };
}
