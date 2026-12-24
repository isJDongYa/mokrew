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
import { diagnosticMessage } from '@mokrew/contracts/diagnostics';
import { records as list } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { SlideEditorCursor, SlideEditorHost, SlidePanelState } from './slide-editor-host.js';
import type { mountSlideNotesPane } from './slide-notes-pane.js';
import type { mountSlideKeyboardNudge } from './slide-canvas-geometry.js';
import type { createSlideTextRecovery } from './slide-text-recovery.js';
import { finalCommand, finalPresentation } from './slide-local-review.js';

type ActiveEdits = {
  notes: ReturnType<typeof mountSlideNotesPane>;
  nudge: ReturnType<typeof mountSlideKeyboardNudge>;
  recovery: ReturnType<typeof createSlideTextRecovery>;
};

export function createSlideActivity(session: SlideEditorHost, cursor: SlideEditorCursor, panes: SlidePanelState,
  { notes, nudge, recovery }: ActiveEdits) {
  const { app, tab, lifetime } = session;
  const { host, status } = session.panes;
  const local = (caption: Caption) => officeLabel(app, caption);
  const summary = element('span', 'slide-summary-status');
  const activity = element('span', 'slide-activity-status');
  summary.hidden = activity.hidden = true;
  activity.setAttribute('role', 'status');
  const dirty = element('span', 'slide-dirty-status');
  const drafts = button(local(['恢复文字草稿', 'Recover text drafts']), event => recovery.show(event.currentTarget as HTMLElement),
    'rotate-ccw', 'slide-draft-status');
  dirty.setAttribute('role', 'status');
  dirty.textContent = local(['未保存', 'Unsaved']);
  drafts.hidden = dirty.hidden = true;
  const after = status.children[1] ?? null;
  for (const node of [activity, summary, dirty, drafts]) status.insertBefore(node, after);

  const banner = element('div', 'office-slide-final');
  banner.hidden = true;
  const resumeEditing = button(local(['恢复编辑', 'Resume editing']), () => {
    if (cursor.editable) app.act(() => session.apply({ command: finalCommand(false) }));
  });
  banner.append(element('span', '', local(['此演示文稿已标记为定稿', 'This presentation is marked as final'])), resumeEditing);
  host.prepend(banner);

  function syncSummary(): void {
    banner.hidden = !session.document || !finalPresentation(cursor.presentation);
    resumeEditing.hidden = !cursor.editable;
    summary.hidden = !session.document;
    if (summary.hidden) return;
    const editable = session.document?.mode === 'edit';
    const total = list(cursor.presentation.slides).length;
    let label = local(['编辑', 'Editing']);
    if (!editable) {
      const position = Math.min(cursor.slide + 1, total) + ' / ' + total;
      label = total ? position + ' · ' + app.tr('read') : app.tr('read');
    } else if (panes.master) label = local(['母版视图', 'Master view']);
    else if (cursor.shapes.length) {
      const count = cursor.shapes.length;
      label = local([`选中 ${count} 个对象`, `${count} ${count === 1 ? 'object' : 'objects'} selected`]);
    }
    if (summary.textContent !== label) summary.textContent = label;
  }

  type SlideTask = 'save' | 'image';
  const tasks = new Map<SlideTask, Promise<void>>();
  let reserved: Promise<void> | undefined;
  let pendingSaves = 0;
  let deferredSaves = 0;
  let failure: { kind: SlideTask; message: string } | undefined;
  function syncActivity(): void {
    const saving = tasks.has('save');
    const rendering = tasks.has('image');
    let feedback = '';
    if (saving) feedback = local(['保存中…', 'Saving…']);
    else if (rendering) feedback = local(['正在生成幻灯片图片…', 'Rendering slide image…']);
    else if (failure) {
      const label = failure.kind === 'save' ? local(['保存失败', 'Save failed']) : local(['生成图片失败', 'Image export failed']);
      feedback = label + ' · ' + failure.message;
    }
    activity.hidden = !feedback;
    activity.toggleAttribute('data-slide-task-error', !saving && !rendering && Boolean(failure));
    activity.title = feedback;
    if (activity.textContent !== feedback) activity.textContent = feedback;
    dirty.hidden = !session.document?.dirty || saving;
  }
  function runTask(kind: SlideTask, run: () => Promise<void>): Promise<void> {
    const existing = tasks.get(kind);
    if (existing && kind === 'image') return existing;
    if (failure?.kind === kind) failure = undefined;
    const task = Promise.resolve().then(run).catch((error: unknown) => {
      failure = { kind, message: diagnosticMessage(error) };
    }).finally(() => {
      if (tasks.get(kind) === task) tasks.delete(kind);
      if (!lifetime.aborted) syncActivity();
    });
    tasks.set(kind, task);
    syncActivity();
    return task;
  }

  function syncDraft(): void {
    const recoverable = recovery.hasDraft;
    drafts.hidden = !recoverable;
    if (session.document) app.markTabDirty(tab, session.document.dirty || recoverable || notes.hasDraft
      || pendingSaves > 1 || tasks.has('save') && recovery.pending);
  }

  function requireResolvedDrafts(): void {
    if (recovery.hasDraft) {
      throw new Error(local(['请先处理待恢复的幻灯片文字草稿', 'Resolve the presentation text drafts first']));
    }
  }

  function save(): Promise<void> {
    // Finish the live editor synchronously. A second Save may describe a
    // different draft even while the first disk operation is in flight.
    nudge.finish();
    const previous = tasks.get('save');
    const pendingNote = notes.pending;
    const prepared = cursor.commitInput();
    if (previous && session.pending === reserved && !pendingNote) {
      return Promise.all([previous, prepared]).then(() => {});
    }
    reserved = session.pending;
    pendingSaves++;
    const reserve = () => {
      const write = session.reserveSave(async queued => {
        await Promise.all([previous, prepared, queued]);
        requireResolvedDrafts();
      });
      reserved = session.pending;
      return write;
    };
    // Reserve the save between the edits already submitted and any later
    // commands. A note whose previous write is pending can enqueue another
    // command during flush, so let it do that before reserving its save.
    const deferred = pendingNote || deferredSaves > 0;
    if (deferred) deferredSaves++;
    const write = deferred ? Promise.all([previous, prepared]).then(reserve).finally(() => { deferredSaves-- }) : reserve();
    return runTask('save', () => write.finally(() => { pendingSaves-- }));
  }

  return {
    save, requireResolvedDrafts, syncSummary, syncDraft,
    get saving() { return tasks.get('save') },
    image(run: () => Promise<void>) { return runTask('image', run) },
    sync() {
      syncActivity();
      syncSummary();
      syncDraft();
    },
  };
}
