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
import { readView } from '@mokrew/document/ui/document-results';
import { reader, shape, text } from '@mokrew/contracts/response-checks';
import { object, records, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { SlideEditorCursor, SlideEditorDocument as View, SlideEditorHost } from './slide-editor-host.js';
import type { createSlideWorkspace } from './slide-workspace.js';
import type { createSlideEditHistory } from './slide-edit-history.js';
import type { mountSlideNotesPane } from './slide-notes-pane.js';
import type { createSlidePlayer } from './slide-player.js';
import type { createPresentationMedia } from './slide-media-frame.js';
import { readSlideTypography, type SlideTypography } from './slide-typography.js';

const readFont = reader(shape({base64: text}), 'document.resource');

type Scene = {
  pages: ReturnType<typeof createSlideWorkspace>;
  edits: ReturnType<typeof createSlideEditHistory>;
  notes: ReturnType<typeof mountSlideNotesPane>;
  player: ReturnType<typeof createSlidePlayer>;
  media: ReturnType<typeof createPresentationMedia>;
};

// A preview can finish after another edit, save or font request. Publish its
// resources only after the workbench has rechecked the load generation.
export function createSlideProjection(session: SlideEditorHost, cursor: SlideEditorCursor,
  { pages, edits, notes, player, media }: Scene) {
  const { app, scope, lifetime } = session;
  const { dataset } = cursor.documentRoot;
  const local = (label: Caption) => officeLabel(app, label);
  let typography: SlideTypography | undefined;
  let timer: number | undefined;
  let delay = 100;

  function cancelRetry() {
    if (timer !== undefined) window.clearTimeout(timer);
    timer = undefined;
    delay = 100;
  }

  function retry(): void {
    if (lifetime.aborted || timer !== undefined) return;
    timer = window.setTimeout(() => {
      timer = undefined;
      if (lifetime.aborted) return;
      if (session.loading) retry();
      else app.act(session.document ? session.watch : session.load);
    }, delay);
    delay = Math.min(2_000, delay * 2);
  }

  function replaceFonts(next?: SlideTypography) {
    for (const face of typography?.faces ?? []) document.fonts.delete(face);
    for (const face of next?.faces ?? []) document.fonts.add(face);
    typography = next;
  }

  lifetime.addEventListener('abort', () => {
    cancelRetry();
    replaceFonts();
    delete dataset.slideFontsPending;
  }, { once: true });

  function outdated(view: View) {
    return view.revision < Number(dataset.currentDocumentRevision ?? -1);
  }

  async function prepare(value: { document: View; content: Fields }, signal: AbortSignal) {
    const { document: source, content } = value;
    if (outdated(source)) {
      retry();
      return;
    }
    const changed = session.document?.revision !== source.revision || content.revision !== session.snapshot.revision;
    const fonts = changed || !typography ? records(object(content.presentation).embeddedFonts) : undefined;
    const clear = () => { delete dataset.slideFontsPending };
    if (fonts?.length) {
      dataset.slideFontsPending = String(source.revision);
      signal.addEventListener('abort', clear, { once: true });
    }
    try {
      const next = fonts && await readSlideTypography(fonts, resource =>
        app.api('document.resource', { ...scope, resource, revision: source.revision }, signal).then(readFont));
      if (signal.aborted || lifetime.aborted) return;
      const latest = readView(await app.api('document.status', scope, signal));
      return function project(preserveDraft: boolean) {
        edits.observeRevision(latest);
        const inline = cursor.currentSlideInlineEditor();
        if (preserveDraft && latest.mode === 'edit' && (inline || notes.focused)) {
          // Preserve edits started during the read. A formatting command can
          // also restore a pristine selection while an earlier save finishes.
          if (session.document && !inline?.hasDraft() && edits.savedAt(latest)) {
            return { cleanCursor: latest.cleanCursor };
          }
          return;
        }
        if (outdated(source) || latest.revision !== source.revision
            || latest.astRevision !== undefined && latest.astRevision !== content.revision) {
          retry();
          return;
        }
        if (next) replaceFonts(next);
        const revision = latest.astRevision ?? (typeof content.revision === 'number' ? content.revision : undefined);
        if (revision === undefined) delete source.astRevision;
        else source.astRevision = revision;
        if (changed) media.resources.reset();
        return { changed, restore: pages.prepareReload(value) };
      };
    } finally {
      if (fonts?.length && !signal.aborted) {
        signal.removeEventListener('abort', clear);
        clear();
      }
    }
  }

  // An input can close during a status read. An open editor will request
  // its own refresh on close, while an editor that already left cannot.
  function trackDraft() {
    const editing = Boolean(cursor.currentSlideInlineEditor());
    return (latest: View) => {
      if (!session.document || latest.revision <= session.document.revision) return false;
      if (!cursor.currentSlideInlineEditor()) return editing;
      edits.observeRevision(latest);
      return false;
    };
  }

  function published(source: View) {
    player.active?.syncSource();
    edits.observeRevision(source);
    dataset.previewDocumentRevision = String(source.revision);
    if (source.astRevision !== undefined) dataset.previewAstRevision = String(source.astRevision);
    cancelRetry();
  }

  function retainSave(source: View, saved: View) {
    const retain = pages.retainPages(source);
    if (!retain || source.mode !== 'edit' || source.astRevision === undefined || source.astRevision !== session.snapshot.revision
        || saved.id !== source.id || saved.path !== source.path || saved.name !== source.name || saved.mode !== source.mode
        || saved.cursor !== source.cursor || saved.dirty || saved.cleanCursor !== source.cursor || saved.revision < source.revision) return;
    // A successful write with the same cursor is insufficient. The current
    // session, AST, rendered pages and in-flight drafts must all agree.
    return (latest: View) => {
      if (lifetime.aborted || session.loading || session.signal?.aborted || session.document !== source
          || latest.id !== saved.id || latest.revision !== saved.revision || latest.astRevision !== source.astRevision
          || latest.version !== saved.version || latest.path !== saved.path || latest.mode !== saved.mode
          || latest.cursor !== saved.cursor || latest.cleanCursor !== saved.cleanCursor || latest.dirty
          || latest.canRedo !== source.canRedo || latest.canUndo !== source.canUndo
          || outdated(latest) || !retain(latest)) return false;
      edits.observeRevision(latest);
      dataset.previewDocumentRevision = String(latest.revision);
      return true;
    };
  }

  return {
    prepare, published, retry, retainSave, trackDraft,
    get typography() { return typography },
    missingFonts() {
      return [...(typography?.substitutions ?? [])]
        .map(([name, replacement]) => name + ' · ' + local(['已替换为 ', 'Substituted with ']) + replacement);
    },
    requirePrintable(source: View) {
      if (dataset.slideFontsPending !== undefined || outdated(source)
          || source.astRevision !== undefined && source.astRevision !== session.snapshot.revision) {
        retry();
        throw new Error(local(['正在更新字体和页面，请稍后再打印', 'Slide layout is updating. Try printing again shortly.']));
      }
    },
  };
}
