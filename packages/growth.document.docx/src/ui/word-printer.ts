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
import { readPaths, readWordAsset } from './word-action-results.js';
import { finite, flag, isObject, list as items, optional, reader, shape, text as stringField } from '@mokrew/contracts/response-checks';
import { wordReadingOrder } from './word-reading-order.js';
import { finishWordPrint, type WordPrintSource } from './word-print-snapshot.js';
import { openWordPrintPreview, wordPrintPaper, wordPrintSelection, type WordPrintOptions } from './word-print-view.js';
import { wordFieldPagination } from './word/render/word-field-pagination.js';
import { optionalField, object as obj, records as list, stringValue as text, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { toolOwnerArgs, type Tab } from '@mokrew/workbench/workbench';
import { documentImages } from '@mokrew/document/ui/office-images';
import type { PrintPreviews, PrintedImage } from '@mokrew/document/ui/office-print';
import type { WordEditingContext } from './word-editing.js';
import type { WordPdfProtection } from './word-pdf-protection.js';
import type { WordImagePreferences } from './word-print-images.js';
import { wordPrintSurface } from './word-pagination.js';
import { wordPageWindow } from './word-page-window.js';
import { readWordTypography } from './word-typography.js';

type PrintMode = 'preview' | 'print' | 'pdf' | 'images' | 'manual' | 'quick';
type PrintActions = {
  input: { readonly composing: boolean; finish(): Promise<boolean> };
  showingCodes(): boolean;
  restoreFile(): () => void;
};
type PrintDocument = NonNullable<WordEditingContext['document']>;
const label = optional(stringField);
const printSource = {
  id:stringField, path:label, revision:finite, dirty:flag, binding:label, historyNode:label, savedNode:label,
};
const readStatus = reader(shape<WordPrintSource>(printSource), 'print source');
const readPrintPreview = reader(shape({
  document:shape<PrintDocument>({
    ...printSource, version:stringField, workspaceId:label, name:stringField, mode:stringField, format:stringField,
    canUndo:flag, canRedo:flag,
  }),
  content:isObject,
}), 'print preview');
const readTicket = reader(shape({ content:shape({ ticket:stringField, revision:finite }) }), 'print ticket');
const readPdf = reader(shape({ content:shape({ base64:stringField }) }), 'printed PDF');
const readImages = reader(shape({ content:shape({
  images:items(shape<PrintedImage>({ base64:stringField, label:stringField })),
}) }), 'printed images');
const imagePreferences = new WeakMap<Tab, WordImagePreferences>();

function preferences(tab: Tab) {
  let value = imagePreferences.get(tab);
  if (!value) imagePreferences.set(tab, value = {});
  return value;
}

export function createWordPrinter(context: WordEditingContext, printPreviews: PrintPreviews, actions: PrintActions) {
  const { app, host, documentRoot, scope, pagination, currentWordRange, wordEditable, wordSurface, tab, lifetime } = context;
  const local = (caption: Caption) => officeLabel(app, caption);

  async function prepare(mode: PrintMode, merged?: Fields, other?: Tab, row?: AbortSignal) {
    const signal = row ? AbortSignal.any([lifetime, row]) : lifetime;
    const unavailable = () => signal.aborted || (!row && printPreviews.visible);
    if (unavailable()) return;
    if (!other) {
      if (actions.input.composing && !await actions.input.finish()) return;
      await context.commitInline();
    }
    const restoreDraft = !row && (other || merged) ? actions.restoreFile() : undefined;
    if (other?.resource) await app.pendingOfficeEdits.get(other.resource);
    if (unavailable() || !context.document || (other && !other.resource)) return;
    const target = other ? { id: other.resource, workspace: other.workspaceId, ...toolOwnerArgs(other) } : scope;
    const preview = (reviewMode: string, signal: AbortSignal) => app.api(
      'document.preview', { ...target, view: 'workbench', reviewMode }, signal).then(readPrintPreview);
    const peer = other && await preview('markup', signal);
    const item = peer?.document ?? context.document;
    if (unavailable() || item.format !== 'docx' || item.id !== target.id) return;
    const word = obj(merged?.word ?? (peer ? peer.content.word : context.model));
    const pkg = peer ? obj(peer.content.wordPackage) : context.package;
    const readAsset = (resource: string, signal: AbortSignal) => app.api(
      'document.resource', { ...target, resource: resource.replace(/^echo-resource:/u, ''), revision: item.revision }, signal).then(readWordAsset);
    const peerFonts = peer && await readWordTypography(list(word.fonts), resource => readAsset(resource, signal));
    const release = () => {
      for (const face of peerFonts?.faces ?? []) window.document.fonts.delete(face);
    };
    if (unavailable()) { release(); return }
    if (row) signal.addEventListener('abort', release, { once: true });
    const settings = obj(word.settings);
    const flags = obj(settings.flags);
    const reverseFold = flags.bookFoldRevPrinting === true;
    if (!peer && !merged) pagination.prefix?.resume('print');
    // Field instructions and index markers can change line widths on screen.
    const visible = !peer && !merged && !pagination.folded && !(wordEditable() && actions.showingCodes()) && pagination.pages.length;
    const stream = visible ? context.targets?.stream : undefined;
    const currentMode = peer ? 'markup' : context.review.projection;
    const pages = peer ? [] : visible ? pagination.pages : pagination.renderWordPapers(word, documentRoot, currentMode === 'markup', true);
    const hasRevisions = list(word.revisions).length > 0;
    const selection = !peer && !merged && wordEditable() ? currentWordRange() : undefined;
    const selectedWord = selection && wordPrintSelection(word, selection);
    const focus = selection && wordSurface.focusElement();
    const caretPage = focus?.checkVisibility() && focus.getBoundingClientRect().bottom > documentRoot.getBoundingClientRect().top
      && focus.getBoundingClientRect().top < documentRoot.getBoundingClientRect().bottom
      ? Number(focus.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) : undefined;
    const output = (view: 'word-print-pdf' | 'word-print-images', base64: string, plan: unknown, signal: AbortSignal,
      protection?: WordPdfProtection, forFolder?: boolean) =>
      finishWordPrint(item, signal, () => app.api('document.status', target, signal).then(readStatus),
        revision => app.api('document.preview', { ...target, view, revision, base64, plan, protection, forFolder },
          signal, false, Boolean(protection)));
    const printReports = pagination.reports.print(item.revision, Boolean(merged || peer));
    const fieldsAvailable = !peer && !merged && !hasRevisions && !list(pkg.signatures).length
      && !obj(settings.documentProtection).enforcement && list(word.fields).some(f => !f.locked);
    const options: WordPrintOptions = {
      directPrint: mode === 'print' || mode === 'manual' || mode === 'quick',
      quickPrint: mode === 'quick', manualDuplex: mode === 'manual', exportPdf: mode === 'pdf',
      selectionAvailable: Boolean(selectedWord), sectionIds: list(word.sections).map(s => text(s.id)), fieldsAvailable,
      bookmarks: list(word.bookmarks),
      ...(mode === 'images' ? {imageTarget:{
        preferences: preferences(other ?? tab), ...optionalField('workspace', target.workspace), source: item.name, ...optionalField('path', item.path),
        async save(path, pictures, signal) {
          const result = await app.api('document.save', {
            ...target, copy: 'word-page-images', revision: item.revision, path, pictures, directory: true,
          }, signal).then(readPaths);
          return result.paths;
        },
      }} : {}),
      ...(mode === 'pdf' && app.localRuntime && !merged && item.path ? {folder:{
        path: item.path, ...optionalField('workspace', target.workspace),
        async save(path, name, base64, plan, signal, protection) {
          const { content } = await output(
            'word-print-pdf', base64, plan, signal, protection, true).then(readTicket);
          const result = await app.api('document.save', {
            ...target, copy: 'word-print-pdf', revision: content.revision, ticket: content.ticket, path, name,
          }, signal).then(readPaths);
          const [saved] = result.paths;
          if (!saved) throw new Error(local(['找不到已导出的 PDF。', 'No PDF was exported.']));
          return saved;
        },
      }} : {}),
      ...(mode === 'pdf' ? {pdfSource:{ core: obj(obj(pkg.properties).core),
        styles: list(word.styles), blocks: list(word.blocks), bookmarks: list(word.bookmarks) }} : {}),
      name: item.name,
      current: peer ? Math.max(1, Number(localStorage.getItem(app.storage(':document-word-page:' + item.id))) || 1)
        : merged ? 1 : caretPage || pagination.page,
      hasRevisions, hasComments: list(word.comments).length > 0, markup: currentMode === 'markup',
      fonts: (peerFonts ?? context.typography)?.faces ?? [],
      layout: reverseFold || flags.bookFoldPrinting === true ? 'booklet' : flags.printTwoOnOne === true ? 'two' : 'single',
      binding: reverseFold ? 'right' : 'left',
      pagesPerBooklet: number(obj(settings.values).bookFoldPrintingSheets),
      async finalize(base64, plan, signal, protection) {
        const result = await output('word-print-pdf', base64, plan, signal, protection).then(readPdf);
        return result.content.base64;
      },
      async images(base64, plan, signal) {
        const result = await output('word-print-images', base64, plan, signal).then(readImages);
        return result.content.images;
      },
      async read(markup, signal, request) {
        const reviewMode = markup ? 'markup' : 'final';
        const same = merged || reviewMode === currentMode || !hasRevisions;
        const update = fieldsAvailable && request.updateFields;
        const simple = !peer && same && !request.selection && !update && !request.includeHidden;
        const publish = printReports.begin(signal, Boolean(simple), !!request.paper);
        if (simple && !request.paper && !(wordEditable() && documentRoot.querySelector('[data-word-hidden-run]'))) {
          publish(pages, stream?.roots() ?? pages, documentRoot);
          if (stream) return { ...stream.printSource(signal), comments: list(word.comments) };
          await context.images.ready();
          signal.throwIfAborted();
          return { pages, comments: list(word.comments) };
        }
        stream?.preserveFonts(signal);
        const projection = update ? await context.read({ view: 'word-field-layout', viewId: printReports.viewId,
          command: { kind: 'word.refreshFields', pagination: wordFieldPagination(pages, list(word.sections)) } }, signal)
          : same ? undefined : peer ? await preview(reviewMode, signal) : await context.read({ view: 'workbench', reviewMode }, signal);
        if (projection && (projection.document.id !== item.id || projection.document.revision !== item.revision)
          || !peer && context.document?.revision !== item.revision) {
          throw new Error(local(['文档已变更，请重新打开打印预览', 'The document changed. Reopen print preview.']));
        }
        signal.throwIfAborted();
        const projected: Fields = { ...(request.selection ? selectedWord : projection ? obj(projection.content.word) : word),
          includeHiddenText: request.includeHidden };
        const measuring = wordPrintSurface(host);
        try {
          // Resolve background tiles against the same revision as deferred media and embedded fonts.
          const images = peerFonts && documentImages(resource => readAsset(resource, signal), () => item.revision);
          const peers = peerFonts && images && { typography: peerFonts, url: images.url };
          const sheets = pagination.renderWordPapers(wordPrintPaper(projected, request.paper), measuring, markup, true,
            Boolean(peers), undefined, undefined, peers);
          measuring.append(...sheets);
          const resolved = await (images ?? context.images).ready();
          if (images) {
            const failed = resolved.find(image => image.status === 'rejected');
            if (failed) {
              const reason: unknown = failed.reason;
              throw reason;
            }
          }
          signal.throwIfAborted();
          wordReadingOrder(sheets, item.id + '-print', local);
          const comments = list(projected.comments);
          if (peerFonts) {
            const pages = wordPageWindow(sheets, measuring, peerFonts, readAsset, app.tr('retryDocumentPage'), signal);
            return { ...pages.printSource(signal), comments };
          }
          publish(sheets, sheets, measuring);
          return { pages: sheets, comments };
        } finally { measuring.remove() }
      },
    };
    return { options, item, selection, printReports, release, restoreDraft };
  }

  return async function printWordDocument(merged?: Fields, mode: PrintMode = 'preview', target?: Tab): Promise<void> {
    const other = target?.resource === scope.id && target.workspaceId === tab.workspaceId ? undefined : target;
    const ready = await prepare(mode, merged, other);
    if (!ready) return;
    const { options, item, selection, printReports, release, restoreDraft } = ready;
    if (options.folder) options.files = app.openDocumentTabs()
      .filter(t => t.workspaceId === tab.workspaceId && t.resource !== item.id && /\.do[ct][xm]$/iu.test(t.name))
      .flatMap(t => t.localFile ? [{ name: t.name, path: t.localFile, load: async (signal: AbortSignal) => {
        const prepared = await prepare('pdf', undefined, t, signal);
        if (!prepared) throw new Error(local(['请重新打开文稿', 'Reopen this document']));
        return prepared.options;
      } }] : []);
    let dialog: HTMLDialogElement;
    try { dialog = openWordPrintPreview(app, options) }
    catch (error) { release(); throw error }
    // A newer gesture or preview owns the selection by the time close fires.
    const returnToPaper = new AbortController();
    const signal = AbortSignal.any([lifetime, returnToPaper.signal]);
    const supersede = () => { if (!dialog.open) returnToPaper.abort() };
    for (const type of ['pointerdown', 'keydown', 'beforeinput'] as const) {
      window.addEventListener(type, supersede, { capture:true, signal });
    }
    printPreviews.own(dialog, { close(current) {
      release();
      if (current) printReports.clear();
      const restore = !signal.aborted && current;
      returnToPaper.abort();
      if (!restore) return;
      restoreDraft?.();
      if (selection && item.revision === context.document?.revision && wordEditable()) {
        documentRoot.focus({preventScroll:true});
        context.place(selection,false);
      }
    } });
  };
}
