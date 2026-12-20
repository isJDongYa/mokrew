import { wordReadingOrder } from './word-reading-order.js';
import { finishWordPrint, type WordPrintSource } from './word-print-snapshot.js';
import { openWordPrintPreview, wordPrintPaper, wordPrintSelection } from './word-print-view.js';
import { wordFieldPagination } from './word/render/word-field-pagination.js';
import { object as obj, records as list, stringValue as text, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { PrintPreviews, PrintedImage } from '@mokrew/document/ui/office-print';
import type { WordEditingContext } from './word-editing.js';
import { wordPrintSurface } from './word-pagination.js';

export function createWordPrinter(context: WordEditingContext, printPreviews: PrintPreviews) {
  const { app, host, documentRoot, scope, pagination, currentWordRange, wordEditable, wordSurface } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  return async function printWordDocument(merged?: Fields, mode: 'preview' | 'print' | 'pdf' | 'images' | 'manual' | 'quick' = 'preview'): Promise<void> {
    const directPrint = mode === 'print' || mode === 'manual' || mode === 'quick';
    if (printPreviews.visible) return;
    await context.commitInline();
    const item = context.document;
    if (context.lifetime.aborted || !item || printPreviews.visible) return;
    const word = obj(merged?.word ?? context.model);
    const settings = obj(word.settings);
    const flags = obj(settings.flags);
    const reverseFold = flags.bookFoldRevPrinting === true;
    if (!merged) pagination.prefix?.resume('print');
    const useVisiblePages = !merged && !pagination.folded && pagination.pages.length;
    const stream = useVisiblePages ? context.targets?.stream : undefined;
    const currentMode = context.review.projection;
    const pages = useVisiblePages ? pagination.pages : pagination.renderWordPapers(word, documentRoot, currentMode === 'markup', true);
    const hasRevisions = list(word.revisions).length > 0;
    const selection = !merged && wordEditable() ? currentWordRange() : undefined;
    const selectedWord = selection && wordPrintSelection(word,selection);
    const focus = selection && wordSurface.focusElement();
    const caretPage = focus?.checkVisibility() && focus.getBoundingClientRect().bottom > documentRoot.getBoundingClientRect().top
      && focus.getBoundingClientRect().top < documentRoot.getBoundingClientRect().bottom
      ? Number(focus.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) : undefined;
    const output = <T>(view: 'word-print-pdf'|'word-print-images', base64: string, plan: unknown, signal: AbortSignal) =>
      finishWordPrint(item, signal, () => app.api<WordPrintSource>('document.status', scope, signal),
        revision => app.api<{content:T}>('document.preview', {...scope, view, revision, base64, plan}, signal));
    const printReports = pagination.reports.print(item.revision, !!merged);
    const dialog = openWordPrintPreview(app, {
      directPrint, quickPrint:mode==='quick', selectionAvailable:Boolean(selectedWord), sectionIds:list(word.sections).map(s=>text(s.id)),
      fieldsAvailable:!merged && !hasRevisions && list(word.fields).some(f=>!f.locked),
      bookmarks:list(word.bookmarks), exportPdf: mode === 'pdf', exportImages: mode === 'images', manualDuplex: mode === 'manual',
      ...(mode==='pdf'?{pdfSource:{core:obj(obj(context.package.properties).core),
        styles:list(word.styles),blocks:list(word.blocks),bookmarks:list(word.bookmarks)}}:{}),
      name: item.name, current: merged ? 1 : caretPage || pagination.page, hasRevisions, hasComments: list(word.comments).length > 0,
      markup: currentMode === 'markup', fonts: context.typography?.faces ?? [],
      layout: reverseFold || flags.bookFoldPrinting === true ? 'booklet' : flags.printTwoOnOne === true ? 'two' : 'single',
      binding: reverseFold ? 'right' : 'left',
      pagesPerBooklet: number(obj(settings.values).bookFoldPrintingSheets),
      finalize: async (base64, plan, signal) => {
        const result = await output<{base64:string}>('word-print-pdf', base64, plan, signal);
        return result.content.base64;
      },
      images: async (base64, plan, signal) => {
        const result = await output<{images:PrintedImage[]}>('word-print-images', base64, plan, signal);
        return result.content.images;
      },
      read: async (markup, signal, output) => {
        const mode = markup ? 'markup' : 'final';
        const same=merged || mode===currentMode || !hasRevisions;
        const publish = printReports.begin(signal,
          same && !output.selection && !output.updateFields && !output.includeHidden, !!output.paper);
        if (same && !output.paper && !output.includeHidden && !output.selection && !output.updateFields &&
          !(wordEditable()&&documentRoot.querySelector('[data-word-hidden-run]'))) {
          publish(pages,stream?.roots()??pages,documentRoot);
          if (stream) return { ...stream.printSource(signal), comments: list(word.comments) };
          await context.images.ready();
          signal.throwIfAborted();
          return { pages, comments: list(word.comments) };
        }
        stream?.preserveFonts(signal);
        const projection = output.updateFields ? await context.read({view:'word-field-layout',viewId:printReports.viewId,command:{kind:'word.refreshFields',
          pagination:wordFieldPagination(pages,list(word.sections))}},signal) : same?undefined:
          await context.read({view:'workbench',reviewMode:mode}, signal);
        if (projection && projection.document.revision !== item.revision || context.document?.revision!==item.revision) {
          throw new Error(local(['文档已变更，请重新打开打印预览', 'The document changed. Reopen print preview.']));
        }
        signal.throwIfAborted();
        const projectedWord:Fields={...(output.selection?selectedWord:projection?obj(projection.content.word):word),
          includeHiddenText:output.includeHidden};
        const measuring = wordPrintSurface(host);
        try {
          const projectedPages = pagination.renderWordPapers(wordPrintPaper(projectedWord, output.paper), measuring, markup, true);
          measuring.append(...projectedPages);
          await context.images.ready();
          signal.throwIfAborted();
          wordReadingOrder(projectedPages, scope.id + '-print', local);
          publish(projectedPages,projectedPages,measuring);
          return { pages: projectedPages, comments: list(projectedWord.comments) };
        } finally { measuring.remove() }
      },
    });
    // The dialog's close event is queued. A new paper gesture can already
    // be selecting text by the time it runs. Never replace that gesture
    // (or a newer preview) with the pre-print range.
    const returnToPaper = new AbortController();
    const signal = AbortSignal.any([context.lifetime, returnToPaper.signal]);
    const supersede = () => { if (!dialog.open) returnToPaper.abort() };
    for (const type of ['pointerdown', 'keydown', 'beforeinput'] as const) {
      window.addEventListener(type, supersede, { capture:true, signal });
    }
    printPreviews.own(dialog, { close(current) {
      if (current) printReports.clear();
      const restore = !signal.aborted && current;
      returnToPaper.abort();
      if (restore && !context.lifetime.aborted && selection && item.revision===context.document?.revision && wordEditable()) {
        documentRoot.focus({preventScroll:true});
        context.place(selection,false);
      }
    } });
  };
}
