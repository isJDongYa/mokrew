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
import type { Fields } from '@mokrew/contracts/field-values';
import type { DocxLayoutProfile } from '@mokrew/docx-shared/reflow';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import { wordPaperSelection, type WordPaperRange } from './word-paper-input.js';
import { wordFontMetricsId, missingWordFonts } from './word-typography.js';
import { wordPageMetrics } from './word/render/word-page-metrics.js';
import { wordFragmentStart, wordFragmentEnd } from './word/render/word-paragraph-flow.js';
import { selectedWordFonts } from './word/render/word-selected-fonts.js';

type PageSource = {
  root: HTMLElement;
  revision(): number | undefined;
  prefix(): { resume(reason: 'idle'): void } | undefined;
  screen(): { pages: readonly HTMLElement[]; roots: readonly ParentNode[] } | undefined;
  environment(): {
    review: string; layout: string; marks: boolean; fontEpoch: number;
    profile: DocxLayoutProfile; typography?: OfficeTypography;
  };
  readingRange(): WordPaperRange | undefined;
  provisional(): boolean;
  send(report: Fields): Promise<unknown>;
};

// All panes share the order, including a report already sent by a closed pane.
let lastSerial = 0;
function nextSerial() {
  return lastSerial = Math.max(lastSerial + 1, Math.round((performance.timeOrigin + performance.now()) * 1000));
}

// Print and screen share addresses. Print-only selections and merged
// records do not refer to the active root and never publish their spans.
function wordPaperAddresses(papers:readonly HTMLElement[],roots:readonly ParentNode[]) {
  return papers.map((page, i) => ({
      label: page.dataset.pageLabel || String(i + 1),
      sectionId: page.dataset.wordSection,
      storyType: page.dataset.wordStoryType,
      blank: page.hasAttribute('data-blank-section-page'),
      metrics: wordPageMetrics(page),
      width: parseFloat(page.style.inlineSize),
      height: parseFloat(page.style.minBlockSize),
      spans: Array.from((roots[i] ?? page).querySelectorAll<HTMLElement>('p[data-paragraph]')).filter(p =>
        !p.closest('[data-word-story],.word-page-notes,.word-note-entry,.word-note-separator,[data-word-text-box],.word-text-box-story')).map(p => ({
        paragraphId: p.dataset.paragraph, start: wordFragmentStart(p),
        ...(p.hasAttribute('data-word-continues') ? { end: wordFragmentEnd(p) } : {}),
        ...(p.closest('[data-word-repeated-header]') ? { repeated: true } : {}),
      })),
    }));
}

// Only AST addresses and measured metadata cross the preview boundary.
// A parked page keeps its original fragment without mounting it on screen.
export function createWordPaperReports(source: PageSource) {
  const viewId = crypto.randomUUID();
  const printViewId = viewId + '/print';
  let timer = 0;
  let generation = 0;

  function send(id: string, revision: number, serial: number, fields: Fields) {
    return source.send({ view: 'word-paper-positions', viewId: id, revision, serial, ...fields });
  }
  function describe(pages: readonly HTMLElement[], roots: readonly ParentNode[], root: HTMLElement, screen: boolean) {
    const { review, layout, marks, fontEpoch, profile, typography } = source.environment();
    const range = wordPaperSelection(source.root);
    return {
      profile: profile.id,
      environment: [review, layout, marks, document.fonts.status, fontEpoch, navigator.language,
        window.devicePixelRatio, profile.id, profile.version, wordFontMetricsId(typography)].join('/'),
      missingFonts: missingWordFonts(typography).length > 0,
      pages: wordPaperAddresses(pages, roots),
      selection: range ?? (screen ? source.readingRange() : undefined),
      glyphs: selectedWordFonts(root, range, typography),
    };
  }
  function invalidate(close = false) {
    ++generation;
    window.clearTimeout(timer);
    const revision = source.revision();
    if (revision === undefined) return;
    void send(viewId, revision, nextSerial(), {
      primary: true, close, environment: 'pending', pages: [],
    }).catch(() => {});
  }
  function schedule() {
    const revision = source.revision();
    if (revision === undefined) return;
    const current = ++generation;
    const pending = source.prefix();
    const serial = nextSerial();
    window.clearTimeout(timer);
    timer = window.setTimeout(() => {
      if (current !== generation || source.revision() !== revision || source.provisional()) return;
      const screen = source.screen();
      if (!screen) return;
      void send(viewId, revision, serial, {
        primary: true, complete: !pending, ...describe(screen.pages, screen.roots, source.root, true),
      }).catch((error: unknown) => {
        if (current === generation && source.revision() === revision && !/版本/u.test(String(error)))
          console.warn('Word layout unavailable');
      }).finally(() => {
        if (pending && source.prefix() === pending) window.requestIdleCallback(() => pending.resume('idle'), { timeout: 300 });
      });
    }, pending ? 0 : 140);
  }
  function print(revision: number, merged: boolean) {
    const active = () => !merged && source.revision() === revision;
    function clear() {
      if (active()) void send(printViewId, revision, nextSerial(), {
        purpose: 'print', environment: 'pending', pages: [],
      }).catch(() => {});
    }
    function begin(signal: AbortSignal, sameRoot: boolean, paperOverride: boolean) {
      clear();
      // Reserve the serial before rendering so a stale print pass cannot replace a newer one.
      const serial = nextSerial();
      return (sheets: HTMLElement[], roots: readonly ParentNode[], root: HTMLElement) => {
        if (!sameRoot || signal.aborted || !active() || source.provisional()) return;
        void send(printViewId, revision, serial, {
          purpose: 'print', complete: true, paperOverride, ...describe(sheets, roots, root, false),
        }).catch(() => {});
      };
    }
    return { viewId: printViewId, begin, clear };
  }
  return { viewId, schedule, invalidate, print };
}
