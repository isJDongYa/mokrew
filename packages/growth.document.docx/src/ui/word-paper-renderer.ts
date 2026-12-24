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
import { optionalField, itemAt, records as list, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { createWordBlockRenderer, wordPageImage, type WordRender } from './word-block-renderer.js';
import { docxLayoutProfiles, type DocxLayoutProfile } from '@mokrew/docx-shared/reflow';
import { wordTextBoxFlows } from './word-text-box.js';
import { renderWordWatermark } from './word-watermark.js';
import { type WordFloatingFrame } from './word/render/word-floating-layout.js';
import { prepareWordFloatingTable } from './word/render/word-floating-table.js';
import type { WordReflowCache } from './word/render/word-reflow.js';
import type { WordPageTransfer } from './word/render/word-continuation.js';
import { wordPages } from './word/render/word-pages.js';

type PageOptions = {
  markup: boolean;
  printing: boolean;
  deferredImages: boolean;
  editable?: boolean;
  picture: (resource: string) => HTMLImageElement;
  pictureUrl?: (resource: string) => Promise<string>;
  hiddenBlocks?: ReadonlySet<number>;
  reflow?: { cache: WordReflowCache; view: Fields };
  profile: DocxLayoutProfile;
  typography?: OfficeTypography;
  transfer?: WordPageTransfer;
};

export function renderWordPages(word: Fields, viewport: HTMLElement, wordBlocks: ReturnType<typeof createWordBlockRenderer>,
  options: PageOptions) {
  const { markup, printing, deferredImages } = options;
  const floats = new Map<string, WordFloatingFrame>();
  const render: WordRender = { word, markup, printing, deferredImages, floats, ...optionalField('typography', options.typography), textBoxFlows: wordTextBoxFlows(list(word.blocks)) };
  return wordPages(word, viewport, (block, story) => {
    const node = itemAt(wordBlocks([block], render, story), 0);
    if (!story && block.type === 'table') prepareWordFloatingTable(node, block, floats);
    return node;
  }, !printing && options.editable, floats, mark =>
    renderWordWatermark(mark, resource => deferredImages ? wordPageImage(resource) : options.picture(resource)), options.pictureUrl, options.hiddenBlocks,
    options.reflow, options.profile, options.transfer);
}

// Conversion previews do not own an editor, a selection, a revision store or a write channel.
export function previewWordPages(app: Workbench, word: Fields, viewport: HTMLElement, signal: AbortSignal) {
  const profile = docxLayoutProfiles.standard;
  const blocks = createWordBlockRenderer({
    app, picture: wordPageImage, signal: () => signal,
    settings: () => ({
      editing: false, pages: true, wordLayoutProfile: profile, wordFieldCodes: false, wordIndexMarks: false,
      wordDesignMode: false, previewing: true, marks: false,
    }),
  });
  return renderWordPages(word, viewport, blocks, {
    markup: false, printing: true, deferredImages: true, picture: wordPageImage, profile,
  });
}
