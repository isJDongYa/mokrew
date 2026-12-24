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
import type { WordRibbonCommand } from './word-tools.js';
import { omitUndefined, optionalField, itemAt, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { isWordTextEditable } from './word-format-controls.js';
import type { WordHistorySelection, WordPaperPoint } from './word-paper-input.js';
import { newWordParagraphId, wordParagraphSelection } from './word-paragraphs.js';
import type { TargetHost } from './word-selection-target.js';
import { mountWordTextDrag } from './word-text-drag.js';

export type TextDropHost = Pick<TargetHost, 'documentRoot' | 'paragraphs' | 'surface' | 'file' | 'model' | 'wordEditable'> & {
  app: Workbench;
  readonly drawing: boolean;
  canTransfer(range: WordHistorySelection): boolean;
  pasteText(data: { plain: string; html?: string }, target: WordPaperPoint, before: WordHistorySelection): Promise<void>;
  flushWordRibbon(): void;
  place(range: WordHistorySelection, reveal: boolean): boolean | undefined;
  applySelection(command: WordRibbonCommand, before: WordHistorySelection, after: WordHistorySelection): Promise<void>;
  formatBar: (() => void) | undefined;
};

export function mountWordTextDrop(host: TextDropHost, signal: AbortSignal): void {
  const { app, documentRoot, surface: wordSurface, wordEditable, flushWordRibbon } = host;
  const { wordNodes, wordControlParagraphs, wordNoteParagraphs, wordPageStoryParagraphs, wordTextBoxParagraphs } = host.paragraphs;
  const enabled = () => {
    const word = host.model;
    return !signal.aborted && !host.drawing && wordEditable() && word.trackChanges !== true
      && obj(obj(word.settings).documentProtection).enforcement !== true;
  };
  const writable = (id: string) => wordNodes.has(id) && !wordPageStoryParagraphs.has(id) && !wordNoteParagraphs.has(id)
    && !wordTextBoxParagraphs.has(id) && !wordControlParagraphs.has(id) && isWordTextEditable(list(wordNodes.get(id)?.runs));
  mountWordTextDrag(documentRoot, signal, {
    start: () => {
      if (!enabled() || !host.file) return;
      const word = host.model;
      const text = wordSurface.read();
      if (!text?.plain || !writable(text.range.start.paragraphId)) return;
      const { start, end } = text.range;
      const body = list(word.blocks);
      const ids = start.paragraphId === end.paragraphId ? [start.paragraphId] :
        body.slice(body.findIndex(p => p.id === start.paragraphId), body.findIndex(p => p.id === end.paragraphId) + 1)
          .map(p => String(p.id));
      if (ids[0] !== start.paragraphId || ids.at(-1) !== end.paragraphId || !ids.every(writable)
        || ids.length > 1 && !host.canTransfer(text.range)) return;
      host.formatBar?.();
      return { ...text, ids, revision: host.file.revision };
    },
    writable: (id, source) => enabled() && host.file?.revision === source.revision && writable(id)
      && (source.ids.length === 1 || list(host.model.blocks).some(p => p.id === id)),
    contains: ({ ids, range: { start, end } }, { paragraphId, offset }) => ids.includes(paragraphId)
      && (paragraphId !== start.paragraphId || offset >= start.offset)
      && (paragraphId !== end.paragraphId || offset <= end.offset),
    collapse: target => {
      host.place({ start: target, end: target }, true);
      // The drag handler consumes pointerup, so the normal paper flush is skipped.
      flushWordRibbon();
    },
    drop: (source, target, copy) => app.act(async () => {
      if (!enabled() || host.file?.revision !== source.revision || !writable(target.paragraphId)
        || !source.ids.every(writable)) return;
      if (source.ids.length > 1) {
        const { start, end, backward } = source.range;
        if (!copy && start.offset === 0 && end.offset === text(wordNodes.get(end.paragraphId)?.text).length
            && !source.ids.includes(target.paragraphId) &&
            (target.offset === 0 || target.offset === text(wordNodes.get(target.paragraphId)?.text).length)) {
          await host.applySelection({ kind: 'word.moveParagraphs', paragraphIds: source.ids,
            targetParagraphId: target.paragraphId, position: target.offset ? 'after' : 'before' },
            source.range, source.range);
          return;
        }
        const newParagraphIds = source.ids.slice(1).map(newWordParagraphId);
        const head = !copy && target.paragraphId === end.paragraphId
          ? { paragraphId: start.paragraphId, offset: start.offset + target.offset - end.offset } : target;
        const after = { start: head, end: { paragraphId: itemAt(newParagraphIds,newParagraphIds.length-1), offset: end.offset }, ...optionalField('backward', backward) };
        await host.applySelection({ kind: 'word.moveText', startParagraphId: start.paragraphId, startOffset: start.offset,
          endParagraphId: end.paragraphId, endOffset: end.offset, targetParagraphId: target.paragraphId,
          targetOffset: target.offset, copy, newParagraphIds }, source.range, after);
        return;
      }
      if (copy) {
        await host.pasteText({ plain: source.plain, html: source.html }, target, source.range);
        return;
      }
      const { start, end, backward } = source.range;
      const length = end.offset - start.offset;
      const offset = target.paragraphId === start.paragraphId && target.offset > end.offset ? target.offset - length : target.offset;
      const after = omitUndefined({ ...wordParagraphSelection(target.paragraphId, offset, offset + length), backward });
      await host.applySelection({ kind: 'word.moveText', startParagraphId: start.paragraphId, startOffset: start.offset,
        endParagraphId: end.paragraphId, endOffset: end.offset, targetParagraphId: target.paragraphId, targetOffset: target.offset },
        source.range, after);
    }),
  });
}
