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
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordPaperSelectionBand } from './word-paper-selection-band.js';
import { wordColumnResize } from './word-column-resize.js';
import { mountWordFloatingMove } from './word-floating-move.js';
import { mountWordFormattingMarks, wordMarkOptions, wordBookmarkMarks, type WordBreakTarget } from './word-formatting-marks.js';
import { mountWordPaperTouch } from './word-paper-touch.js';
import { isWordTabStops, wordRulers } from './word-ruler.js';
import { mountWordTableBorderTool, type WordTableBorderMode } from './word-table-border-tool.js';
import { mountWordTableHandles } from './word-table-handles.js';
import { wordDisplayedInsets } from './word/render/word-paragraph-width.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { optionalField, itemAt, object as obj, records as list, numeric as number, stringValue as text } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordPageStoryEdit } from './word-page-editor.js';
import type { WordTablePen } from './word-table-border-panel.js';
import type { createWordSelectionCommands } from './word-selection-commands.js';

type PaperTools = {
  signal: AbortSignal;
  editable: boolean;
  ruler: HTMLElement;
  center: HTMLElement;
  officeRibbon: ReturnType<typeof createOfficeRibbon>;
  wordActions: ReturnType<typeof createWordSelectionCommands>;
  wordTablePen: WordTablePen;
  marks: ReturnType<typeof wordMarkOptions>;
  readonly borderMode: WordTableBorderMode | undefined;
  readonly story: WordPageStoryEdit | undefined;
  readonly section: string | undefined;
  readonly drawing: boolean;
  showingMarks(): boolean;
  snap: Parameters<typeof mountWordFloatingMove>[2]['snap'];
  anchorAt(x: number, y: number): HTMLElement | undefined;
  syncRibbon(): void;
  exitBorderMode(): void;
};

export function mountWordPaperTools(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, ops: PaperTools) {
  const { app, host, documentRoot, currentWordRange, wordSurface, wordTarget, wordEditable, selection: paperSelection, model: word } = context;
  const { wordNodes, wordNoteParagraphs, wordPageStoryParagraphs, wordTextBoxParagraphs, wordControlParagraphs } = context.paragraphs;
  const { signal, editable, ruler, center, officeRibbon, wordActions, wordTablePen, syncRibbon } = ops;
  const local = (caption: Caption) => officeLabel(app, caption);
  const command = (edit: { command: WordCommand<'word.setParagraphFormat' | 'word.setSectionLayout'> }) => app.act(() => context.write(edit));
  const { structural } = wordEditing;
  const canSelect = () => wordEditable() && !context.inStory && !ops.drawing && !wordEditing.painter.current;

  function removePaperBreak(target: WordBreakTarget, anchor: HTMLElement): void {
    const revision = context.document?.revision;
    if (!structural()) return;
    const write = (command: WordCommand<'word.setParagraphFormat' | 'word.deleteHardBreak' | 'word.deleteSectionBreak'>) => app.act(async () => {
      await context.commitInline();
      if (context.document?.revision !== revision || !wordEditable()) return;
      await context.write({ command });
    });
    if (!('sectionId' in target)) {
      const { paragraphId, ordinal, breakType } = target;
      write(ordinal === undefined ? { kind: 'word.setParagraphFormat', paragraphId, paragraphFormat: { pageBreakBefore: false } }
        : { kind: 'word.deleteHardBreak', paragraphId, ordinal, breakType });
      return;
    }
    const sections = list(word.sections);
    const index = sections.findIndex(section => section.id === target.sectionId);
    const following = index >= 0 ? sections[index + 1] : undefined;
    if (!following) return;
    const layout = obj(following.pageLayout);
    const details = number(layout.width) + ' × ' + number(layout.height) + ' pt · ' + (number(obj(layout.columns).count) || 1)
      + local([' 栏', ' columns']);
    const title = local(['删除分节符', 'Delete section break']);
    const modal = element('dialog', 'editor-close-dialog word-break-confirmation');
    modal.setAttribute('aria-label', title);
    const actions = element('div', 'actions');
    actions.append(button(app.tr('cancel'), () => modal.close(), undefined, 'flat-button'),
      button(local(['合并并保留后节版式', 'Merge using the following layout']), () => {
        modal.close();
        write({ kind: 'word.deleteSectionBreak', sectionId: target.sectionId });
      }, undefined, 'primary-button'));
    modal.append(element('header', '', title),
      element('p', '', local(['合并此分节符两侧的内容，采用后节的页面设置。', 'Merge the sections on both sides using the following section’s layout.'])),
      element('p', '', details), actions);
    host.append(modal);
    const dispose = () => { if (modal.open) modal.close() };
    signal.addEventListener('abort', dispose, { once: true });
    modal.addEventListener('close', () => {
      signal.removeEventListener('abort', dispose);
      modal.remove();
      anchor.focus({ preventScroll: true });
    }, { once: true });
    modal.showModal();
  }

  let clearBorder: (() => void) | undefined;
  let tableResize: ReturnType<typeof wordColumnResize> | undefined;
  if (structural()) {
    const writeTable = (native: WordDocumentEditCommand) => {
      const revision = context.document?.revision;
      app.act(async () => {
        await context.commitInline();
        if (context.lifetime.aborted || !wordEditable()) return;
        if (context.document?.revision !== revision) {
          throw new Error(local(['表格已更新，请在当前位置重新操作。', 'The table changed. Try again at its current position.']));
        }
        await context.write({ command: native });
      });
    };
    clearBorder = mountWordTableBorderTool(documentRoot, signal, {
      pen: wordTablePen, mode: () => ops.borderMode, exit: ops.exitBorderMode, commit: writeTable,
    });
    tableResize = wordColumnResize(documentRoot, writeTable, local, signal);
    mountWordTableHandles(documentRoot, signal, {
      label: local, commit: writeTable, anchorAt: ops.anchorAt,
      select: paperSelection.selectWordCells,
      selectionFinished: paperSelection.table.showWordTableSelectionTools,
    });
  } else if (ops.borderMode) ops.exitBorderMode();
  if (wordEditable()) {
    wordPaperSelectionBand(documentRoot, signal, {
      enabled: canSelect,
      selectParagraph: paragraphId => {
        const paragraph = wordNodes.get(paragraphId);
        if (!paragraph) return;
        context.place(wordParagraphSelection(paragraphId, 0, text(paragraph.text).length), true);
        wordActions.showWordFormatBar();
      },
      selectionChanged: paragraph => {
        paperSelection.selectWord(paragraph, window.getSelection());
        wordActions.showWordFormatBar();
      },
    });
    mountWordPaperTouch(documentRoot, signal, {
      text: paragraphId => text(wordNodes.get(paragraphId)?.text),
      select: range => context.place(range, true),
      menu: wordActions.openKeyboardMenu,
      label: local,
    });
    paperSelection.mountTextDrag(signal);
  }
  if (structural()) {
    mountWordFloatingMove(documentRoot, signal, {
      snap: ops.snap,
      enabled: () => canSelect() && !ops.borderMode,
      revision: () => context.document?.revision,
      select: node => paperSelection.selectWord(node),
      commit: command => app.act(() => context.write({ command })),
    });
  }

  const bookmarkMarks = wordBookmarkMarks(word);

  const refreshMarks = editable || bookmarkMarks.missing.size ? mountWordFormattingMarks(documentRoot, signal, {
    enabled: () => editable && ops.showingMarks(), filter: ops.marks, label: local, bookmarks: bookmarkMarks,
    select: target => context.place({ start: target, end: target }, true),
    ...optionalField('removeBreak', structural() ? removePaperBreak : undefined),
  }) : undefined;

  let refreshRulers: (() => void) | undefined;
  function mountRulers(pages: HTMLElement[], bodyParagraphs: ReadonlyMap<string, HTMLElement[]>) {
    if (!editable) return;
    const tableAtRuler = () => {
      const id = text(wordTarget.table?.id);
      if (!id) return;
      const selector = 'table[data-word-table="' + CSS.escape(id) + '"]';
      const focus = window.getSelection()?.focusNode;
      const selected = (focus instanceof Element ? focus : focus?.parentElement)?.closest<HTMLTableElement>(selector);
      if (selected && documentRoot.contains(selected)) {
        const geometry = selected.getBoundingClientRect();
        const viewport = documentRoot.getBoundingClientRect();
        if (geometry.bottom > viewport.top && geometry.top < viewport.bottom) return selected;
      }
      return pages[context.pagination.page - 1]?.querySelector<HTMLTableElement>(selector) ?? undefined;
    };
    const rulerPage = () => {
      const focused = wordSurface.focusElement()?.closest<HTMLElement>('.office-page');
      if (focused && !focused.hidden && !wordTarget.picture) {
        const box = focused.getBoundingClientRect(), view = documentRoot.getBoundingClientRect();
        if (box.bottom > view.top && box.top < view.bottom) return focused;
      }
      return tableAtRuler()?.closest<HTMLElement>('.office-page') ?? pages[context.pagination.page - 1];
    };
    refreshRulers = wordRulers(ruler, center, documentRoot, rulerPage, kind => {
      const id = text(wordTarget.paragraph?.id);
      const paper = rulerPage();
      if (!wordEditable() || !wordTarget.paragraph || wordTarget.table || !id || !paper || wordPageStoryParagraphs.has(id) || wordNoteParagraphs.has(id)
        || wordTextBoxParagraphs.has(id) || wordControlParagraphs.has(id)) return undefined;
      const selection = currentWordRange();
      const blocks = list(word.blocks);
      const from = blocks.findIndex(block => block.id === selection?.start.paragraphId);
      const to = blocks.findIndex(block => block.id === selection?.end.paragraphId);
      const paragraphs = from >= 0 && to > from
        ? blocks.slice(from, to + (selection?.end.offset ? 1 : 0)).filter(block => block.type === 'paragraph')
        : [wordTarget.paragraph];
      const firstLine = (amount: number) => amount < 0 ? { hangingIndent: -amount } : { firstLineIndent: amount };
      const targets = paragraphs.map(paragraph => {
        const id = text(paragraph.id);
        const format = obj(paragraph.paragraphFormat);
        const rtl = format.bidi === true;
        const direction = rtl === (kind === 'right') ? 'ltr' as const : 'rtl' as const;
        const size = number(list(paragraph.runs)[0]?.fontSize) || 11;
        const fragments = bodyParagraphs.get(id);
        const node = fragments?.find(fragment => paper.contains(fragment) && !fragment.closest('[data-word-repeated-header]'))
          ?? fragments?.find(fragment => !fragment.hasAttribute('data-word-fragment-start') && !fragment.closest('[data-word-repeated-header]'));
        const sheet = node?.closest<HTMLElement>('.office-page') ?? paper;
        const { start: left, end: right, first, startKey, endKey } = wordDisplayedInsets(format, size, sheet);
        const style = getComputedStyle(sheet);
        const column = node?.closest<HTMLElement>('.word-column');
        const measure = (column?.clientWidth ?? (
          sheet.offsetWidth - (parseFloat(style.paddingLeft) || 0) - (parseFloat(style.paddingRight) || 0))) * .75;
        const limit = Math.max(0, measure - right - 24);
        const values = kind === 'first'
          ? { value: first, base: left, min: -left, max: Math.max(0, limit - left), format: firstLine }
          : kind === 'right'
            ? { value: right, base: 0, min: 0, max: Math.max(0, measure - Math.max(left, left + first) - 24),
              format: (value: number) => ({ [endKey]: value }) }
            : { value: left, base: 0, min: 0, max: limit,
              format: (value: number) => ({ [startKey]: value, ...(kind === 'hanging' ? firstLine(first + left - value) : {}) }) };
        return { ...values, direction, id, node };
      });
      const anchor = targets.find(target => target.id === id) ?? targets[0];
      if (!anchor) return undefined;
      const minimum = anchor.value + Math.max(...targets.map(target => Math.min(0, target.min - target.value)));
      const maximum = anchor.value + Math.min(...targets.map(target => Math.max(0, target.max - target.value)));
      return {
        direction: anchor.direction, base: anchor.base, value: anchor.value, minimum, maximum,
        ...optionalField('scope', targets.length > 1 ? local([targets.length + ' 个段落', targets.length + ' paragraphs']) : undefined),
        mixed: targets.some(target => target.value !== anchor.value || target.base !== anchor.base || target.direction !== anchor.direction),
        commit: value => {
          const commands = targets.map<WordCommand<'word.setParagraphFormat'>>(target => ({ kind: 'word.setParagraphFormat', paragraphId: target.id,
            paragraphFormat: target.format(target.value + value - anchor.value) }));
          app.act(() => context.write({ command: commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands } },
            selection && { before: selection, after: selection }));
        },
        ...(kind === 'first' ? {preview:value => {
          const restore = targets.flatMap(target => {
            if (!target.node) return [];
            const { style } = target.node;
            const original = style.textIndent;
            style.textIndent = (target.value + value - anchor.value) + 'pt';
            return [() => { style.textIndent = original }];
          });
          return () => { for (const reset of restore) reset() };
        }} : {}),
      };
    }, { horizontal: local(['水平标尺', 'Horizontal ruler']), vertical: local(['垂直标尺', 'Vertical ruler']),
      indents: {
        first: local(['首行缩进', 'First line indent']), hanging: local(['悬挂缩进', 'Hanging indent']),
        left: local(['整体左缩进', 'Left indent']), right: local(['右缩进', 'Right indent']),
      },
      tabType: local(['制表位类型', 'Tab stop type']), tabStop: local(['制表位', 'Tab stop']),
      tabDelete: local(['松开删除制表位', 'Release to delete the tab stop']),
      marginLimit: local(['已达限值', 'Limit reached']),
      tabNames: [local(['左对齐', 'Left']), local(['居中', 'Center']), local(['右对齐', 'Right']),
        local(['小数点', 'Decimal']), local(['竖线', 'Bar'])],
    }, signal, () => {
      const paragraph = wordTarget.paragraph;
      const id = text(paragraph?.id);
      if (!id || !wordEditable() || wordTarget.table || wordPageStoryParagraphs.has(id) || wordNoteParagraphs.has(id) || wordTextBoxParagraphs.has(id)
        || wordControlParagraphs.has(id)) return;
      const format = obj(paragraph?.paragraphFormat);
      const authored = obj(paragraph?.directParagraphFormat).tabStops ?? [];
      const visible = format.tabStops ?? [];
      if (!isWordTabStops(authored) || !isWordTabStops(visible)) return;
      const stops = visible.filter(stop => stop.alignment !== 'clear');
      return { stops, direction: format.bidi === true ? 'rtl' : 'ltr',
        commit: (from, to) => {
          const next = authored.filter(stop => stop.position !== from?.position && stop.position !== to?.position);
          if (from && from.position !== to?.position) next.push({ position: from.position, alignment: 'clear' });
          if (to) next.push(to);
          command({ command: { kind: 'word.setParagraphFormat', paragraphId: id, paragraphFormat: { tabStops: next } } });
        } };
    }, side => {
      const paper = rulerPage();
      const focus = wordSurface.focusElement();
      const id = focus && paper?.contains(focus) ? wordSurface.sectionAt(focus) : paper?.dataset.section;
      const section = paper && list(word.sections).find(item => item.id === id);
      if (!paper || !section || !id || !structural()) return;
      const layout = obj(section.pageLayout);
      const flags = obj(obj(word.settings).flags);
      if (side === 'header' || side === 'footer') {
        if (ops.story?.target.story !== side || ops.story.target.sectionId !== section.id) return;
        const edge = side === 'header' ? 'top' : 'bottom';
        const opposite = side === 'header' ? 'bottom' : 'top';
        const key = side === 'header' ? 'headerDistance' : 'footerDistance';
        const region = paper.querySelector<HTMLElement>('[data-word-story="' + side + '"][data-word-story-active]');
        if (!region) return;
        const points = typeof layout[key] === 'number' ? layout[key] : 36;
        const padding = '--page-' + edge;
        const margin = paper.style.getPropertyValue(padding);
        const computed = getComputedStyle(paper);
        const original = region.style[edge];
        const physical = parseFloat(original) || 0;
        const authored = obj(layout.margins)[edge];
        const minMargin = 4 / 3 * (Math.abs(typeof authored === 'number' ? authored : 36)
          + (edge === 'top' && flags.gutterAtTop === true ? number(layout.gutter) : 0));
        const regionHeight = region.offsetHeight;
        const otherMargin = parseFloat(computed.getPropertyValue('--page-' + opposite)) || 0;
        const maximum = Math.max(points, (paper.offsetHeight - otherMargin - regionHeight) * .75 - 24);
        return { points, maximum, physical,
          preview: value => {
            const distance = value === undefined ? physical : physical + (value - points) * 4 / 3;
            region.style[edge] = value === undefined ? original : distance + 'px';
            if (region.hasAttribute('data-empty') || typeof authored === 'number' && authored < 0) return;
            paper.style.setProperty(padding, value === undefined ? margin : Math.max(minMargin, distance + regionHeight) + 'px');
          },
          commit: value => command({ command: { kind: 'word.setSectionLayout', sectionId: id, [key]: value } }),
        };
      }
      if (ops.story) return;
      const vertical = side === 'top' || side === 'bottom';
      const mirrored = !vertical && flags.mirrorMargins === true && Number(paper.dataset.documentPage) % 2 === 0;
      const key = mirrored ? (side === 'left' ? 'right' : 'left') : side;
      const margins = obj(layout.margins);
      const points = Math.max(0, typeof margins[key] === 'number' ? margins[key] : 36);
      const styles = getComputedStyle(paper);
      const opposite = { top: 'bottom', right: 'left', bottom: 'top', left: 'right' }[side];
      const padding = (edge: string) => .75 * (parseFloat(styles.getPropertyValue('--page-' + edge)) || 0);
      const size = .75 * (vertical ? paper.offsetHeight : paper.offsetWidth);
      const maximum = Math.max(points, points + size - padding(side) - padding(opposite) - 24);
      return { points, maximum, commit: value => command({ command: {
        kind: 'word.setSectionLayout', sectionId: id, margins: { [key]: value },
      } }) };
    }, {
      top: local(['上页边距', 'Top page margin']), right: local(['右页边距', 'Right page margin']),
      bottom: local(['下页边距', 'Bottom page margin']), left: local(['左页边距', 'Left page margin']),
      header: local(['页眉距页面顶部', 'Header distance from top']), footer: local(['页脚距页面底部', 'Footer distance from bottom']),
    }, tableResize && {
      resize: tableResize,
      current: tableAtRuler,
      columnLabel: local(['表格列边界', 'Table column boundary']),
      rowLabel: local(['表格行边界', 'Table row boundary']),
    }, {
      current: () => {
        if (wordTarget.table || ops.story) return;
        const page = rulerPage();
        const bands = page && [...page.querySelectorAll<HTMLElement>('.word-section-flow:not([data-columns="1"])')];
        const selection = window.getSelection()?.focusNode;
        const band = (selection instanceof Element ? selection : selection?.parentElement)?.closest<HTMLElement>('.word-section-flow');
        return band && bands?.includes(band) ? band : bands?.find(item => item.dataset.wordSection === ops.section) ?? bands?.[0];
      },
      editable: band => structural() && !ops.story && Number(band.dataset.columns) > 1,
      label: index => local(['分栏宽度 ' + index, 'Column width ' + index]),
      commit: (band, items) => {
        const id = band.dataset.wordSection;
        const section = list(word.sections).find(item => item.id === id);
        if (!section || !id) return;
        const columns = obj(obj(section.pageLayout).columns);
        command({ command: { kind: 'word.setSectionLayout', sectionId: id,
          columns: { count: items.length, spacing: number(columns.spacing), separator: columns.separator === true, items },
        } });
      },
    }, (kind, anchor) => {
      syncRibbon();
      officeRibbon.openFormAt('home', kind === 'tabs' ? 'Tab stops' : 'Indents and spacing', anchor);
    });
  }

  return { clearBorder, refreshMarks, mountRulers, get refreshRulers() { return refreshRulers } };
}
