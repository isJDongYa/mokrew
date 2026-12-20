import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeGroupTrigger } from '@mokrew/document/ui/office-ribbon';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { readSlideClipboardText, slidePasteModes, writeSlideClipboardText, type SlidePasteMode } from './slide-clipboard-text.js';
import { openSlidePasteOptions, readSlideClipboard, type SlideClipboardData } from './slide-clipboard.js';
import type { SlideTextRange } from './slide-text-drafts.js';
import { slideTargets } from './slide-canvas-controls.js';
import { slideCharacterEdits, copySlideTextRange, replaceSlideText, slideAuthoredParagraphs, slideEditableParagraphs, slideTextNeedsNativeEdit, type SlideInlineEditor, type SlideTextEntry } from './slide-inline-text.js';
import { selectedSlideTable, slideTableRange, slideTableRangeCopy } from './slide-table-selection.js';

type ClipboardHost = {
  app: Workbench;
  ribbon: HTMLElement;
  readonly editable: boolean;
  readonly pendingMutation: Promise<void>;
  shortcutPrefix: string;
  readonly slide: number;
  readonly shapes: readonly string[];
  readonly cell?: string;
  readonly cellEnd?: string;
  currentSlide(): Fields;
  currentSlideSurface(): HTMLElement | null;
  currentSlideInlineEditor(): SlideInlineEditor | undefined;
  activeSlideCell(): HTMLElement | undefined;
  cellEditors: WeakMap<HTMLElement, (range?: SlideTextEntry) => void>;
  inlineEditors: WeakMap<HTMLElement, SlideInlineEditor>;
  inheritedFormat(node: HTMLElement): Fields | undefined;
  capture(anchor?: HTMLElement): {valid(): boolean; check(): void} | undefined;
  edit(command: Fields): Promise<void>;
  pages: {
    thumbnail(): string | undefined;
    readonly selection: ReadonlySet<string>;
    roster(): {pages: Fields[]; signature: string};
    copy(ids: readonly string[], active: string): Promise<boolean>;
    cut(ids: readonly string[], active: string, signature: string): Promise<void>;
    paste(position: number, signature: string, data?: SlideClipboardData, mode?: 'source' | 'destination'): Promise<void>;
  };
  objects: {
    copy(): Promise<boolean>;
    cut(): Promise<void>;
    paste(source?: SlideClipboardData, mode?: SlidePasteMode): Promise<void>;
  };
};

export function createSlideClipboardSelection(host: ClipboardHost) {
  const {app, ribbon, currentSlide, currentSlideSurface, currentSlideInlineEditor, activeSlideCell} = host;
  const local = (label: Caption) => officeLabel(app, label);

  function clipboardSlideIds(thumbnail: string, pages: Fields[]): string[] {
    const selected = host.pages.selection;
    return selected.has(thumbnail) ? pages.map(page => text(page.id)).filter(id => selected.has(id)) : [thumbnail];
  }
  function selectedRange() {
    return slideTableRange(selectedSlideTable(currentSlide(), host.shapes), host.cell, host.cellEnd);
  }

  function selectedSlideClipboardCell(): Fields | undefined {
    if (!host.cell) return;
    return list(selectedSlideTable(currentSlide(), host.shapes)?.rows).flatMap(row => list(row.cells)).find(cell => cell.id === host.cell);
  }

  async function clearSlideTableCells(): Promise<void> {
    const table = selectedSlideTable(currentSlide(), host.shapes);
    if (!table || !host.cell || obj(table.locks).noTextEdit) return;
    const active = selectedSlideClipboardCell();
    const range = slideTableRange(table, host.cell, host.cellEnd);
    const cells = range?.cells ?? (active ? [active] : []);
    const commands = cells.flatMap(cell => {
      const value = text(cell.text);
      const paragraphs = slideEditableParagraphs(list(obj(cell.textBody).paragraphs), value);
      if (!value || slideTextNeedsNativeEdit(paragraphs)) return [];
      const empty = replaceSlideText(paragraphs, { start: 0, end: value.length }, '', false);
      return [{ kind: 'presentation.setTableCellText', slideId: currentSlide().id,
        shapeId: table.id, cellId: cell.id, paragraphs: slideAuthoredParagraphs(empty) }];
    });
    if (commands.length) await host.edit(commands.length === 1 ? commands[0]! : { kind: 'document.batch', commands });
  }

  function openClipboardCell(): SlideInlineEditor | undefined {
    const cell = selectedSlideClipboardCell();
    const node = activeSlideCell();
    if (!cell || !node) return;
    host.cellEditors.get(node)?.({ start: 0, end: text(cell.text).length });
    return host.inlineEditors.get(node);
  }

  function slideClipboardEditorCurrent(editor: SlideInlineEditor, draft: Fields[], range: { start: number; end: number }): boolean {
    if (!host.editable || currentSlideInlineEditor() !== editor || editor.paragraphs() !== draft) return false;
    const selected = editor.selection();
    return selected.start === range.start && selected.end === range.end;
  }

  async function copySlideSelection(): Promise<void> {
    const thumbnail = host.pages.thumbnail();
    if (thumbnail) {
      await host.pages.copy(clipboardSlideIds(thumbnail, host.pages.roster().pages), thumbnail);
      return;
    }
    const editor = currentSlideInlineEditor();
    const cell = selectedSlideClipboardCell();
    const range = selectedRange();
    if (editor) {
      const source = editor.copy();
      if (source.plain) await writeSlideClipboardText(source);
    } else if (range) await writeSlideClipboardText({ plain: slideTableRangeCopy(range) });
    else if (cell) {
      const value = text(cell.text);
      const paragraphs = slideEditableParagraphs(list(obj(cell.textBody).paragraphs ?? cell.paragraphs), value);
      const node = activeSlideCell();
      const inherited = node ? host.inheritedFormat(node) : undefined;
      await writeSlideClipboardText(copySlideTextRange(paragraphs, { start: 0, end: value.length }, window.document, inherited));
    } else await host.objects.copy();
  }

  async function cutSlideSelection(): Promise<void> {
    const thumbnail = host.pages.thumbnail();
    if (thumbnail) {
      const { pages, signature } = host.pages.roster();
      await host.pages.cut(clipboardSlideIds(thumbnail, pages), thumbnail, signature);
      return;
    }
    const inline = currentSlideInlineEditor();
    const cells = inline ? undefined : selectedRange();
    if (cells) {
      const target = host.capture();
      await writeSlideClipboardText({ plain: slideTableRangeCopy(cells) });
      if (target?.valid()) await clearSlideTableCells();
      return;
    }
    const editor = inline ?? openClipboardCell();
    if (!editor) {
      if (!host.cell) await host.objects.cut();
      return;
    }
    const range = editor.selection();
    const draft = editor.paragraphs();
    const source = editor.copy(range);
    if (!source.plain) return;
    await writeSlideClipboardText(source);
    if (slideClipboardEditorCurrent(editor, draft, range)) editor.replace('', range);
  }

  async function pasteSlideText(editor: SlideInlineEditor, range = editor.selection(), mode: SlidePasteMode = 'source'): Promise<void> {
    const draft = editor.paragraphs();
    const source = await readSlideClipboardText();
    if (slideClipboardEditorCurrent(editor, draft, range) && (source.plain || source.html)) editor.paste(source, mode, range);
  }

  async function slidePasteOptions(anchor: HTMLElement): Promise<void> {
    const target = host.capture(anchor);
    if (!target) return;
    const page = host.pages.thumbnail();
    const editor = currentSlideInlineEditor();
    const range = editor?.selection(), draft = editor?.paragraphs();
    const { pages, signature } = host.pages.roster();
    const position = page ? pages.findIndex(item => item.id === page) + 1 : host.slide + 1;
    const source = await readSlideClipboard(app, true);
    if (!anchor.isConnected || !target.valid()) return;
    openSlidePasteOptions(app, anchor, source, page ? 'slides' : editor || host.cell ? 'text' : 'canvas', async choice => {
      target.check();
      if (choice === 'image') {
        if (source.image) await host.objects.paste({ plain: '', image: source.image });
        return;
      }
      if (choice === 'objects') { await host.objects.paste(source); return }
      if (editor && draft && range) {
        if (slideClipboardEditorCurrent(editor, draft, range)) {
          editor.root.focus({ preventScroll: true });
          editor.paste(source, choice, range);
        }
      } else if (host.cell) {
        const cell = openClipboardCell();
        if (cell) cell.paste(source, choice, cell.selection());
      } else if (source.native?.kind === 'slides' && choice !== 'plain') {
        if (position > 0) await host.pages.paste(position, signature, source, choice);
      } else await host.objects.paste(source, choice);
    });
  }

  async function pasteSlideSelection(mode: SlidePasteMode = 'source'): Promise<void> {
    const thumbnail = host.pages.thumbnail();
    if (thumbnail) {
      const { pages, signature } = host.pages.roster();
      const position = pages.findIndex(page => page.id === thumbnail);
      if (position >= 0) await host.pages.paste(position + 1, signature);
      return;
    }
    const editor = currentSlideInlineEditor() ?? openClipboardCell();
    if (editor) await pasteSlideText(editor, undefined, mode);
    else if (!host.cell) await host.objects.paste();
  }

  function showSlidePasteChoices(root: HTMLElement, mode: SlidePasteMode, change: (mode: SlidePasteMode) => void): () => void {
    const panel = element('div', 'office-slide-quick-tools');
    const select = element('select', 'office-select');
    select.setAttribute('aria-label', local(['粘贴选项', 'Paste options']));
    for (const [value, label] of slidePasteModes) select.add(new Option(local(label), value));
    select.value = mode;
    select.addEventListener('change', () => { change(select.value as SlidePasteMode) });
    panel.append(select);
    let last: DOMRect | undefined;
    return app.popups.toolbar(() => {
      if (!root.isConnected || !currentSlideSurface()?.contains(root)) return;
      const selected = root.ownerDocument.getSelection();
      if (selected?.rangeCount && root.contains(selected.focusNode)) {
        const range = selected.getRangeAt(0).cloneRange();
        range.collapse(false);
        const box = range.getBoundingClientRect();
        if (box.height || box.width) last = box;
      }
      return last ?? root.getBoundingClientRect();
    }, panel, undefined, root, { consumeOwnerEscape: true });
  }

  function retainSlideInlineFocus(target: EventTarget | null, root: HTMLElement): boolean {
    if (!(target instanceof Element)) return false;
    const trigger = officeGroupTrigger(target);
    if (trigger && ribbon.contains(trigger) && target.closest('[data-slide-character-control]')) return true;
    return app.popups.returnsFocusTo(target, root)
      || app.popups.returnsFocusTo(target, ribbon) && (!ribbon.contains(target) || Boolean(target.closest(
        '[data-slide-character-control], [data-slide-clipboard-control], [data-slide-format-form], [role=tab], .office-group-trigger, .office-group-overflow')));
  }

  function textActions(node: HTMLElement, range: SlideTextRange, editor?: HTMLTextAreaElement | SlideInlineEditor): MenuAction[] {
    const selected = () => {
      const shape = slideTargets(list(currentSlide().elements)).find(({ shape }) => shape.id === range.shapeId)?.shape;
      return range.cellId ? list(shape?.rows).flatMap(row => list(row.cells)).find(cell => cell.id === range.cellId) : shape;
    };
    const inline = !(editor instanceof HTMLTextAreaElement) ? editor : undefined;
    const textarea = editor instanceof HTMLTextAreaElement ? editor : undefined;
    const value = inline?.value() ?? textarea?.value ?? text(selected()?.text);
    const replace = async (insert: string) => {
      if (currentSlide().id !== range.slideId || range.cellId !== host.cell) return;
      if (inline?.root.hasAttribute('data-slide-inline-editor')) {
        inline.root.focus({ preventScroll: true });
        inline.replace(insert, range);
        return;
      }
      await host.pendingMutation;
      if (!host.editable || currentSlide().id !== range.slideId || host.cell !== range.cellId) return;
      const shape = selected();
      if (!shape || text(shape.text) !== value) return;
      const paragraphs = list(obj(shape.textBody).paragraphs ?? shape.paragraphs);
      const source = slideEditableParagraphs(paragraphs, value);
      const protectedRuns = slideTextNeedsNativeEdit(paragraphs);
      if (range.cellId && protectedRuns) return;
      const updated = replaceSlideText(source, range, insert, protectedRuns);
      if (updated === source) return;
      const change = protectedRuns ? { kind: 'presentation.setShapeTextCharacters', replacements: slideCharacterEdits(source, updated) }
        : { kind: range.cellId ? 'presentation.setTableCellText' : 'presentation.setShapeText',
          ...(range.cellId ? { cellId: range.cellId } : {}), paragraphs: slideAuthoredParagraphs(updated) };
      await host.edit({ ...change, slideId: range.slideId, shapeId: range.shapeId });
    };
    const hasText = range.end > range.start;
    const copied = () => inline?.copy(range) ?? { plain: value.slice(range.start, range.end) };
    const disabledReason = local(['选中文字后可用', 'Available after selecting text']);
    const clipboard: MenuAction[] = [
      { label: local(['复制', 'Copy']), icon: 'copy', disabled: !hasText, disabledReason, shortcut: host.shortcutPrefix + 'C',
        run: () => app.act(() => writeSlideClipboardText(copied())) },
    ];
    if (inline || textarea && !textarea.readOnly && node.contains(textarea)) {
      clipboard.unshift({ label: local(['剪切', 'Cut']), icon: 'scissors', disabled: !hasText, disabledReason,
        shortcut: host.shortcutPrefix + 'X', run: () => app.act(async () => {
        await writeSlideClipboardText(copied());
        await replace('');
      }) });
      clipboard.push({ label: local(['粘贴', 'Paste']), icon: 'clipboard-paste', shortcut: host.shortcutPrefix + 'V', run: () => app.act(async () => {
        if (inline) { await pasteSlideText(inline, range); return }
        const paste = await navigator.clipboard.readText();
        if (paste) await replace(paste.replace(/\r\n?/gu, '\n'));
      }) });
    }
    return clipboard;
  }

  return {
    copy: copySlideSelection,
    cut: cutSlideSelection,
    paste: pasteSlideSelection,
    pasteOptions: slidePasteOptions,
    textActions,
    clearCells: clearSlideTableCells,
    showChoices: showSlidePasteChoices,
    retainFocus: retainSlideInlineFocus,
  };
}
