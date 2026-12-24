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
import { optionalField, itemAt, numeric as number, object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import type { SelectedWordRange, WordClipboardStyle } from '@mokrew/docx-shared/clipboard-paste';
import { readOfficeClipboard, type OfficeClipboardData, type OfficePasteMode } from '@mokrew/document/ui/office-clipboard';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { wordFragmentStart, wordFragmentEnd, wordTextPoint } from './word/render/word-paragraph-flow.js';
import { wordPasteCommands } from './word-clipboard.js';
import { wordPreferences, wordPasteChoices } from './word-preferences.js';

export function defaultWordPaste(app: Workbench): OfficePasteMode {
  return wordPreferences(app).paste();
}

export function showWordPasteResult(app: Workbench, documentRoot: HTMLElement, choice: OfficePasteMode,
  caret: { paragraphId: string; offset: number }, valid: () => boolean, visible: (rect: DOMRect) => DOMRect | undefined,
  replace: (mode: OfficePasteMode) => Promise<void>, closed: () => void) {
  const toolbar = element('div', 'word-paste-result');
  toolbar.append(button(officeLabel(app, ['粘贴选项', 'Paste options']), event => {
    if (!(event.currentTarget instanceof HTMLElement)) return;
    const at = event.currentTarget.getBoundingClientRect();
    app.popups.menu(at, wordPasteChoices.map(([mode, title]) => ({
      label: officeLabel(app, title), checked: choice === mode, disabled: choice === mode,
      run: () => app.act(() => replace(mode)),
    })));
  }, 'clipboard-paste'));
  toolbar.addEventListener('pointerdown', event => event.preventDefault());
  const anchor = () => {
    if (!valid()) return;
    const id = CSS.escape(caret.paragraphId);
    for (const node of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph=' + id + ']')) {
      if (caret.offset < wordFragmentStart(node) || caret.offset > wordFragmentEnd(node)) continue;
      const at = wordTextPoint(node, caret.offset);
      const range = node.ownerDocument.createRange();
      range.setStart(at.node, at.offset);
      range.collapse(true);
      const bounds = range.getClientRects()[0];
      const rect = bounds && visible(bounds);
      if (rect) return rect;
    }
    return undefined;
  };
  if (anchor()) return app.popups.toolbar(anchor, toolbar, closed);
  return undefined;
}

interface PasteMenu {
  app: Workbench;
  anchor: HTMLElement;
  rect: DOMRect;
  target: SelectedWordRange;
  captured: boolean;
  showModes: boolean;
  allowImages: boolean;
  allowRichText: boolean;
  styles(): WordClipboardStyle[];
  valid(): boolean;
  restore(): void;
  apply(mode: OfficePasteMode, value: OfficeClipboardData): Promise<void>;
}

export async function openWordPasteMenu(options: PasteMenu) {
  const { app, anchor, rect, captured, valid } = options;
  const local = (caption: Caption) => officeLabel(app, caption);
  let chosen = false;
  const restore = () => queueMicrotask(() => {
    if (valid() && !chosen) options.restore();
  });
  const data = await readOfficeClipboard('source').catch((error: unknown) => { restore(); throw error });
  if (!valid()) return;
  const rich = !!data.html && options.allowRichText;
  const formatted = { plain: data.plain, ...optionalField('html', data.html) };
  const plain = { plain: data.plain };
  const images = !options.allowImages ? [] : (data.images ?? []).filter(blob => blob.size && blob.size <= 10_000_000);
  const apply = (mode: OfficePasteMode, value: OfficeClipboardData) => {
    if (!valid()) return;
    chosen = true;
    app.act(() => options.apply(mode, value));
  };
  const formats: MenuAction[] = [];
  const add = (title: Caption, mode: OfficePasteMode, value: OfficeClipboardData) =>
    formats.push({ label: local(title), run: () => apply(mode, value) });
  if (rich) {
    add(['带格式文本（HTML）', 'Formatted text (HTML)'], 'source', formatted);
    add(['匹配目标格式', 'Match destination formatting'], 'destination', formatted);
  }
  if (data.plain) add(['无格式文本', 'Unformatted text'], 'plain', plain);
  for (const image of images) add(['图片 · ' + image.type, 'Picture · ' + image.type], 'source', { plain: '', images: [image] });
  const empty = local(['剪贴板中没有此处可用的内容。', 'No compatible clipboard data is available.']);
  const special = () => {
    if (formats.length) app.popups.menu(rect, formats, { onClose: restore });
    else { restore(); app.alert(empty) }
  };
  if (!options.showModes) return special();

  // Read and parse just once. A hover never attaches clipboard markup to
  // the live document or dispatches an edit, and a click uses this snapshot.
  const edits = rich ? await wordPasteCommands(formatted, 'source', options.target, options.styles()) : [];
  if (!valid() || !anchor.isConnected || (!captured && anchor.ownerDocument.activeElement !== anchor)) return;
  const runs = list(edits.find(edit => edit.kind === 'word.editTextSelection')?.runs);
  const preview = element('div', 'word-paste-preview');
  const title = element('div', 'menu-label');
  const sample = element('div');
  sample.dataset.pasteSample = '';
  sample.hidden = !formats.length;
  preview.setAttribute('role', 'status');
  preview.append(title, sample);
  const reset = () => {
    delete preview.dataset.mode;
    title.textContent = formats.length ? local(['粘贴预览', 'Paste preview']) : empty;
    sample.replaceChildren();
  };
  reset();
  let blobUrl: string | undefined;
  const items: MenuAction[] = [], hints: string[] = [];
  const option = (caption: Caption, glyph: string, description: Caption, mode: OfficePasteMode, value?: OfficeClipboardData) => {
    const label = local(caption);
    const hint = value ? local(description) : local(['当前内容不支持此格式。', 'This format is unavailable.']);
    hints.push(hint);
    items.push({
      label, icon: value && !value.images && mode === defaultWordPaste(app) ? 'check' : glyph,
      disabled: !value, disabledReason: hint, run: () => { if (value) apply(mode, value) },
      preview: active => {
        reset();
        if (!active || !value) return;
        preview.dataset.mode = label;
        title.textContent = hint;
        const image = value.images?.[0];
        if (image) {
          const thumbnail = element('img');
          thumbnail.alt = label;
          thumbnail.src = blobUrl ??= URL.createObjectURL(image);
          sample.append(thumbnail);
        } else if (mode === 'plain' || !runs.length) {
          sample.append(element('span', '', data.plain.slice(0, 180)));
        } else {
          let remaining = 180;
          for (const run of runs) {
            const span = element('span', '', text(run.text).slice(0, remaining));
            const format = obj(run.format);
            if (format.bold) span.style.fontWeight = 'bold';
            if (format.italic) span.style.fontStyle = 'italic';
            if (format.underlineStyle) span.style.textDecoration = 'underline';
            if (mode === 'source') {
              if (/^[0-9a-f]{6}$/iu.test(text(format.color))) span.style.color = '#' + text(format.color);
              if (format.fontFamily) span.style.fontFamily = text(format.fontFamily);
              if (format.fontSize) span.style.fontSize = Math.min(22, number(format.fontSize)) + 'pt';
            }
            sample.append(span);
            remaining -= span.textContent?.length ?? 0;
            if (!remaining) break;
          }
        }
      },
    });
  };
  const picture = images.length ? { plain: '', images } : undefined;
  if (picture && !rich && !data.plain) {
    option(['保留源格式', 'Keep source formatting'], 'image', ['按图片粘贴', 'Paste as picture'], 'source', picture);
  } else {
    option(['保留源格式', 'Keep source formatting'], 'clipboard-paste', ['保留原文字格式', 'Keep original text formatting'], 'source', rich ? formatted : undefined);
    if (picture) option(['图片', 'Picture'], 'image', ['按图片粘贴', 'Paste as picture'], 'source', picture);
  }
  option(['匹配目标格式', 'Match destination formatting'], 'paintbrush', ['采用目标字体，保留强调', 'Use destination font and keep emphasis'], 'destination', rich ? formatted : data.plain ? plain : undefined);
  option(['仅保留文本', 'Keep text only'], 'type', ['仅粘贴文字和换行', 'Paste text and line breaks only'], 'plain', data.plain ? plain : undefined);
  hints.push(formats.length ? local(['列出可用的粘贴格式', 'List available paste formats']) : empty);
  items.push({
    label: local(['选择性粘贴', 'Paste special']), icon: 'clipboard-list', separated: true,
    disabled: !formats.length, disabledReason: empty, run: special
  });
  if (!captured) {
    hints.push(local(['设置粘贴主按钮的默认方式', 'Set the default for the Paste button']));
    items.push({
      label: local(['设置默认粘贴…', 'Set default paste…']), icon: 'settings', run: () => {
        if (!valid()) return;
        app.popups.menu(rect, wordPasteChoices.map(([mode, title]) => ({
          label: local(title), checked: mode === defaultWordPaste(app), run: () => {
            if (valid()) wordPreferences(app).setPaste(mode);
          },
        })), { onClose: restore });
      }
    });
  }
  // Opening a menu replaces the selection toolbar, including its trigger.
  app.popups.menu(captured ? rect : anchor, items, {
    toolbar: preview, onClose: () => {
      if (blobUrl) URL.revokeObjectURL(blobUrl);
      if (captured) restore();
    }
  });
  anchor.setAttribute('aria-haspopup', 'menu');
  preview.parentElement?.querySelectorAll<HTMLElement>('[role=menuitem]').forEach((item, index) => {
    item.title = itemAt(hints, index);
    item.setAttribute('aria-description', itemAt(hints, index));
  });
}
