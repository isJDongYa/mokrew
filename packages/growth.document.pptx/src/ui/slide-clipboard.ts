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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { slidePasteModes, type SlideClipboardText, type SlidePasteMode } from './slide-clipboard-text.js';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type NativeSlideData =
  | { kind: 'objects'; token: string; loss?: { detachedEndpoints: number; omittedTriggers: number } }
  | { kind: 'slides'; origin: string; token: string; slideIds: string[]; active: string };

export type SlideClipboardData = SlideClipboardText & { native?: NativeSlideData; image?: Blob };
export type SlidePasteChoice = SlidePasteMode | 'image' | 'objects';
type LocalSelection = { token: string; data: NativeSlideData; preview?: Promise<Blob | undefined> };

const marker = 'web application/x-mokrew-presentation-selection';
const imageTypes = new Set(['image/png', 'image/jpeg', 'image/gif']);
const selections = new WeakMap<Workbench, LocalSelection>();
const writing = new WeakMap<Workbench, Promise<boolean>>();

export async function writeSlideNativeClipboard(app: Workbench, plain: string,
  capture: () => Promise<NativeSlideData | undefined>, preview?: () => Promise<Blob | undefined>): Promise<boolean> {
  const snapshot = capture();
  // Handle delivery failures even if a previous copy is still being published.
  void snapshot.catch(() => {});
  const pending = (writing.get(app)?.catch(() => {}) ?? Promise.resolve()).then(async () => {
    const data = await snapshot;
    if (!data || typeof ClipboardItem === 'undefined' || !navigator.clipboard.write) {
      await navigator.clipboard.writeText(plain);
      selections.delete(app);
      return false;
    }
    const token = crypto.randomUUID();
    await navigator.clipboard.write([new ClipboardItem({
      'text/plain': new Blob([plain], { type: 'text/plain' }),
      [marker]: new Blob([token], { type: 'application/x-mokrew-presentation-selection' }),
    })]);
    selections.set(app, { token, data, ...optionalField('preview', preview?.().catch(() => undefined)) });
    return true;
  });
  writing.set(app, pending);
  try { return await pending }
  finally { if (writing.get(app) === pending) writing.delete(app) }
}

export async function readSlideClipboard(app: Workbench, includePicture = false): Promise<SlideClipboardData> {
  await writing.get(app)?.catch(() => {});
  const current = selections.get(app);
  let items: ClipboardItems;
  try { items = await navigator.clipboard.read() }
  catch { return { plain: await navigator.clipboard.readText() } }
  const result: SlideClipboardData = { plain: '' };
  for (const item of items) {
    if (current && item.types.includes(marker) && await (await item.getType(marker)).text() === current.token) {
      result.native = current.data;
      if (includePicture) {
        const image = await current.preview;
        if (image !== undefined) result.image = image;
        else delete result.image;
      }
    }
    if (!result.plain && item.types.includes('text/plain')) result.plain = await (await item.getType('text/plain')).text();
    if (!result.html && item.types.includes('text/html')) result.html = await (await item.getType('text/html')).text();
    const image = item.types.find(type => imageTypes.has(type));
    if (image && !result.image) result.image = await item.getType(image);
  }
  return result;
}
/** Use a single clipboard snapshot for the menu and the special-paste dialog. */
export function openSlidePasteOptions(app: Workbench, anchor: HTMLElement, source: SlideClipboardData,
  focus: 'slides' | 'text' | 'canvas', apply: (choice: SlidePasteChoice) => Promise<void>): void {
  const local = (label: Caption) => officeLabel(app, label);
  const formats: { value: SlidePasteChoice; label: string; enabled: boolean }[] = [];
  const add = (value: SlidePasteChoice, caption: Caption, enabled: boolean) =>
    formats.push({ value, label: local(caption), enabled });
  const nativePages = source.native?.kind === 'slides';
  if (focus === 'slides' || nativePages && focus === 'canvas') {
    add('source', ['保留源格式', 'Keep source formatting'], nativePages);
    add('destination', ['使用目标主题', 'Use destination theme'], nativePages);
  } else if (focus === 'canvas' && source.native?.kind === 'objects') {
    add('objects', ['粘贴对象', 'Paste objects'], true);
  } else {
    for (const [mode, caption] of slidePasteModes) add(mode, caption, Boolean(source.html || source.plain));
  }
  if (focus !== 'text') add('image', ['粘贴为图片', 'Paste as picture'], Boolean(source.image));
  const enabled = formats.filter(item => item.enabled);
  const actions: MenuAction[] = formats.map(({ label, value, enabled }) => ({
    label, disabled: !enabled, run: () => app.act(() => apply(value)),
  }));
  const title = local(['选择性粘贴', 'Paste special']);
  actions.push({ label: title, separated: true, disabled: !enabled.length, run: () => {
    app.form(anchor, [{ id: 'format', label: local(['粘贴格式', 'Paste format']), value: itemAt(enabled, 0).value,
      options: enabled.map(({ value, label }) => ({ value, label })) }], async values => {
      const selection = enabled.find(format => format.value === values.format);
      if (selection) await apply(selection.value);
    }, local(['粘贴', 'Paste']), undefined, { label: title,
      restoreFocus: () => { if (anchor.isConnected && document.activeElement === document.body) anchor.focus({ preventScroll: true }) } });
  } });
  app.popups.menu(anchor, actions);
}
