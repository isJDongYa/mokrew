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
import type { DesktopBridge, DesktopTab, WordWindow } from '@mokrew/contracts/desktop-bridge';
import type { SheetWindowInfo, SheetWindowMessage } from '@mokrew/contracts/workbook-window';
import { finite, flag, list, optionalText, record, text } from '../values.js';

type Bridge = DesktopBridge<DesktopTab>;
type Reply<K extends keyof Bridge> = NonNullable<Bridge[K]> extends (...args: infer _Args) => Promise<infer T> ? T : never;

export const strings = list(text);
export const isWordWindow = (v: unknown): v is WordWindow =>
  record(v) && finite(v.id) && text(v.title) && flag(v.current) && flag(v.minimized) && flag(v.arranged);
export const wordWindows = list(isWordWindow);
export const sheetWindows = list((v: unknown): v is SheetWindowInfo =>
  record(v) && finite(v.id) && text(v.title) && flag(v.current) && flag(v.ready) && flag(v.paired) && flag(v.linked)
  && flag(v.focused) && optionalText(v.windowGroup) && record(v.bounds) && finite(v.bounds.x)
  && finite(v.bounds.y) && finite(v.bounds.width) && finite(v.bounds.height));
export function sheetPosition(v: unknown): v is SheetWindowMessage {
  return record(v) && (finite(v.zoom) || finite(v.revision) || (finite(v.x) && finite(v.y)));
}
export const spelling = list((v: unknown): v is Reply<'checkSpelling'>[number] =>
  record(v) && text(v.word) && strings(v.suggestions));
export const grammar = list(list((v: unknown): v is Reply<'checkWordGrammar'>[number][number] =>
  record(v) && finite(v.start) && finite(v.length) && text(v.description) && strings(v.suggestions)));
export const printers = list((v: unknown): v is Reply<'wordPrinters'>[number] =>
  record(v) && text(v.name) && text(v.displayName));
export const displays = list((v: unknown): v is Reply<'presentationDisplays'>[number] =>
  record(v) && finite(v.id) && text(v.label) && finite(v.width) && finite(v.height) && flag(v.current));
export function savePath(v: unknown): v is Reply<'presentationSavePath'> {
  return v === null || (record(v) && text(v.directory) && text(v.name));
}
export function pictures(v: unknown): v is Reply<'saveSheetPictures'> {
  return v === undefined || (record(v) && text(v.directory) && strings(v.saved) && strings(v.conflicts) && optionalText(v.error));
}
export function reveal(v: unknown): v is Reply<'revealWordFile'> {
  return v === 'missing' || v === 'shown' || v === 'unsaved';
}
