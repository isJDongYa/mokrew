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
import type { DesktopTab, OfficeWindow, WordTabPosition } from '@mokrew/contracts/desktop-bridge';

export type Guard<T> = (value: unknown) => value is T;

export function record(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}
export const text = (value: unknown): value is string => typeof value === 'string';
export const optionalText = (value: unknown) => value === undefined || text(value);
export const flag = (value: unknown): value is boolean => typeof value === 'boolean';
export const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);
// Shared with the sandboxed preload, which cannot import the host runtime.
export const isList = (value: unknown): value is unknown[] => Array.isArray(value);
export function list<T>(check: Guard<T>): Guard<T[]> {
  return (value): value is T[] => isList(value) && value.every(check);
}

export function position(value: unknown): value is WordTabPosition {
  return record(value) && text(value.id) && finite(value.revision) && text(value.mode)
    && text(value.layout) && finite(value.top) && finite(value.left);
}
export function officeWindow(value: unknown): value is OfficeWindow<DesktopTab> {
  if (!record(value) || !finite(value.slot) || (value.kind !== 'word' && value.kind !== 'sheet')
      || (value.position !== undefined && !position(value.position))) return false;
  return documentTab(value.tab);
}

export function documentTab(tab: unknown): tab is DesktopTab & { type: 'document'; resource: string } {
  return record(tab) && tab.type === 'document' && text(tab.name) && text(tab.resource) && !!tab.resource
    && optionalText(tab.localFile) && optionalText(tab.workspaceId) && optionalText(tab.sessionId)
    && optionalText(tab.homeWorkspaceId) && optionalText(tab.path) && optionalText(tab.mime)
    && (tab.readOnly === undefined || flag(tab.readOnly));
}
