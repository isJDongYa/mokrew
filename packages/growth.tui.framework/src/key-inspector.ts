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
import type { KeyEvent } from './key.js';

export interface KeyInspectorCapabilities {
  modifiers: boolean;
  keyPhases: boolean;
  keyRelease: boolean;
}

export interface KeyInspectionEntry {
  event: KeyEvent;
  raw: string | null;
  count: number;
}

export interface KeyInspectorState {
  entries: KeyInspectionEntry[];
  capabilities: KeyInspectorCapabilities;
}

export function createKeyInspectorState(): KeyInspectorState {
  return {
    entries: [],
    capabilities: {
      modifiers: false,
      keyPhases: false,
      keyRelease: false,
    },
  };
}

export function recordKeyInspection(
  state: KeyInspectorState,
  event: KeyEvent,
  raw: string | null = null,
): KeyInspectorState {
  const normalizedRaw = raw ?? null;
  const previous = state.entries.at(-1);
  const repeated = previous
    && event.kind === 'key'
    && event.phase === 'repeat'
    && keyEventsEqual(previous.event, event)
    && previous.raw === normalizedRaw;
  const entries = repeated
    ? [...state.entries.slice(0, -1), { ...previous, count: previous.count + 1 }]
    : [...state.entries, { event: cloneKeyEvent(event), raw: normalizedRaw, count: 1 }];
  const keyEvent = event.kind === 'key' ? event : null;
  return {
    entries,
    capabilities: {
      modifiers: state.capabilities.modifiers || Boolean(keyEvent?.ctrl || keyEvent?.alt || keyEvent?.meta || keyEvent?.shift || keyEvent?.modifier),
      keyPhases: state.capabilities.keyPhases || Boolean(keyEvent?.phase),
      keyRelease: state.capabilities.keyRelease || keyEvent?.phase === 'release',
    },
  };
}

export function formatKeyInspectionEvent(event: KeyEvent): string {
  if (event.kind === 'paste') return `paste ${JSON.stringify(event.text)}`;
  const modifiers = [event.ctrl && 'ctrl', event.alt && 'alt', event.meta && 'meta', event.shift && 'shift'].filter(Boolean);
  const prefix = modifiers.length > 0 ? `${modifiers.join('+')}+` : '';
  const phase = event.phase ? ` ${event.phase}` : '';
  const text = event.text !== undefined ? ` text=${JSON.stringify(event.text)}` : '';
  return `${prefix}${event.name}${phase}${text}`;
}

function keyEventsEqual(left: KeyEvent, right: KeyEvent): boolean {
  return JSON.stringify(left) === JSON.stringify(right);
}

function cloneKeyEvent(event: KeyEvent): KeyEvent {
  return { ...event };
}
