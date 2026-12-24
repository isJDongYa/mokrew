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

export type OperationMode = 'z' | 'c' | 'x' | 'v';

export interface OperationInputState {
  mode: OperationMode;
  pendingHelpAt: number | null;
}

export type OperationInputAction =
  | { kind: 'key'; event: Extract<KeyEvent, { kind: 'key' }> }
  | { kind: 'paste'; event: Extract<KeyEvent, { kind: 'paste' }> }
  | { kind: 'mode'; mode: OperationMode }
  | { kind: 'help' };

export interface OperationInputResult {
  state: OperationInputState;
  actions: OperationInputAction[];
}

export interface RouteOperationInputOptions {
  textInput?: boolean;
  timestamp?: number;
  helpSequenceTimeoutMs?: number;
}

const OPERATION_MODES: readonly OperationMode[] = ['z', 'c', 'x', 'v'];
const DEFAULT_HELP_SEQUENCE_TIMEOUT_MS = 240;

export function createOperationInputState(mode: OperationMode = 'z'): OperationInputState {
  return { mode, pendingHelpAt: null };
}

export function routeOperationInput(
  state: OperationInputState,
  event: KeyEvent,
  options: RouteOperationInputOptions = {},
): OperationInputResult {
  if (event.kind === 'paste') {
    return {
      state: { ...state, pendingHelpAt: null },
      actions: [{ kind: 'paste', event }],
    };
  }
  if (options.textInput) {
    return {
      state: { ...state, pendingHelpAt: null },
      actions: [{ kind: 'key', event }],
    };
  }

  const timestamp = options.timestamp ?? Date.now();
  const timeout = options.helpSequenceTimeoutMs ?? DEFAULT_HELP_SEQUENCE_TIMEOUT_MS;
  const pendingIsActive = state.pendingHelpAt !== null && timestamp - state.pendingHelpAt <= timeout;
  const replayPending = state.pendingHelpAt !== null && !pendingIsActive
    ? [{ kind: 'key' as const, event: helpKeyEvent() }]
    : [];

  const mode = operationModeForEvent(event);
  if (mode) {
    return {
      state: { mode, pendingHelpAt: null },
      actions: [...replayPending, { kind: 'mode', mode }],
    };
  }

  if (isPlainHelpKey(event)) {
    if (pendingIsActive) {
      return {
        state: { ...state, pendingHelpAt: null },
        actions: [{ kind: 'help' }],
      };
    }
    return {
      state: { ...state, pendingHelpAt: timestamp },
      actions: replayPending,
    };
  }

  return {
    state: { ...state, pendingHelpAt: null },
    actions: [...replayPending, { kind: 'key', event }],
  };
}

export function flushOperationInput(state: OperationInputState): OperationInputResult {
  if (state.pendingHelpAt === null) {
    return { state, actions: [] };
  }
  return {
    state: { ...state, pendingHelpAt: null },
    actions: [{ kind: 'key', event: helpKeyEvent() }],
  };
}

function operationModeForEvent(event: Extract<KeyEvent, { kind: 'key' }>): OperationMode | null {
  if (event.ctrl || event.alt || event.meta || event.shift || event.modifier) return null;
  const value = event.text ?? event.name;
  return OPERATION_MODES.find(mode => mode === value) ?? null;
}

function isPlainHelpKey(event: Extract<KeyEvent, { kind: 'key' }>): boolean {
  return (event.text ?? event.name) === 'h';
}

function helpKeyEvent(): Extract<KeyEvent, { kind: 'key' }> {
  return { kind: 'key', name: 'h', text: 'h' };
}
