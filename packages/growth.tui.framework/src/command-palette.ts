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
export interface CommandPaletteCandidate {
  value: string;
  description: string;
  executable: boolean;
}

export interface CommandPaletteState {
  input: string;
  caret: number;
  candidates: CommandPaletteCandidate[];
  candidateIndex: number;
  candidatePage: number;
  candidatePageSize: number;
  output: string[];
  outputPage: number;
  outputPageSize: number;
}

export function createCommandPaletteState(): CommandPaletteState {
  return {
    input: '',
    caret: 0,
    candidates: [],
    candidateIndex: 0,
    candidatePage: 0,
    candidatePageSize: 1,
    output: [],
    outputPage: 0,
    outputPageSize: 1,
  };
}

export function setCommandPaletteCandidates(
  state: CommandPaletteState,
  candidates: CommandPaletteCandidate[],
  pageSize: number,
): CommandPaletteState {
  return {
    ...state,
    candidates: candidates.map((candidate) => ({ ...candidate })),
    candidateIndex: 0,
    candidatePage: 0,
    candidatePageSize: Math.max(1, Math.floor(pageSize)),
  };
}

export function commandPaletteCandidatePage(state: CommandPaletteState): CommandPaletteCandidate[] {
  const start = state.candidatePage * state.candidatePageSize;
  return state.candidates.slice(start, start + state.candidatePageSize);
}

export function selectedCommandPaletteCandidate(state: CommandPaletteState): CommandPaletteCandidate | null {
  return state.candidates[state.candidateIndex] ?? null;
}

export function moveCommandPaletteSelection(state: CommandPaletteState, delta: number): CommandPaletteState {
  const start = state.candidatePage * state.candidatePageSize;
  const end = Math.min(state.candidates.length, start + state.candidatePageSize) - 1;
  if (end < start) return { ...state, candidateIndex: 0 };
  return {
    ...state,
    candidateIndex: Math.max(start, Math.min(end, state.candidateIndex + delta)),
  };
}

export function pageCommandPaletteCandidates(state: CommandPaletteState, delta: number): CommandPaletteState {
  const pageCount = Math.max(1, Math.ceil(state.candidates.length / state.candidatePageSize));
  const candidatePage = Math.max(0, Math.min(pageCount - 1, state.candidatePage + delta));
  return {
    ...state,
    candidatePage,
    candidateIndex: Math.min(state.candidates.length - 1, candidatePage * state.candidatePageSize),
  };
}
