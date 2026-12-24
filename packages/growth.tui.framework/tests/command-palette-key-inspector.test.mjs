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
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  commandPaletteCandidatePage,
  createCommandPaletteState,
  createKeyInspectorState,
  moveCommandPaletteSelection,
  pageCommandPaletteCandidates,
  recordKeyInspection,
  selectedCommandPaletteCandidate,
  setCommandPaletteCandidates,
} from '../dist/index.js';

test('command palette keeps selection inside explicit candidate pages', () => {
  let state = createCommandPaletteState();
  state = setCommandPaletteCandidates(state, [
    { value: 'status', description: 'Show status', executable: true },
    { value: 'refresh', description: 'Reload data', executable: true },
    { value: 'workspace', description: 'Workspace commands', executable: false },
    { value: 'file', description: 'File commands', executable: false },
    { value: 'search', description: 'Search commands', executable: false },
  ], 2);

  assert.deepEqual(commandPaletteCandidatePage(state).map((candidate) => candidate.value), ['status', 'refresh']);
  state = moveCommandPaletteSelection(state, 1);
  state = moveCommandPaletteSelection(state, 1);
  assert.equal(selectedCommandPaletteCandidate(state)?.value, 'refresh');

  state = pageCommandPaletteCandidates(state, 1);
  assert.deepEqual(commandPaletteCandidatePage(state).map((candidate) => candidate.value), ['workspace', 'file']);
  assert.equal(selectedCommandPaletteCandidate(state)?.value, 'workspace');
});

test('key inspector records raw and normalized events and coalesces repeats', () => {
  let state = createKeyInspectorState();
  state = recordKeyInspection(state, { kind: 'key', name: 'a', text: 'a' }, 'a');
  state = recordKeyInspection(state, { kind: 'key', name: 'a', text: 'a', phase: 'repeat' }, '\x1b[97;1:2u');
  state = recordKeyInspection(state, { kind: 'key', name: 'a', text: 'a', phase: 'repeat' }, '\x1b[97;1:2u');
  state = recordKeyInspection(state, { kind: 'key', name: 'a', phase: 'release' }, '\x1b[97;1:3u');

  assert.equal(state.entries.length, 3);
  assert.equal(state.entries[1]?.count, 2);
  assert.equal(state.entries[1]?.raw, '\x1b[97;1:2u');
  assert.equal(state.capabilities.keyPhases, true);
  assert.equal(state.capabilities.keyRelease, true);
});
