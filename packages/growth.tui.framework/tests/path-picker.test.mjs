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
  beginPathPickerNavigation,
  canConfirmPathPicker,
  createPathPickerState,
  movePathPickerFocus,
  movePathPickerHorizontalPage,
  movePathPickerVerticalPage,
  pathPickerHorizontalPageCount,
  pathPickerVerticalPageCount,
  replacePathPickerSnapshot,
  setPathPickerViewport,
  togglePathPickerSelection,
  visiblePathPickerEntries,
  visiblePathPickerPlaceRows,
} from '../dist/index.js';

function snapshot(currentPath = '/repo') {
  return {
    server: { label: 'Local', platform: 'darwin', cwd: '/repo' },
    currentPath,
    parentPath: '/',
    entries: [
      { id: 'src', name: 'src', path: `${currentPath}/src`, type: 'directory', selectable: true },
      { id: 'plugin', name: 'demo.eip', path: `${currentPath}/demo.eip`, type: 'file', selectable: true },
    ],
    shortcutPlaces: [{ id: 'home', label: 'Home', path: '/Users/test' }],
    recentPlaces: [],
  };
}

test('path picker starts unselected and only enables confirmation after an explicit selection', () => {
  let state = createPathPickerState({
    mode: 'directory',
    snapshot: snapshot(),
  });

  assert.equal(state.selectedPath, null);
  assert.equal(canConfirmPathPicker(state), false);

  state = { ...state, focusId: 'entry:src' };
  state = togglePathPickerSelection(state);
  assert.equal(state.selectedPath, '/repo/src');
  assert.equal(canConfirmPathPicker(state), true);

  state = togglePathPickerSelection(state);
  assert.equal(state.selectedPath, null);
  assert.equal(canConfirmPathPicker(state), false);
});

test('path picker clears selection as soon as directory navigation begins', () => {
  let state = createPathPickerState({ mode: 'directory', snapshot: snapshot() });
  state = togglePathPickerSelection({ ...state, focusId: 'entry:src' });

  state = beginPathPickerNavigation(state);
  assert.equal(state.selectedPath, null);
  assert.equal(canConfirmPathPicker(state), false);

  state = replacePathPickerSnapshot(state, snapshot('/repo/src'));
  assert.equal(state.selectedPath, null);
  assert.equal(state.verticalPage, 0);
  assert.equal(state.horizontalPage, 0);
});

test('same-directory refresh retains a valid selection and drops a missing selection', () => {
  let state = createPathPickerState({ mode: 'file', snapshot: snapshot() });
  state = togglePathPickerSelection({ ...state, focusId: 'entry:plugin' });

  state = replacePathPickerSnapshot(state, snapshot());
  assert.equal(state.selectedPath, '/repo/demo.eip');

  state = replacePathPickerSnapshot(state, { ...snapshot(), entries: [] });
  assert.equal(state.selectedPath, null);
  assert.equal(canConfirmPathPicker(state), false);
});

test('directory mode can select the current path while file mode only selects files', () => {
  let directory = createPathPickerState({ mode: 'directory', snapshot: snapshot() });
  directory = togglePathPickerSelection({ ...directory, focusId: 'current' });
  assert.equal(directory.selectedPath, '/repo');

  let file = createPathPickerState({ mode: 'file', snapshot: snapshot() });
  file = togglePathPickerSelection({ ...file, focusId: 'entry:src' });
  assert.equal(file.selectedPath, null);
  file = togglePathPickerSelection({ ...file, focusId: 'entry:plugin' });
  assert.equal(file.selectedPath, '/repo/demo.eip');
});

test('directory mode exposes directories only while file mode keeps directories and files', () => {
  const directory = createPathPickerState({ mode: 'directory', snapshot: snapshot() });
  assert.deepEqual(visiblePathPickerEntries(directory).map((entry) => entry.name), ['src']);

  const file = createPathPickerState({ mode: 'file', snapshot: snapshot() });
  assert.deepEqual(visiblePathPickerEntries(file).map((entry) => entry.name), ['src', 'demo.eip']);
});

test('vertical paging is shared by both lists and does not depend on the focused region', () => {
  const entries = Array.from({ length: 5 }, (_, index) => ({
    id: `dir-${index}`,
    name: `dir-${index}`,
    path: `/repo/dir-${index}`,
    type: 'directory',
    selectable: true,
  }));
  const shortcutPlaces = Array.from({ length: 5 }, (_, index) => ({
    id: `place-${index}`,
    label: `Place ${index}`,
    path: `/place-${index}`,
  }));
  let state = createPathPickerState({
    mode: 'directory',
    snapshot: { ...snapshot(), entries, shortcutPlaces },
  });
  state = setPathPickerViewport(state, {
    layout: 'wide',
    entryRows: 2,
    placeRows: 2,
    entryColumns: 20,
    placeColumns: 20,
  });
  state = { ...state, selectedPath: '/repo' };

  for (const focusId of [
    'parent',
    'current',
    'refresh',
    'place:place-0',
    'entry:dir-0',
    'cancel',
    'confirm',
  ]) {
    const paged = movePathPickerVerticalPage({ ...state, focusId }, 1);
    assert.equal(paged.verticalPage, 1, `focus ${focusId} should not block paging`);
  }

  state = movePathPickerVerticalPage({ ...state, focusId: 'refresh' }, 1);
  assert.equal(state.verticalPage, 1);
  assert.equal(state.focusId, 'refresh');
  assert.equal(pathPickerVerticalPageCount(state), 3);
  assert.deepEqual(visiblePathPickerEntries(state).map((entry) => entry.name), ['dir-2', 'dir-3']);
  assert.deepEqual(visiblePathPickerPlaceRows(state).map((place) => place.label), ['Place 2', 'Place 3']);
});

test('shortcut and recent workspace rows have a non-focusable separator', () => {
  let state = createPathPickerState({
    mode: 'directory',
    snapshot: {
      ...snapshot(),
      recentPlaces: [{ id: 'alpha', label: 'Alpha', path: '/repo/alpha' }],
    },
    placeRows: 4,
  });

  assert.deepEqual(
    visiblePathPickerPlaceRows(state).map((row) => (
      row.kind === 'separator' ? 'separator' : `${row.kind}:${row.label}`
    )),
    ['shortcut:Home', 'separator', 'recent:Alpha'],
  );

  state = movePathPickerFocus({ ...state, focusId: 'place:home' }, 'down');
  assert.equal(state.focusId, 'recent:alpha');
});

test('horizontal paging uses both list widths and preserves focus', () => {
  let state = createPathPickerState({
    mode: 'directory',
    snapshot: {
      ...snapshot(),
      entries: [{
        id: 'long',
        name: 'a-very-long-directory-name',
        path: '/repo/a-very-long-directory-name',
        type: 'directory',
        selectable: true,
      }],
      shortcutPlaces: [{ id: 'home', label: 'A very long location label', path: '/Users/test' }],
    },
  });
  state = setPathPickerViewport(state, {
    layout: 'wide',
    entryRows: 4,
    placeRows: 4,
    entryColumns: 10,
    placeColumns: 10,
  });
  state = { ...state, focusId: 'refresh' };

  assert.ok(pathPickerHorizontalPageCount(state) > 1);
  state = movePathPickerHorizontalPage(state, 1);
  assert.equal(state.horizontalPage, 1);
  assert.equal(state.focusId, 'refresh');
});
