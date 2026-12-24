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
  PanelHost,
  rect,
  resolveSinglePanelLayout,
} from '../dist/index.js';

test('single panel layout keeps the frame full width and centers only its bounded content', () => {
  assert.deepEqual(resolveSinglePanelLayout(rect(0, 0, 90, 28), 'session', 120), {
    activePanelId: 'session',
    panel: rect(0, 0, 90, 28),
    content: rect(1, 1, 88, 26),
  });
  assert.deepEqual(resolveSinglePanelLayout(rect(0, 0, 180, 50), 'session', 120), {
    activePanelId: 'session',
    panel: rect(0, 0, 180, 50),
    content: rect(30, 1, 120, 48),
  });
  assert.deepEqual(resolveSinglePanelLayout(rect(10, 3, 181, 24), 'session', 120), {
    activePanelId: 'session',
    panel: rect(10, 3, 181, 24),
    content: rect(40, 4, 120, 22),
  });
});

test('panel host keeps one active panel and lays out no rail or secondary pane', () => {
  const host = new PanelHost([
    { id: 'files', title: 'Files' },
    { id: 'editor', title: 'Editor' },
    { id: 'terminal', title: 'Terminal', disabled: true },
    { id: 'session', title: 'Session' },
  ], { activePanelId: 'files' });

  assert.equal(host.activePanel()?.id, 'files');
  assert.equal(host.activate('terminal'), false);
  assert.equal(host.activePanel()?.id, 'files');

  host.activate('editor');
  host.activateNext();
  assert.equal(host.activePanel()?.id, 'session');
  assert.deepEqual(host.layout(rect(0, 0, 160, 40), 120), {
    activePanelId: 'session',
    panel: rect(0, 0, 160, 40),
    content: rect(20, 1, 120, 38),
  });

  host.activatePrevious();
  assert.equal(host.activePanel()?.id, 'editor');
  assert.deepEqual(host.visiblePanels().map((panel) => panel.id), ['files', 'editor', 'session']);
});
