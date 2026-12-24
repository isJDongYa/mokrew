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
  AnchoredOverlay,
  Buffer,
  Card,
  Drawer,
  RichComposer,
  SurfacePanel,
  line,
  rect,
  resolveAnchoredOverlayRect,
  span,
  style,
} from '../dist/index.js';

test('anchored overlay defaults to zero gap on both sides of the anchor', () => {
  const viewport = rect(0, 0, 80, 30);
  const bottomAnchor = rect(20, 5, 12, 1);
  const topAnchor = rect(20, 20, 12, 1);

  const below = resolveAnchoredOverlayRect(viewport, bottomAnchor, {
    width: 24,
    preferredHeight: 4,
    placement: 'bottom',
  });
  const above = resolveAnchoredOverlayRect(viewport, topAnchor, {
    width: 24,
    preferredHeight: 4,
    placement: 'top',
  });

  assert.equal(below.rect.y, bottomAnchor.y + bottomAnchor.height);
  assert.equal(above.rect.y + above.rect.height, topAnchor.y);
});

test('anchored overlay flips and clamps like a terminal dropdown', () => {
  const viewport = rect(0, 0, 80, 24);
  const anchor = rect(50, 20, 12, 1);

  const layout = resolveAnchoredOverlayRect(viewport, anchor, {
    width: 40,
    preferredHeight: 10,
    minHeight: 4,
    placement: 'bottom',
    gap: 1,
    viewportPadding: 2,
  });

  assert.equal(layout.placement, 'top');
  assert.deepEqual(layout.rect, rect(38, 9, 40, 10));
  assert.equal(layout.maxHeight, 10);
});

test('anchored overlay auto placement chooses the side with available space', () => {
  const viewport = rect(0, 0, 80, 30);

  const upper = resolveAnchoredOverlayRect(viewport, rect(20, 20, 12, 1), {
    width: 24,
    preferredHeight: 8,
    placement: 'auto',
    gap: 1,
    viewportPadding: 1,
  });
  const lower = resolveAnchoredOverlayRect(viewport, rect(20, 8, 12, 1), {
    width: 24,
    preferredHeight: 8,
    placement: 'auto',
    gap: 1,
    viewportPadding: 1,
  });

  assert.equal(upper.placement, 'top');
  assert.ok(upper.rect.y < 20);
  assert.equal(lower.placement, 'bottom');
  assert.ok(lower.rect.y > 8);
});

test('anchored overlay auto placement uses the larger clipped side when neither side fully fits', () => {
  const viewport = rect(0, 0, 80, 12);

  const layout = resolveAnchoredOverlayRect(viewport, rect(20, 7, 12, 1), {
    width: 24,
    preferredHeight: 10,
    placement: 'auto',
    gap: 1,
    viewportPadding: 1,
  });

  assert.equal(layout.placement, 'top');
  assert.equal(layout.maxHeight, 5);
});

test('surface panel, card, and drawer render reusable right-panel building blocks', () => {
  const buffer = Buffer.empty(60, 16);
  const palette = {
    surface: style({ bg: '#2f2f2f' }),
    text: style({ fg: '#d7dadf', bg: '#2f2f2f' }),
    muted: style({ fg: '#85898f', bg: '#2f2f2f' }),
    accent: style({ fg: '#f3a43b', bg: '#2f2f2f' }),
    focus: style({ fg: '#8fd8ff', bg: '#2f2f2f', bold: true }),
    border: style({ fg: '#626262', bg: '#2f2f2f' }),
    danger: style({ fg: '#c96051', bg: '#2f2f2f' }),
    success: style({ fg: '#89b17a', bg: '#2f2f2f' }),
    warning: style({ fg: '#f3a43b', bg: '#2f2f2f' }),
  };

  new SurfacePanel({
    title: 'Ctrl+4 Session Detail',
    active: true,
    activeLabel: 'active',
    palette,
    child: new Card({
      title: 'Tasker',
      subtitle: 'running',
      palette,
      lines: [
        line([span('Thinking: ', palette.muted), span('Checking files', palette.text)]),
        line([span('Tool: ', palette.muted), span('read_files Done', palette.success)]),
      ],
    }),
  }).render(buffer, rect(0, 0, 38, 8));

  new Drawer({
    title: 'Tool Drawer',
    width: 24,
    palette,
    child: new Card({
      title: 'read_files',
      subtitle: 'Done',
      palette,
      lines: ['Arguments:', '  {"path":"src"}'],
    }),
  }).render(buffer, rect(0, 0, 60, 16));

  const text = buffer.toPlainTextLines().join('\n');
  assert.match(text, /Ctrl\+4 Session Detail/);
  assert.match(text, /active/);
  assert.match(text, /Tasker/);
  assert.match(text, /Thinking:/);
  assert.match(text, /Tool: read_files Done/);
  assert.match(text, /Tool Drawer/);
  assert.equal(buffer.cellAt(2, 0).style.fg, '#f3a43b');
});

test('rich composer renders input box, chips, meta row, and anchored suggestions', () => {
  const buffer = Buffer.empty(72, 14);
  const palette = {
    surface: style({ bg: '#2f2f2f' }),
    text: style({ fg: '#d7dadf', bg: '#2f2f2f' }),
    muted: style({ fg: '#85898f', bg: '#2f2f2f' }),
    accent: style({ fg: '#f3a43b', bg: '#2f2f2f' }),
    focus: style({ fg: '#8fd8ff', bg: '#2f2f2f', bold: true }),
    border: style({ fg: '#626262', bg: '#2f2f2f' }),
    danger: style({ fg: '#c96051', bg: '#2f2f2f' }),
    success: style({ fg: '#89b17a', bg: '#2f2f2f' }),
    warning: style({ fg: '#f3a43b', bg: '#2f2f2f' }),
  };

  new RichComposer({
    value: 'open @src',
    cursor: 'open @src'.length,
    placeholder: '落墨生音...',
    inputMode: 'insert',
    chips: ['#review', '@README.md'],
    suggestions: [
      { label: '@src/app.ts', detail: 'file' },
      { label: '@src/components', detail: 'directory' },
    ],
    selectedSuggestion: 1,
    metaLeft: ['HIL', 'host', 'OpenAI/GPT-4.1', 'High'],
    metaRight: ['◉ 13%', 'Send'],
    palette,
  }).render(buffer, rect(0, 3, 72, 8));

  new AnchoredOverlay({
    anchor: rect(2, 4, 30, 1),
    width: 36,
    preferredHeight: 2,
    placement: 'top',
    gap: 1,
    palette,
    lines: ['@src/app.ts  file', '@src/components  directory'],
    selectedIndex: 1,
  }).render(buffer, rect(0, 0, 72, 14));

  const text = buffer.toPlainTextLines().join('\n');
  assert.match(text, /#review/);
  assert.match(text, /@README\.md/);
  assert.match(text, /open @src/);
  assert.match(text, /INSERT\s+HIL\s+host\s+OpenAI\/GPT-4\.1\s+High/);
  assert.match(text, /◉ 13%\s+Send/);
  assert.match(text, /@src\/components\s+directory/);
  const lines = buffer.toPlainTextLines();
  const selected = lines.findIndex((row) => row.includes('@src/components'));
  const unselected = lines.findIndex((row) => row.includes('@src/app.ts'));
  assert.ok(selected >= 0);
  assert.ok(unselected >= 0);
  assert.equal(buffer.cellAt(lines[unselected].indexOf('@src/app.ts'), unselected).style.fg, '#d7dadf');
  assert.equal(buffer.cellAt(lines[selected].indexOf('@src/components'), selected).style.fg, '#8fd8ff');
});

test('anchored overlay can render an opaque bordered panel', () => {
  const buffer = Buffer.empty(40, 10, style({ bg: '#111111' }));
  const palette = {
    surface: style({ bg: '#2f2f2f' }),
    text: style({ fg: '#d7dadf', bg: '#2f2f2f' }),
    muted: style({ fg: '#85898f', bg: '#2f2f2f' }),
    accent: style({ fg: '#f3a43b', bg: '#2f2f2f' }),
    border: style({ fg: '#626262', bg: '#2f2f2f' }),
    danger: style({ fg: '#c96051', bg: '#2f2f2f' }),
    success: style({ fg: '#89b17a', bg: '#2f2f2f' }),
    warning: style({ fg: '#f3a43b', bg: '#2f2f2f' }),
  };

  new AnchoredOverlay({
    anchor: rect(8, 2, 8, 1),
    width: 16,
    preferredHeight: 2,
    placement: 'bottom',
    palette,
    bordered: true,
    lines: ['Low', 'High'],
    selectedIndex: 1,
  }).render(buffer, rect(0, 0, 40, 10));

  const lines = buffer.toPlainTextLines();
  const lowY = lines.findIndex((row) => row.includes('Low'));
  const lowX = lines[lowY].indexOf('Low');

  assert.ok(lines.some((row) => row.includes('+--------------+')));
  assert.equal(buffer.cellAt(lowX, lowY).style.bg, '#2f2f2f');
  assert.equal(buffer.cellAt(lowX - 1, lowY).style.bg, '#2f2f2f');
  assert.equal(buffer.cellAt(lowX - 1, lowY).symbol, '|');
});
