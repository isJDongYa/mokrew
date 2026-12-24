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
  ComposerState,
  StreamingMarkdown,
  groupTimelineItems,
  renderMarkdown,
} from '../dist/index.js';

test('markdown renderer handles common transcript blocks', () => {
  const lines = renderMarkdown([
    '# Title',
    '',
    '- item',
    '> quote',
    '```ts',
    'const x = 1',
    '```',
  ].join('\n'), { width: 20 }).lines.map((line) => line.plainText);

  assert.deepEqual(lines, ['Title', '', '• item', 'quote', 'Code: ts', 'const x = 1']);
});

test('markdown renderer previews inline markdown without raw markers', () => {
  const lines = renderMarkdown([
    '## Summary',
    '1. **Done** with `pnpm test`',
    'See [docs](https://example.com) and _notes_.',
  ].join('\n'), { width: 80 }).lines.map((line) => line.plainText);

  assert.deepEqual(lines, [
    'Summary',
    '1. Done with pnpm test',
    'See docs and notes.',
  ]);
});

test('markdown renderer degrades frontend diagram, math, and table blocks for terminals', () => {
  const lines = renderMarkdown([
    '```mermaid',
    'graph TD;',
    'A-->B;',
    '```',
    '',
    '$$',
    'E=mc^2',
    '$$',
    '',
    '| Name | Value |',
    '| --- | ---: |',
    '| **Item** | `42` |',
  ].join('\n'), { width: 80 }).lines.map((line) => line.plainText);

  assert.deepEqual(lines, [
    'Mermaid diagram',
    'graph TD;',
    'A-->B;',
    '',
    'Formula',
    'E=mc^2',
    '',
    'Name  Value',
    'Item  42',
  ]);
});

test('timeline groups adjacent items with the same role and agent name', () => {
  const groups = groupTimelineItems([
    { id: '1', role: 'assistant', actorName: 'Agent', kind: 'body' },
    { id: '2', role: 'assistant', actorName: 'Agent', kind: 'tool' },
    { id: '3', role: 'system', actorName: 'Echo Code', kind: 'status' },
    { id: '4', role: 'assistant', actorName: 'Agent', kind: 'body' },
  ]);

  assert.deepEqual(groups.map((group) => ({
    role: group.role,
    actorName: group.actorName,
    ids: group.items.map((item) => item.id),
  })), [
    { role: 'assistant', actorName: 'Agent', ids: ['1', '2'] },
    { role: 'system', actorName: 'Echo Code', ids: ['3'] },
    { role: 'assistant', actorName: 'Agent', ids: ['4'] },
  ]);
});

test('streaming markdown separates stable lines from mutable tail', () => {
  const stream = new StreamingMarkdown({ width: 40 });

  assert.deepEqual(stream.pushDelta('hello'), { stable: [], tail: ['hello'] });
  assert.deepEqual(stream.pushDelta('\nworld'), { stable: ['hello'], tail: ['world'] });
  assert.deepEqual(stream.finalize(), ['world']);
});

test('composer tracks symbol trigger and suggestion selection', () => {
  const composer = new ComposerState();
  composer.insert('open @fi');
  composer.setSuggestions([
    { id: 'file-a', label: 'file-a.ts', value: 'src/file-a.ts' },
    { id: 'file-b', label: 'file-b.ts', value: 'src/file-b.ts' },
  ]);
  composer.selectNextSuggestion();

  assert.deepEqual(composer.currentTrigger(), { symbol: '@', query: 'fi', start: 5, end: 8 });
  assert.equal(composer.selectedSuggestion()?.id, 'file-b');
  composer.acceptSuggestion();
  assert.equal(composer.value, 'open src/file-b.ts');
});
