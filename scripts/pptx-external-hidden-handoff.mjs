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
import assert from 'node:assert/strict';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { changedParts, runHandoff } from './pptx-external-agent-roundtrip.mjs';

export const source = 'pptx-05-hidden-slides-and-notes.pptx';
export const phase = process.env.MOKREW_PPTX_HIDDEN_PHASE;
const saveAs = process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1';
const mark = process.env.MOKREW_PPTX_EXTERNAL_MARK;
export const initialTitle = 'Hidden verification slide';
export const initialNote = 'Speaker note 3 / Hidden verification slide / full text retained.';
export function expected(changed) {
  assert.ok(['A', 'B', 'C', 'verify', 'control'].includes(phase));
  assert.match(mark, /^50\d{4}$/);
  const level = { control: 0, A: 0, B: 1, C: 2, verify: 3 }[phase]
    + Number(changed && phase !== 'control' && phase !== 'verify');
  return {
    hidden: level === 0,
    note: initialNote + (level >= 2 ? ' ' + mark : ''),
    title: initialTitle + (level >= 3 ? ' ' + mark + '3' : ''),
  };
}
export async function inspect(read, changed) {
  const want = expected(changed);
  const roster = await read({ scope: 'slides', detail: true });
  const ids = roster.slides.items.map(s => s.slideId);
  assert.deepEqual(ids, ['256', '257', '258', '259', '260']);
  assert.deepEqual(roster.slides.items.map(s => s.hidden), [false, false, want.hidden, false, false]);
  const normal = roster.showOrder.items.map(s => s.page);
  assert.deepEqual(normal, want.hidden ? [1, 2, 4, 5] : [1, 2, 3, 4, 5]);
  assert.deepEqual(roster.customShows.items.map(s => [s.name, s.count]), [['Short briefing', 3]]);
  const slideId = ids[2];
  const { shapes } = await read({ scope: 'slide', slideId });
  const shapeId = shapes.items.find(s => s.name === 'title').shapeId;
  const { paragraphs } = await read({ scope: 'text', slideId, shapeId, detail: true });
  assert.equal(paragraphs.items[0].text, want.title);
  const { notes } = await read({ scope: 'notes', slideId });
  assert.deepEqual(notes.lines.items.map(line => line.text), [want.note]);
  return { ...want, slideId, shapeId, normal, notesPart: notes.sourcePart };
}
function mutation(state) {
  const { slideId, shapeId } = state;
  if (phase === 'A') return { kind: 'presentation.setSlideHidden', slideId, hidden: false };
  if (phase === 'B') return { kind: 'presentation.setNotesText', slideId,
    paragraphTexts: [expected(true).note], expectedParagraphTexts: [state.note] };
  if (phase === 'C') return { kind: 'presentation.setShapeTextCharacters', slideId, shapeId,
    replacements: [{ paragraphIndex: 0, runIndex: 0, expected: state.title, text: expected(true).title }] };
  throw new Error('Unexpected write');
}
export function packageCheck(input, output, state) {
  const changed = changedParts(input, output);
  const slide = 'ppt/slides/slide3.xml';
  assert.deepEqual(changed, phase === 'A' || phase === 'C' ? [slide] : phase === 'B' ? [state.notesPart] : []);
  const parts = unzipSync(output);
  const paragraphs = path => Array.from(Buffer.from(parts[path]).toString().matchAll(/<a:p(?:\s[^>]*)?>(.*?)<\/a:p>/gsu),
    ([, paragraph]) => Array.from(paragraph.matchAll(/<a:t(?:\s[^>]*)?>(.*?)<\/a:t>/gsu), ([, text]) => text).join(''));
  assert.ok(paragraphs(slide).includes(state.title));
  assert.ok(paragraphs(state.notesPart).includes(state.note));
  return { changed, phase, mark };
}
if (process.argv[1] && pathToFileURL(resolve(process.argv[1])).href === import.meta.url) {
  await runHandoff(resolve(process.argv[2]), resolve(process.argv[3]), {
    command: ['A', 'B', 'C'].includes(phase) ? mutation : undefined, inspect, packageCheck, saveAs,
  });
}
