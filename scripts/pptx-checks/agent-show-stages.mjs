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
// P054 and P094. The next Agent always opens the bytes written at the
// preceding stage. Explicitly constructed morph inputs are marked separately.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { documentSamples } from '../document-check.mjs';
import { changedParts, runHandoff, sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { nativeHandoffFixtures as fixturesById } from '../pptx-handoff-fixtures.mjs';
import { session } from './support/deck.mjs';
import { applyWithHistory, writeCopy } from './support/native-edits.mjs';

const { sample, fixtures, output } = documentSamples('pptx', 'agent-show-stages');
const { createPptxDocumentSession: open } = await session();
const originalPath = id => {
  sample(fixturesById[id]);
  return join(fixtures, fixturesById[id]);
};

async function stage(input, label, copy, actions) {
  const file = join(output, label + '.pptx');
  const edit = Boolean(actions.command);
  await runHandoff(input, file, { ...actions, saveAs: edit && copy });
  const result = JSON.parse(readFileSync(file + '.json'));
  assert.equal(result.input, sha256(readFileSync(input)));
  assert.equal(result.output, sha256(readFileSync(file)));
  assert.deepEqual(result.states.map(s => s.label), edit ? ['before', 'live', 'undo', 'redo', 'reopen'] : ['before', 'reopen']);
  const value = ({ label, revision, ...data }) => data;
  const state = value(result.states.at(-1)), before = value(result.states[0]);
  assert.deepEqual(state, edit ? value(result.states[1]) : before);
  if (!edit) assert.equal(result.input, result.output);
  return { file, result, before, state };
}

const order = ['256', '257', '258', '259', '260'];
const hidden = [false, false, true, false, false];
const routes = [['256', '259', '260'], ['259', '256', '260'], ['259', '256', '260'], ['259', '260', '256']];
const original = 'Section A main';
const name = 'Short briefing';

async function customShow(input, step, mode, heading = 'P054 ' + mode, label = step) {
  const index = ['A', 'B', 'C', 'verify'].indexOf(step);
  const edit = step !== 'verify';
  const inspect = async (read, changed) => {
    const level = index + Number(changed && edit);
    const list = await read({ scope: 'slides', detail: true });
    assert.deepEqual(list.slides.items.map(v => v.slideId), order);
    assert.deepEqual(list.slides.items.map(v => v.hidden), hidden);
    assert.deepEqual(list.showProperties.selection, { kind: 'range', start: 2, end: 4 });
    assert.deepEqual(list.showOrder.items.map(v => v.page), [2, 4]);
    assert.deepEqual(list.customShows.items, [{ id: '1', name, count: 3 }]);
    const id = list.customShows.items[0].id;
    const selection = { scope: 'slides', detail: true, customShowId: id, limit: 2 };
    const first = await read(selection);
    assert.deepEqual(first.customShow, list.customShows.items[0]);
    assert.equal(first.members.total, 3);
    assert.equal(first.members.nextOffset, 2);
    const second = await read({ ...selection, offset: first.members.nextOffset });
    assert.deepEqual(second.customShow, first.customShow);
    assert.equal(second.members.total, 3);
    assert.equal(second.members.nextOffset, undefined);
    const members = first.members.items.concat(second.members.items);
    assert.deepEqual(members, routes[level].map((slideId, i) => ({
      position: i + 1, slideId, page: order.indexOf(slideId) + 1, hidden: false, nodeId: 'pptx:slide:' + slideId,
    })));
    const slideId = order[1];
    const slide = await read({ scope: 'slide', slideId });
    const title = slide.shapes.items.find(v => v.name === 'title');
    assert.equal(title.shapeId, '2');
    const text = await read({ scope: 'text', slideId, shapeId: title.shapeId, detail: true });
    assert.equal(text.paragraphs.total, 1);
    const value = text.paragraphs.items[0].text;
    assert.equal(value, level >= 2 ? heading : original);
    return {
      order, show: name, route: members.map(v => v.slideId), heading: value, id, members,
      active: list.showOrder.items.map(v => v.page), slideId, shapeId: title.shapeId
    };
  };
  const command = state => step === 'B' ?
    {
      kind: 'presentation.setShapeTextCharacters', slideId: state.slideId, shapeId: state.shapeId,
      replacements: [{ paragraphIndex: 0, runIndex: 0, expected: state.heading, text: heading }]
    } :
    { kind: 'presentation.updateCustomShow', customShowId: state.id, slideIds: routes[index + 1] };
  const packageCheck = (before, after) => {
    const parts = changedParts(before, after);
    assert.deepEqual(parts, !edit ? [] : [step === 'B' ? 'ppt/slides/slide2.xml' : 'ppt/presentation.xml']);
    if (!edit) assert.deepEqual(before, after);
    return { step, parts };
  };
  const { file } = await stage(input, 'P054-' + mode + '-' + label, mode === 'copy', { inspect, packageCheck, command: edit ? command : undefined });
  return file;
}

async function morph(input, label, step, mode, expectedDuration) {
  if (step === 'C' || step === 'verify') assert([1799, 1800].includes(expectedDuration));
  const slideId = '258', shapeId = '6';
  const inspect = async (read, changed) => {
    const current = (await read({ scope: 'shape', slideId, shapeId, detail: true })).shape;
    const previous = (await read({ scope: 'shape', slideId: '257', shapeId, detail: true })).shape;
    const timing = id => read({ scope: 'timing', slideId: id, detail: true });
    const first = await timing('256'), peer = await timing('257'), third = await timing(slideId);
    const { transition, transitionPlayback: playback } = third;
    const { sound } = first.transition;
    assert.equal(sound.name, 'harbor-cue.wav');
    assert.equal(first.transition.direction, 'u');
    assert.equal(transition.type, 'morph');
    assert.equal(transition.morphOption, 'byWord');
    assert.equal(current.name, 'body-0');
    assert.equal(current.name, previous.name);
    assert.equal(previous.bounds.x, 933450);
    assert.equal(previous.bounds.y, 2066925);
    if (step !== 'verify') {
      assert.equal(current.bounds.x, { A: changed ? 1060450 : 933450, B: 1148715, C: 1060450 }[step]);
      assert.equal(current.bounds.y, step === 'C' && changed ? 2130425 : 2066925);
      assert.equal(transition.durationMs, step === 'C' ? expectedDuration : step === 'B' && changed ? 1800 : 1250);
    } else {
      const horizontalFirst = expectedDuration === 1800;
      assert.equal(current.bounds.x, horizontalFirst ? 1148715 : 1060450);
      assert.equal(current.bounds.y, horizontalFirst ? 2282190 : 2130425);
      assert.equal(transition.durationMs, expectedDuration);
    }
    assert.equal(playback.mode, 'word');
    assert.ok(playback.matches.items.some(m => m.from === shapeId && m.to === shapeId));
    return {
      bounds: current.bounds, peer: previous.bounds, pair: current.name, transition, sound,
      details: { first: first.transition, second: peer.transition, fallback: third.transitionFallback, playback }
    };
  };
  const command = state => step === 'B' ? { kind: 'presentation.setSlideTransition', slideId, transition: { ...state.transition, durationMs: 1800 } }
    : { kind: 'presentation.setShapeTransform', slideId, shapeId, bounds: { ...state.bounds, ...(step === 'A' ? { x: 1060450 } : { y: 2130425 }) } };
  const { file, before, state } = await stage(input, 'P094-' + mode + '-' + label, mode === 'copy', {
    command: step === 'verify' ? undefined : command, inspect,
    packageCheck(input, bytes, state) {
      const parts = changedParts(input, bytes);
      assert.deepEqual(parts, step === 'verify' ? [] : ['ppt/slides/slide3.xml']);
      const sound = unzipSync(bytes)[state.sound.resourceId];
      assert.ok(sound?.length);
      return { parts, audioSha256: sha256(sound) };
    },
  });
  const selected = ({ details, ...data }) => data;
  const expected = structuredClone(selected(before));
  if (step === 'B') expected.transition.durationMs = 1800;
  else if (step === 'A') expected.bounds.x = 1060450;
  else if (step === 'C') expected.bounds.y = 2130425;
  assert.deepEqual(selected(state), expected);
  return file;
}

// Construct just the missing boundary value with the native AST. These
// controls exercise the exact 1 ms difference without claiming a foreign save.
function control(input, mode, label, fields) {
  const file = join(output, 'P094-' + mode + '-control-' + label + '.pptx');
  const doc = open(input, readFileSync(input));
  try {
    const slide = doc.ast().presentation.slides[2];
    const shape = slide.elements.find(v => v.id === '6');
    const command = fields.durationMs ?
      { kind: 'presentation.setSlideTransition', slideId: slide.id, transition: { ...slide.transition, ...fields } } :
      { kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: shape.id, bounds: { ...shape.bounds, ...fields } };
    applyWithHistory(doc, command);
    const bytes = writeCopy(doc, file, 'incremental', slide.partPath);
    writeFileSync(file + '.json', JSON.stringify({
      origin: 'native-ast-control', input: sha256(readFileSync(input)), command,
      output: sha256(bytes)
    }, null, 2) + '\n', { flag: 'wx' });
  } finally { doc.close() }
  return file;
}

for (const mode of ['save', 'copy']) {
  test('P054 ' + mode + ' paginated show membership, hidden slides and title', async () => {
    let path = originalPath('P054');
    for (const step of ['A', 'B', 'C', 'verify']) path = await customShow(path, step, mode);
  });
  test('P094 ' + mode + ' Agent stages with a constructed 1799 ms transition', async () => {
    const moved = await morph(originalPath('P094'), 'A', 'A', mode);
    const timed = control(moved, mode, 'timing', { durationMs: 1799 });
    const final = await morph(timed, 'C', 'C', mode, 1799);
    await morph(final, 'verify-1799', 'verify', mode, 1799);
  });
  test('P094 ' + mode + ' Agent duration 1800 ms with constructed coordinates', async () => {
    const moved = control(originalPath('P094'), mode, 'x', { x: 1148715 });
    const timed = await morph(moved, 'B', 'B', mode);
    const final = control(timed, mode, 'y', { y: 2282190 });
    await morph(final, 'verify-1800', 'verify', mode, 1800);
  });
}

// Each stage starts from the actual previous editor's archived bytes. They
// remain independent of the native controls above, even for a matching hash.
const directory = process.argv[2];
if (directory) {
  const data = readFileSync(join(directory, 'stages.json'));
  assert.equal(sha256(data), '3a26fa1e7b5dd2f657220ab1511d9e447c5b8afcf2d7f70eea38d95f83dee046');
  const cases = JSON.parse(data);
  assert.equal(Object.keys(cases).length, 16);
  for (const code of ['P054', 'P094']) for (const mode of ['save', 'copy']) {
    for (const step of ['A', 'B', 'C', 'verify']) {
      const key = [code, mode, step].join('-');
      test(key + ' from the preceding saved stage', async () => {
        const entry = cases[key];
        const input = join(directory, entry.input + '.pptx');
        assert.equal(sha256(readFileSync(input)), entry.input);
        if (step === 'A') assert.deepEqual(readFileSync(originalPath(code)), readFileSync(input));
        const label = 'received-' + step;
        const file = code === 'P054' ? await customShow(input, step, mode, entry.heading, label)
          : await morph(input, label, step, mode, step === 'C' ? 1799 : 1800);
        const receipt = JSON.parse(readFileSync(file + '.json'));
        if (code === 'P094') assert.equal(receipt.audioSha256, entry.sound);
        const prior = readFileSync(join(directory, entry.expected + '.pptx'));
        assert.equal(sha256(prior), entry.expected);
        assert.equal(sha256(readFileSync(input)), entry.input);
        assert.equal(receipt.output, entry.expected);
      });
    }
  }
}
