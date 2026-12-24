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
// One closed input and one handoffUiStages run. The reference package is
// never forwarded to the next application. Only audit can release a UI save.
// prepare|audit P047|P061 SOURCE RUN inplace|saveAs A|B|C|read|read-before [angle] [xEmu]
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { buildId, documentSamples } from '../document-check.mjs';
import { changedParts, sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { nativeHandoffFixtures } from '../pptx-handoff-fixtures.mjs';
import { open } from './support/declaration-imports.mjs';
import { applyWithHistory } from './support/native-edits.mjs';

const [action, code, source, directory, mode, step, degrees = '27', xEmu] = process.argv.slice(2);
const group = code === 'P047';
assert.ok(source && directory && (group || code === 'P061'));
assert.ok(['prepare','audit'].includes(action) && ['inplace','saveAs'].includes(mode));
assert.ok(['A','B','C','read'].includes(step) || (group && step === 'read-before'));
const file = resolve(source), root = resolve(directory);
const reference = join(root,'reference',code);
const fixture = nativeHandoffFixtures[code];
const input = readFileSync(file);
const verify = step.startsWith('read');
const parts = [group ? 'ppt/slides/slide3.xml' : 'ppt/presentation.xml'];
const rename = (step === 'A' || step === 'C' ? 'MW' : 'WM') + '-061-A' + (mode === 'inplace' ? '1' : '2');
const identity = { code, mode, fixture, tree:buildId(), source:sha256(input) };
if (step === 'A') assert.deepEqual(input, documentSamples('pptx','handoff-desktop-stage').sample(fixture));

function inspect(doc) {
  const { slides, sections, customShows } = doc.ast().presentation;
  assert.equal(doc.state().format, 'pptx');
  if (!group) {
    const order = slides.map(s => s.id);
    assert.equal(order.length, 6);
    assert.deepEqual(sections.flatMap(s => s.slideIds), order);
    assert.equal(new Set(sections.map(s => s.id)).size, 3);
    assert.deepEqual(customShows.map(s => s.slideIds), [['256','260','258']]);
    return { sections, shows:customShows, order };
  }
  assert.equal(slides.length, 3);
  assert.equal(slides[2].id, '258');
  assert.equal(slides[2].partPath, parts[0]);
  const shape = s => ({
    id:s.id, type:s.type, name:s.name, text:s.text, bounds:s.bounds, childBounds:s.childBounds,
    rotation:s.rotation ?? 0, flipH:!!s.flipHorizontal, flipV:!!s.flipVertical, children:s.children?.map(shape),
  });
  return slides[2].elements.map(shape);
}

function selected(items) {
  const list = items.filter(s => s.id === '8');
  assert.equal(list.length, 1);
  assert.equal(list[0].type, 'group');
  return list[0];
}

function observe(value) {
  if (!group) return value;
  const { rotation, bounds, children } = selected(value);
  return { rotation, bounds, children:children.map(s => [s.id,s.text,s.bounds]) };
}

function groupEdit(expected) {
  const item = selected(expected);
  const order = step === 'C' || step === 'read' ? ['6','5'] : ['5','6'];
  assert.deepEqual(item.children.map(s => s.id), order);
  assert.deepEqual(item.children.map(s => s.text).sort(), ['Channel A','Channel B']);
  assert.equal(item.rotation, step === 'A' ? 0 : Number(degrees));
  if (verify) {
    assert.ok(Number.isSafeInteger(Number(xEmu)));
    assert.equal(item.bounds.x, Number(xEmu));
    return;
  }
  if (step === 'B') {
    item.children.reverse();
    return { kind:'presentation.reorderShape', slideId:'258', shapeId:'5', position:1 };
  }
  const edit = { kind:'presentation.setShapeTransform', slideId:'258', shapeId:'8' };
  if (step === 'A') {
    item.rotation = 27;
    return { ...edit, transformProperty:'rotation', value:item.rotation };
  }
  item.bounds.x += 12 * 12700;
  return { ...edit, transformProperty:'x', value:item.bounds.x };
}

function sectionEdit(expected) {
  const roster = [['Intake',['256','257']], [step === 'A' ? 'Calibration' : rename,
    step === 'C' || verify ? ['259','258'] : ['258','259']], ['Review',['260','261']]];
  if (verify) roster.unshift(roster.splice(1,1)[0]);
  const { sections } = expected;
  assert.deepEqual(sections.map(s => [s.name,s.slideIds]), roster);
  if (verify) return;
  const sectionId = sections[1].id;
  if (step === 'A') {
    sections[1].name = rename;
    return { kind:'presentation.updateSection', sectionId, name:rename };
  }
  if (step === 'B') sections[1].slideIds.reverse();
  else sections.unshift(sections.splice(1,1)[0]);
  expected.order = sections.flatMap(s => s.slideIds);
  return step === 'B' ? { kind:'presentation.moveSlide', slideId:'259', position:2 }
    : { kind:'presentation.moveSection', sectionId, position:0 };
}

function coldCheck(bytes, expected) {
  const doc = open(fixture, bytes);
  try {
    assert.equal(doc.state().sourceHash, sha256(bytes));
    assert.deepEqual(inspect(doc), expected);
    assert.equal(doc.undo(), false);
    assert.deepEqual(doc.serialize(), bytes);
  } finally { doc.close(); }
}

function prepare() {
  const doc = open(fixture, input);
  try {
    const before = inspect(doc);
    const expected = structuredClone(before);
    const command = group ? groupEdit(expected) : sectionEdit(expected);
    const report = { ...identity, step, verify, baseline:observe(before), stages:[] };
    if (!group) report.rename = rename;
    let bytes = input;
    if (command) {
      const result = applyWithHistory(doc, command);
      assert.deepEqual(result.changedParts, parts);
      assert.deepEqual(inspect(doc), expected);
      bytes = doc.serialize({archiveMode:'incremental'});
      assert.deepEqual(changedParts(input, bytes), parts);
      assert.deepEqual(changedParts(bytes, doc.serialize({archiveMode:'full'})), []);
      report.stages.push({ step, kind:command.kind, command, from:identity.source, to:sha256(bytes),
        parts, observed:observe(expected) });
    }
    coldCheck(bytes, expected);
    return { bytes, expected, report };
  } finally { doc.close(); }
}

const { bytes, expected, report } = prepare();
const write = (p,v) => writeFileSync(p, v, {flag:'wx'});
const standard = join(reference,'report.json');
const target = step + '.pptx';
if (action === 'prepare') {
  mkdirSync(root);
  mkdirSync(reference, {recursive:true});
  if (!verify) write(join(reference,target), bytes);
  write(standard, JSON.stringify(report));
  console.log(JSON.stringify({
    MOKREW_HANDOFF_UI_REFERENCE:join(root,'reference'), MOKREW_HANDOFF_EXTERNAL_SOURCE:file,
    MOKREW_HANDOFF_UI_CASE:code, MOKREW_HANDOFF_UI_MODE:mode, MOKREW_CHECKLIST_SAVED:root,
    MOKREW_PPTX_SCENARIO:'handoffUiStages', MOKREW_PPTX_SCENARIO_ONLY:'1',
    ...(step === 'read-before' ? { MOKREW_PPTX_GROUP_PROBE:'1' } : {}),
  }));
} else {
  assert.deepEqual(JSON.parse(readFileSync(standard)), JSON.parse(JSON.stringify(report)));
  const run = join(root,code,mode);
  const receipt = JSON.parse(readFileSync(join(run,'desktop.json')));
  for (const [k,v] of Object.entries(identity)) assert.equal(receipt[k], v, k);
  assert.equal(receipt.error, undefined);
  assert.equal(receipt.stages.length, verify ? 0 : 1);
  const saved = verify ? input : readFileSync(join(run,target));
  coldCheck(saved, expected);
  assert.deepEqual(readFileSync(file), input);
  if (verify) {
    const { initial, reopened, observed } = receipt.verification;
    assert.notEqual(initial.id, reopened.id);
    assert.equal(reopened.dirty, false);
    assert.deepEqual(observed, report.baseline);
  } else {
    const [stage] = receipt.stages;
    const [control] = report.stages;
    assert.equal(stage.step, step);
    assert.equal(stage.kind, control.kind);
    assert.equal(stage.prior, identity.source);
    assert.equal(stage.live.dirty, true);
    assert.equal(stage.undo.cursor, stage.start.cursor);
    assert.equal(stage.redo.cursor, stage.live.cursor);
    assert.equal(stage.saved.dirty, false);
    assert.equal(stage.reopened.dirty, false);
    assert.notEqual(stage.reopened.id, stage.start.id);
    assert.deepEqual(stage.referenceDelta, []);
    assert.deepEqual(stage.observed, control.observed);
    assert.deepEqual(stage.parts, parts);
    assert.deepEqual(changedParts(input, saved), parts);
    assert.equal(sha256(readFileSync(join(reference,target))), control.to);
    assert.deepEqual(changedParts(saved,bytes), []);
    assert.equal(stage.output, sha256(saved));
    write(join(root,'s' + ('ABC'.indexOf(step)+1) + '.pptx'), saved);
  }
  write(join(root,'result.json'), JSON.stringify({ ...report, output:sha256(saved), receipt }));
}
