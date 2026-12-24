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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const digest = bytes => createHash('sha256').update(bytes).digest('hex');

function checkSaveAs(run, saves) {
  const step = label => run.steps.find(item => item.label === label);
  const cancel = step('cancelPicker'), conflict = step('conflict'), save = step('saveAs');
  assert.ok(cancel.end < conflict.start && conflict.end < save.start);
  assert.match(conflict.reason, /另存目标已存在/u);
  assert.deepEqual(saves.map(s => s.status), [400, 200]);
  assert.ok(Number.isInteger(saves[0].revision));
  assert.equal(saves[0].revision, saves[1].revision, 'Retry must save the same edited revision');
  assert.ok(save.readable >= save.start && save.title >= save.start);
  if (run.scenario !== 'nativeAs') return;
  const panel = step('cancelNative');
  assert.ok(run.visible && panel.end < cancel.start);
  for (const s of [panel, conflict, save]) {
    assert.ok(s.start <= s.panelRequest && s.panelRequest <= s.sheet &&
      s.sheet <= s.confirmed && s.confirmed <= s.end, 'Native sheet request, appearance and confirmation');
  }
  assert.ok(conflict.confirmed <= conflict.replaced && conflict.replaced <= saves[0].at);
  assert.ok(save.confirmed <= saves[1].at && save.confirmed <= save.readable && save.confirmed <= save.title);
  const original = run.nativeSource;
  assert.equal(original.revision, saves[0].revision);
  assert.equal(original.afterConflict, original.collision);
  assert.equal(original.sha256, run.source);
  assert.equal(original.savedAs, run.saved);
}

function checkConsecutive(saves, events) {
  assert.deepEqual(saves.map(item => item.status), [200, 200], 'Two edits require exactly two successful saves');
  const [first, second] = saves;
  assert.ok(first.revision < second.revision && first.end <= second.at, 'Revision order and serialized requests');
  const samples = events.filter(event => event.kind === 'surface');
  const saving = samples.filter(event => event.at >= first.at && event.at < second.end);
  assert.ok(saving.length && saving.every(event => event.state[2]), 'Keep the pending change visible through both writes');
  assert.ok(samples.some(event => event.at >= second.end && !event.state[2]), 'Clear after the second write');
}

// Check the untouched input and the bytes read back from disk. A successful
// change to the live model alone does not establish what the file contains.
export function checkPresentationWrite(run, trace, input, output, reference) {
  const saveAs = ['nativeAs', 'as'].includes(run.scenario);
  const large = run.key === 'B300' && ['menu', 'text', 'dense'].includes(run.scenario);
  if (!saveAs && !large && run.scenario !== 'dense') return;
  const saves = trace.requests.filter(item => item.action === 'document.save');
  if (saveAs) checkSaveAs(run, saves);
  if (run.scenario === 'dense') checkConsecutive(saves, trace.events);
  const file = readFileSync(join(output, 'saved.pptx'));
  assert.equal(digest(input), run.source);
  assert.equal(digest(file), run.saved);
  assert.notEqual(run.saved, run.source);
  const before = unzipSync(input), after = unzipSync(file);
  const names = Object.keys(before).sort();
  assert.deepEqual(Object.keys(after).sort(), names, 'Preserve all package members');
  const changed = names.filter(name => Buffer.compare(before[name], after[name]) !== 0);
  assert.equal(changed.length, 1);
  assert.match(changed[0], /^ppt\/slides\/slide\d+\.xml$/u);
  if (large) {
    // The media slide is last. The first visible page uses slide2.xml.
    assert.deepEqual(changed, ['ppt/slides/slide2.xml']);
    assert.equal(names.length - changed.length, 638);
  }
  const result = { changed, unchanged: names.length - 1, slide: digest(after[changed[0]]),
    saves: saves.map(({ status, revision }) => ({ status, revision })) };
  if (reference) {
    const prior = JSON.parse(readFileSync(join(reference, 'result.json'), 'utf8'));
    assert.ok(prior.ok && prior.scenario === run.scenario && prior.source === run.source);
    const artifact = readFileSync(join(reference, 'saved.pptx'));
    assert.equal(digest(artifact), prior.saved);
    if (saveAs) assert.equal(prior.saved, run.saved, 'Save As should be reproducible');
    else assert.equal(digest(unzipSync(artifact)[changed[0]]), result.slide, 'Same action should produce the same slide');
  }
  return result;
}
