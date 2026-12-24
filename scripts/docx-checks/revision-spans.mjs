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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'revision-spans');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtures = checkFiles.fixtures;
const out = checkFiles.output;
mkdirSync(out, { recursive: true });
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const report = { build: buildId(), sources: {}, cases: [], refused: [] };
const reportFile = join(out, 'revision-spans.json');
const dump = () => writeFileSync(reportFile, JSON.stringify(report, null, 2) + '\n');
const main = 'word/document.xml', rel = 'word/_rels/document.xml.rels';
const name = 'docx-04-multilingual-formatting.docx';
const session = (bytes, file = name) => open(file, Buffer.from(bytes), { clock: { now: () => new Date('2026-12-16T05:00:00Z') } });
function fixture(file) {
  const bytes = readFileSync(join(fixtures, file));
  report.sources[file] = hash(bytes);
  writeFileSync(join(out, file), bytes);
  return readFileSync(join(out, file));
}
function denied(s, command, label, reason) {
  const old = s.ast(), state = s.state(), bytes = s.serialize();
  assert.throws(() => s.apply(command), reason);
  assert.equal(s.ast(), old);
  assert.deepEqual(s.state(), state);
  assert.deepEqual(s.serialize(), bytes);
  report.refused.push({ label, untouched: hash(bytes) });
}
const issues = async s => (await s.validateSchema()).issues.map(i => i.xpath).sort();
const xml = s => strFromU8(unzipSync(s.save())[main]);
const revisions = s => s.read({ scope: 'revisions', limit: 100 }).word.items;
const all = (s, resolution) => ({ kind: 'word.resolveRevisions', resolution,
  scope: { ids: revisions(s).filter(r => r.type !== 'move-to' || !r.pairedRevisionId).map(r => r.id) } });
async function apply(s, label, command, verify, parts = [main]) {
  const original = s.ast(), input = s.serialize(), prior = await issues(s);
  const receipt = s.apply(command), current = s.ast();
  assert.equal(receipt.changed, true);
  const values = verify(s);
  assert.ok(s.undo());
  assert.equal(s.ast(), original);
  assert.deepEqual(s.serialize(), input);
  assert.ok(s.redo());
  assert.equal(s.ast(), current);
  assert.deepEqual(verify(s), values);
  const bytes = s.save(), a = unzipSync(input), b = unzipSync(bytes);
  const changed = [...new Set([...Object.keys(a), ...Object.keys(b)])]
    .filter(k => !a[k] || !b[k] || hash(a[k]) !== hash(b[k])).sort();
  assert.deepEqual(changed, [...parts].sort());
  const file = join(out, label + '.docx');
  writeFileSync(file, bytes);
  s.close();
  const cold = session(readFileSync(file), label + '.docx');
  assert.deepEqual(verify(cold), values);
  const schema = await issues(cold), remaining = [...prior];
  for (const issue of schema) {
    assert.ok(remaining.includes(issue), 'new schema issue ' + issue);
    remaining.splice(remaining.indexOf(issue), 1);
  }
  assert.deepEqual(cold.save(), bytes);
  report.cases.push({ label, kind: command.kind, changed, values, input: hash(input), saved: hash(bytes),
    schema, prior, undo: true, redo: true, reopen: true });
  dump();
  console.log(label, 'OK');
  return cold;
}

// Preserve two partial links, remove a whole link, and span two paragraph
// marks. A real relationship points to a sibling fixture, never fetched.
const raw = unzipSync(fixture(name));
assert.ok(report.sources[name].startsWith('629a721c6698'));
const r = (text, props = '') => '<w:r>' + (props ? '<w:rPr>' + props + '</w:rPr>' : '') + '<w:t>' + text + '</w:t></w:r>';
const l = text => '<w:hyperlink r:id="rIdLocal">' + r(text, '<w:b/>') + '</w:hyperlink>';
const content = [
  r('Before') + '<w:bookmarkStart w:id="183" w:name="ReviewSpan"/>' + l('KeepAlpha') + r('Tail'),
  r('Middle') + l('Whole'),
  r('Other') + l('BetaKept') + '<w:bookmarkEnd w:id="183"/>' + r('After'),
].map((t, i) => '<w:p w14:paraId="0040000' + i + '">' + t + '</w:p>').join('');
raw[main] = strToU8(strFromU8(raw[main]).replace('<w:body>', '<w:body>' + content));
raw[rel] = strToU8(strFromU8(raw[rel]).replace('</Relationships>', '<Relationship Id="rIdLocal" '
  + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
  + 'Target="docx-05-tracked-changes-comments.docx" TargetMode="External"/></Relationships>'));
const input = zipSync(raw);
writeFileSync(join(out, 'revision-source.docx'), input);
let s = session(input);
const [first, middle, last] = s.ast().word.blocks;
const before = [first.text, middle.text, last.text];
const selected = { kind: 'word.replaceTextAsRevision', paragraphId: first.id, endParagraphId: last.id,
  startOffset: 10, endOffset: 9, expected: 'AlphaTail\nMiddleWhole\nOtherBeta', text: 'Revised', revisionAuthor: 'Local review' };
const finalText = 'BeforeKeepRevisedKeptAfter';
const links = word => word.blocks.flatMap(block => (block.runs ?? []).filter(run => run.href)
  .map(run => [run.text, run.bold, run.href]));
const local = 'docx-05-tracked-changes-comments.docx';
const originalLinks = ['KeepAlpha', 'Whole', 'BetaKept'];
const finalLinks = ['Keep', 'Kept'];
const linkText = word => {
  const found = links(word);
  assert.ok(found.every(([, bold, href]) => bold && href === local));
  return found.map(([value]) => value).join('');
};
assert.equal(linkText(s.ast().word), originalLinks.join(''));
denied(s, { ...selected, expected: 'stale' }, 'stale-selection', /选区文字/u);
denied(s, { ...selected, endParagraphId: 'word:para:DEADBEEF' }, 'missing-end', /revision range/u);
denied(s, { ...selected, paragraphId: last.id, endParagraphId: first.id }, 'reverse-range', /revision range/u);
const combined = s.ast().word.blocks.find(b => b.text?.includes('A\u0301'));
assert.ok(combined);
denied(s, { ...selected, endParagraphId: combined.id, endOffset: combined.text.indexOf('A\u0301') + 1 },
  'split-final-grapheme', /grapheme/u);
s = await apply(s, 'cross-linked', selected, current => {
  const entries = revisions(current);
  assert.equal(new Set(entries.map(r => r.id)).size, entries.length);
  assert.ok(entries.every(r => r.author === selected.revisionAuthor && Date.parse(r.date) === Date.parse('2026-12-16T05:00:00Z')));
  assert.deepEqual(entries.filter(r => r.type === 'insert').map(r => r.text), ['Revised']);
  assert.equal(entries.filter(r => r.type === 'paragraph-delete').length, 2);
  assert.equal(entries.filter(r => r.type === 'delete').map(r => r.text).join(''), selected.expected.replaceAll('\n', ''));
  const original = current.reviewAst('original').word, final = current.reviewAst('final').word;
  assert.deepEqual(original.blocks.slice(0, 3).map(p => p.text), before);
  assert.equal(final.blocks[0].text, finalText);
  assert.equal(linkText(original), originalLinks.join(''));
  assert.equal(linkText(final), finalLinks.join(''));
  assert.equal(final.bookmarks.find(b => b.name === 'ReviewSpan').endParagraphId, first.id);
  assert.equal(original.bookmarks.find(b => b.name === 'ReviewSpan').endParagraphId, last.id);
  assert.equal((xml(current).match(/<w:hyperlink\b/gu) ?? []).length, 3);
  return { before, after: final.blocks[0].text, ids: entries.map(r => [r.id, r.type, r.text, r.author, r.date]) };
});
const marked = s.save();
s.close();
for (const action of ['accept', 'reject']) {
  const next = session(marked);
  const result = await apply(next, 'cross-' + action, all(next, action), current => {
    const word = current.ast().word, accept = action === 'accept';
    assert.equal(revisions(current).length, 0);
    const texts = word.blocks.slice(0, accept ? 1 : 3).map(p => p.text);
    assert.deepEqual(texts, accept ? [finalText] : before);
    assert.equal(linkText(word), (accept ? finalLinks : originalLinks).join(''));
    assert.equal((xml(current).match(/<w:hyperlink\b/gu) ?? []).length, accept ? 2 : 3);
    const bookmark = word.bookmarks.find(b => b.name === 'ReviewSpan');
    assert.equal(bookmark.startParagraphId, first.id);
    assert.equal(bookmark.endParagraphId, accept ? first.id : last.id);
    return { texts, links: linkText(word), range: [bookmark.startOffset, bookmark.endOffset] };
  });
  result.close();
}

const inside = await apply(session(input), 'inside-link', { ...selected, endParagraphId: undefined,
  startOffset: 8, endOffset: 11, expected: 'epA', text: 'NEW' }, current => {
  const original = current.reviewAst('original').word, final = current.reviewAst('final').word;
  assert.equal(linkText(original), originalLinks.join(''));
  assert.equal(linkText(final), 'KeNEWlphaWholeBetaKept');
  assert.equal((xml(current).match(/<w:hyperlink\b/gu) ?? []).length, 3);
  return { original: linkText(original), final: linkText(final) };
});
inside.close();
const file25 = 'docx-25-relief-valve-review.docx';
const mixed = fixture(file25);
const note = word => word.comments.map(c => [c.id, c.startParagraphId, c.startOffset, c.endParagraphId, c.endOffset, c.author]);
const ids = current => revisions(current).map(r => r.id);
const names = word => word.blocks.find(b => b.type === 'table').rows.map(row => row.cells[0].blocks[0].text);
const scope = (start, end) => ({ range: { start: { paragraphId: start.id, offset: 0 }, end: { paragraphId: end.id, offset: 0 } } });
// The production D036 pair are adjacent. In the second copy, add a
// second reviewer inside 411 so that two ranges completely overlap.
const overlapPackage = unzipSync(mixed);
overlapPackage[main] = strToU8(strFromU8(overlapPackage[main]).replace(
  /(<w:ins w:id="411"[^>]*>)([\s\S]*?)(<\/w:ins>)/u,
  '$1<w:ins w:id="499" w:author="Nested reviewer" w:date="2026-05-18T13:33:00Z">$2</w:ins>$3'));
const mixedOverlap = zipSync(overlapPackage);
writeFileSync(join(out, 'mixed-overlap.docx'), mixedOverlap);
for (const [type, bytes] of [['adjacent', mixed], ['overlap', mixedOverlap]]) for (const resolution of ['accept', 'reject']) {
  const current = session(bytes, file25), source = current.ast().word, p = source.blocks[4];
  const expected = resolution === 'accept' ? 'Midday window 11:45' : 'Dawn window 06:10';
  const full = 'The transfer opens at ' + expected + ' after the upstream gauge settles.';
  const target = revisions(current).filter(r => r.paragraphId === p.id).map(r => r.id);
  assert.deepEqual(target, type === 'adjacent' ? ['410', '411'] : ['410', '411', '499']);
  const left = revisions(current).filter(r => !target.includes(r.id));
  const point = offset => ({ paragraphId: p.id, offset });
  const early = point(p.text.indexOf('Dawn') + 1), late = point(p.text.indexOf('11:45') + 4);
  const range = resolution === 'accept' ? { start: early, end: late } : { start: late, end: early };
  const read = (s, mode) => {
    const word = s.reviewAst(mode).word;
    return { text: word.blocks.find(b => b.id === p.id).text, table: names(word) };
  };
  const original = read(current, 'original'), final = read(current, 'final');
  assert.match(original.text, /Dawn window 06:10/);
  assert.match(final.text, /Midday window 11:45/);
  assert.notDeepEqual(original.table, final.table);
  const done = await apply(current, 'mixed-' + type + '-' + resolution, {
    kind: 'word.resolveRevisions', resolution, scope: { range },
  }, next => {
    assert.deepEqual(revisions(next), left);
    assert.deepEqual(note(next.ast().word), note(source));
    const after = { original: read(next, 'original'), final: read(next, 'final') };
    assert.deepEqual(after, { original: { ...original, text: full }, final: { ...final, text: full } });
    return { target, remaining: ids(next), range, ...after, comment: note(source) };
  });
  done.close();
}
for (const mode of ['range', 'accept', 'reject']) {
  const current = session(mixed, file25);
  const original = current.ast().word, paragraphs = original.blocks;
  const range = scope(paragraphs[6], paragraphs[16]);
  const command = mode === 'range' ? { kind: 'word.resolveRevisions', resolution: 'accept', scope: range } : all(current, mode);
  const expected = mode === 'range' ? ['410', '411', '415', '417'] : [];
  const left = revisions(current).filter(r => expected.includes(r.id));
  const result = await apply(current, 'structure-' + mode, command, next => {
    const word = next.ast().word, texts = word.blocks.map(p => p.text);
    assert.deepEqual(ids(next), expected);
    assert.deepEqual(revisions(next), left);
    assert.deepEqual(note(word), note(original));
    const keepNew = mode !== 'reject';
    assert.equal(texts.includes('Joined instruction begins and ends at the isolation seal.'), keepNew);
    assert.equal(texts.includes('Route instruction begins and ends beside the status lamp.'), !keepNew);
    assert.deepEqual(names(word), ['Verification point', 'Inlet pressure', keepNew ? 'Added downstream inspection' : 'Retired bypass entry', 'Seal record']);
    if (mode !== 'range') {
      assert.equal(texts[4].includes('Dawn window 06:10'), !keepNew);
      assert.equal(texts[4].includes('Midday window 11:45'), keepNew);
    }
    return { revisions: ids(next), comment: note(word), rows: names(word), joined: texts[6], route: texts.find(t => t?.startsWith('Route instruction')) };
  });
  result.close();
}
const file44 = 'docx-44-gate-station-change-register.docx';
const formats = fixture(file44);
for (const mode of ['accept', 'reject']) {
  const current = session(formats, file44);
  const result = await apply(current, 'formats-' + mode, all(current, mode), next => {
    const word = next.ast().word, table = word.blocks.find(b => b.type === 'table');
    const styles = [word.blocks[2].runs[0].color, word.blocks[3].paragraphFormat.alignment,
      table.alignment, table.rows[0].height, table.rows[0].cells[0].shading.fill];
    assert.deepEqual(styles, mode === 'accept' ? ['#216850','center','center',39,'#C2E1DA'] : ['#8A263E','right','left',24,'#E8CBD2']);
    assert.equal(ids(next).length, 0);
    return styles;
  });
  result.close();
}

const file05 = 'docx-05-tracked-changes-comments.docx';
const review = fixture(file05);
for (const [id, resolution, kept, text] of [['10','accept','11','报告已记录 复核通过'], ['11','reject','10','报告已记录 未复核']]) {
  const current = session(review, file05), comment = note(current.ast().word);
  const left = revisions(current).filter(r => r.id === kept);
  assert.equal(left.length, 1);
  assert.equal(left[0].locations.length, 1);
  const remaining = [{ ...left[0], locations: [{ ...left[0].locations[0],
    startOffset: text.indexOf(left[0].text), endOffset: text.length }] }];
  const done = await apply(current, 'single-base-' + id, {
    kind: 'word.resolveRevision', revisionId: id, resolution,
  }, next => {
    assert.deepEqual(revisions(next), remaining);
    assert.deepEqual(note(next.ast().word), comment);
    assert.equal(next.ast().word.blocks[4].text, text);
    return { id, resolution, text, remaining: revisions(next), comment };
  });
  done.close();
}
const q = session(review, file05);
const anchor = note(q.ast().word), heading = q.ast().word.blocks[0];
const where = heading.id, initial = heading.text, at = initial.length;
const relevant = source => revisions(source).filter(r => r.paragraphId === where);
const described = source => relevant(source).map(r => [r.id, r.author, r.type, r.text]);
const append = (source, text, author) => ({ kind: 'word.setParagraph', paragraphId: where,
  runs: [{ text: source.ast().word.blocks[0].text + text }], revisionAuthor: author });
q.apply({ kind: 'word.setTrackChanges', enabled: true });
q.apply(append(q, '甲', 'Lian'));
const firstId = relevant(q)[0].id;
const author1 = [firstId, 'Lian', 'insert', '甲乙'];
const grouped = await apply(q, 'same-author', {
  ...append(q, '乙', 'Lian'), runs: [{ text: initial + '甲' }, { text: '乙', color: '#925A16' }],
}, current => {
  assert.deepEqual(described(current), [author1]);
  assert.equal(current.ast().word.blocks[0].runs.find(r => r.text === '乙').color, '#925A16');
  assert.equal(current.reviewAst('original').word.blocks[0].text, initial);
  assert.equal(current.reviewAst('final').word.blocks[0].text, initial + '甲乙');
  assert.deepEqual(note(current.ast().word), anchor);
  return described(current);
});
const groupBytes = grouped.save();
const separated = session(groupBytes);
separated.apply(append(separated, '丙', 'Lian'));
assert.equal(relevant(separated).length, 2, 'a reopened author does not absorb an older change');
separated.save();
separated.apply({ ...append(separated, '戊', 'Lian'), adjacentInsertionId: relevant(separated).at(-1).id });
assert.equal(relevant(separated).length, 3, 'a saved change cannot be joined by a forged id');
assert.ok(separated.undo());
separated.apply(append(separated, '己', 'Lian'));
assert.equal(relevant(separated).length, 3, 'history navigation ends the original typing sequence');
report.fences = { reopen: true, save: true, undo: true };
separated.close();
grouped.apply(append(grouped, '丙', 'Mokrew Agent'));
grouped.apply(append(grouped, '丁', 'Lian'));
const individual = described(grouped);
assert.deepEqual(individual.map(r => r.slice(1)), [author1.slice(1), ['Mokrew Agent','insert','丙'], ['Lian','insert','丁']]);
denied(grouped, { ...append(grouped, '', 'Mokrew Agent'), runs: [{ text: initial + '改' }] }, 'overwrite-pending', /unresolved revisions/u);
const revised = await apply(grouped, 'nested-replacement', {
  kind: 'word.replaceTextAsRevision', paragraphId: where, startOffset: at+1, endOffset: at+2,
  expected: '乙', text: '复', revisionAuthor: 'Second review',
}, current => {
  const entries = described(current);
  assert.deepEqual(entries.filter(r => r[1] === 'Second review').map(r => r.slice(2)), [['delete','乙'], ['insert','复']]);
  assert.equal(entries.length, 5);
  assert.equal(entries.find(r => r[0] === firstId)[3], '甲乙复', 'nested summary follows markup order');
  assert.equal(current.reviewAst('original').word.blocks[0].text, initial);
  assert.equal(current.reviewAst('final').word.blocks[0].text, initial + '甲复丙丁');
  assert.deepEqual(note(current.ast().word), anchor);
  return entries;
});
const nested = revised.save();
const child = relevant(revised).find(r => r.author === 'Second review' && r.type === 'delete');
const inner = await apply(session(nested), 'nested-child', {
  kind: 'word.resolveRevision', resolution: 'accept', revisionId: child.id,
}, current => {
  const entries = described(current);
  assert.equal(entries.length, 4);
  assert.ok(!ids(current).includes(child.id));
  assert.equal(entries.find(row => row[0] === firstId)[3], '甲复');
  assert.deepEqual(entries.filter(row => row[1] === 'Second review').map(row => row.slice(2)), [['insert', '复']]);
  assert.equal(current.reviewAst('original').word.blocks[0].text, initial);
  assert.equal(current.reviewAst('final').word.blocks[0].text, initial + '甲复丙丁');
  assert.deepEqual(note(current.ast().word), anchor);
  return entries;
});
inner.close();
const overlap = await apply(session(nested), 'nested-overlap', {
  kind: 'word.resolveRevisions', resolution: 'accept',
  scope: { range: { start: { paragraphId: where, offset: at+1 }, end: { paragraphId: where, offset: at+3 } } },
}, current => {
  assert.deepEqual(described(current), individual.slice(1));
  assert.equal(current.reviewAst('original').word.blocks[0].text, initial + '甲复');
  assert.equal(current.reviewAst('final').word.blocks[0].text, initial + '甲复丙丁');
  assert.deepEqual(note(current.ast().word), anchor);
  return described(current);
});
overlap.close();
revised.close();
for (const mode of ['single', 'reject-parent', 'reject', 'accept']) {
  const current = session(nested);
  const command = mode === 'single' ? { kind: 'word.resolveRevision', resolution: 'accept', revisionId: individual[1][0] }
    : mode === 'reject-parent' ? { kind: 'word.resolveRevision', resolution: 'reject', revisionId: firstId } : all(current, mode);
  const result = await apply(current, 'nested-' + mode, command, next => {
    const word = next.ast().word;
    const markup = word.blocks[0].text;
    assert.deepEqual(note(word), anchor);
    const expected = { single: '甲乙复丙丁', 'reject-parent': '丙丁', reject: '', accept: '甲复丙丁' }[mode];
    assert.equal(markup, initial + expected);
    if (mode === 'single') {
      assert.equal(relevant(next).length, 4);
      assert.ok(!ids(next).includes(individual[1][0]));
      assert.equal(next.reviewAst('original').word.blocks[0].text, initial + '丙');
    } else if (mode === 'reject-parent') {
      assert.deepEqual(described(next), individual.slice(1));
    } else assert.deepEqual(ids(next), []);
    return { markup, entries: described(next), comment: note(word) };
  });
  result.close();
}
for (const [file, sha] of Object.entries(report.sources)) assert.equal(hash(readFileSync(join(fixtures, file))), sha);
assert.equal(buildId(), report.build);
dump();
