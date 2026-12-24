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
const checkFiles = documentCheck('docx', 'text-markers');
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
const reportFile = join(out, 'text-markers.json');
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
const xml = s => strFromU8(unzipSync(s.serialize())[main]);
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

// D011 remains untouched. Insert controlled WordprocessingML in a local
// copy to compare the native units, not just their equal rendered text.
const original = fixture(name);
const raw = unzipSync(original), body = strFromU8(raw[main]);
const bodyEnd = body.slice(body.lastIndexOf('<w:sectPr '));
assert.ok(bodyEnd.startsWith('<w:sectPr '));
const p = (id, text) => '<w:p w14:paraId="0160000' + id + '">' + text + '</w:p>';
const r = text => '<w:r><w:t xml:space="preserve">' + text + '</w:t></w:r>';
const pid = n => 'word:para:0160000' + n;
const paragraph = (s, id = pid(1)) => s.ast().word.blocks.find(b => b.id === id);
const paraXml = (s, n = 1) => xml(s).split('<w:p w14:paraId="0160000' + n + '">')[1].split('</w:p>')[0];
const local = 'docx-05-tracked-changes-comments.docx';
const link = '<w:hyperlink r:id="rIdLocal" w:tooltip="local only">'
  + '<w:r><w:rPr><w:i/></w:rPr><w:t>Li</w:t></w:r>' + r('nk') + '</w:hyperlink>';
function source(label, content, end = false) {
  const entries = { ...raw };
  entries[main] = strToU8(end ? body.replace(bodyEnd, content + bodyEnd) : body.replace('<w:body>', '<w:body>' + content));
  if (content.includes('rIdLocal')) entries[rel] = strToU8(strFromU8(raw[rel]).replace('</Relationships>', '<Relationship Id="rIdLocal" '
    + 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
    + 'Target="' + local + '" TargetMode="External"/></Relationships>'));
  const file = join(out, label + '-source.docx');
  writeFileSync(file, zipSync(entries));
  return session(readFileSync(file));
}
const left = '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">  甲 </w:t><w:tab/>'
  + '<w:t>\u00a0</w:t><w:noBreakHyphen/><w:softHyphen/><w:cr/><w:br w:clear="all"/>'
  + '<w:br w:type="column"/><w:br w:type="page"/><w:t xml:space="preserve">  </w:t></w:r>';
const leftText = '  甲 \t\u00a0\u2011\u00ad\n\n\n\n  ';
const right = '<w:r><w:rPr><w:color w:val="008899"/></w:rPr><w:t xml:space="preserve"> 乙  </w:t></w:r>';
const rightText = ' 乙  ';
const pending = text => '<w:ins w:author="First" w:id="777" w:date="2024-06-01T00:00:00Z">' + r(text) + '</w:ins>';
const priorDeletion = '<w:del w:author="Other" w:id="888"><w:r><w:delText>OLD</w:delText></w:r></w:del>';
const runs = text => [{ text }];
const edit = (startOffset, expectedText, text) => ({
  kind: 'word.editTextSelection', paragraphId: pid(1), startOffset, endOffset: startOffset + expectedText.length, expectedText, text,
});
const markers = block => block.runs.flatMap(a => a.break ? [a.break.source + '/' + a.break.kind + '/' + (a.break.clear ?? '')]
  : a.hyphen ? [a.hyphen.kind] : []);
const expectedMarkers = ['non-breaking', 'optional', 'cr/line/', 'br/line/all', 'br/column/', 'br/page/'];
function preserved(s, id = 1) {
  const native = paraXml(s, id);
  assert.ok(native.includes(left), 'native whitespace, breaks and hyphens stay ordered');
  assert.ok(native.endsWith(right));
  assert.ok(xml(s).endsWith(bodyEnd));
  const block = paragraph(s, pid(id));
  assert.ok(block.text.startsWith(leftText));
  assert.ok(block.text.endsWith(rightText));
  assert.deepEqual(markers(block), expectedMarkers);
  assert.equal(block.runs.at(-1).color, '#008899');
  return { markers: markers(block), nativePrefix: hash(left), nativeSuffix: hash(right) };
}
const direct = source('mixed', p(1, left + r('ab ') + link + r(' cd') + right));
const matched = leftText.length + 1;
assert.equal(paragraph(direct).text, leftText + 'ab Link cd' + rightText);
denied(direct, edit(matched, 'b LInk ', '旧'), 'stale-text', /selection text changed/u);
(await apply(direct, 'through-runs-and-link', edit(matched, 'b Link c', ' 中 '), current => {
  const block = paragraph(current);
  assert.equal(block.text, leftText + 'a 中 d' + rightText);
  assert.equal(block.runs.some(a => a.href), false);
  assert.match(paraXml(current), /<w:t xml:space="preserve"> 中 <\/w:t>/u);
  return { ...preserved(current), text: block.text };
})).close();
const within = source('adjacent', p(1, left + link + right));
const cut = leftText.lastIndexOf('  ') + 1;
(await apply(within, 'split-marker-run-and-link', edit(cut, ' Li', ' 界 '), current => {
  const block = paragraph(current);
  assert.equal(block.text, leftText.slice(0, cut) + ' 界 nk' + rightText);
  assert.deepEqual(markers(block), expectedMarkers);
  assert.equal(block.runs.find(a => a.text === ' 界 ').bold, true);
  assert.equal(block.runs.find(a => a.href === local).text, 'nk');
  assert.ok(paraXml(current).includes(left.replace('>  </w:t>', '> </w:t>')));
  assert.ok(paraXml(current).endsWith(right));
  return { text: block.text, markers: markers(block), link: 'nk' };
})).close();
const column = source('column', p(1, left + right));
const columnAt = leftText.indexOf('\n') + 2;
(await apply(column, 'replace-only-column-break', edit(columnAt, '\n', '栏'), current => {
  const block = paragraph(current), native = paraXml(current);
  assert.equal(block.text, leftText.slice(0, columnAt) + '栏' + leftText.slice(columnAt + 1) + rightText);
  assert.deepEqual(markers(block), expectedMarkers.filter(a => a !== 'br/column/'));
  assert.deepEqual(native.match(/<w:(?:tab|noBreakHyphen|softHyphen|cr|br)\b[^>]*>/gu),
    ['<w:tab/>', '<w:noBreakHyphen/>', '<w:softHyphen/>', '<w:cr/>', '<w:br w:clear="all"/>', '<w:br w:type="page"/>']);
  return { text: block.text, markers: markers(block) };
})).close();
const typed = source('typed', p(1, r('AZ')));
const special = ' 甲\u00a0\u00ad\u2011\t乙\n丙 ';
(await apply(typed, 'type-native-markers', edit(1, '', special), current => {
  const block = paragraph(current);
  assert.equal(block.text, 'A' + special + 'Z');
  assert.deepEqual(markers(block), ['optional', 'non-breaking', 'br/line/']);
  assert.match(paraXml(current), /<w:softHyphen\/><w:noBreakHyphen\/><w:tab\/><w:t xml:space="preserve">乙<\/w:t><w:br\/>/u);
  return { text: block.text, markers: markers(block) };
})).close();
const changeSource = p(1, left + link + r(' / ') + pending('Hello') + priorDeletion + right);
const start = leftText.length + 2;
const range = edit(start, 'nk / He', '改');
const ordinary = source('changes', changeSource);
denied(ordinary, edit(start, 'nk / Hello', '吞掉'), 'whole-pending-change', /object|revision/iu);
denied(ordinary, edit(start + 10, 'OLD', '吞掉'), 'deleted-text', /object|revision/iu);
denied(ordinary, edit(start + 6, 'el', '冒名'), 'split-revision-id', /object|revision/iu);
function keptChanges(s, ins) {
  const native = paraXml(s);
  assert.ok(native.includes(priorDeletion));
  assert.equal(native.match(/w:id="777"/gu).length, 1);
  assert.ok(native.includes('w:author="First" w:id="777" w:date="2024-06-01T00:00:00Z"'));
  assert.ok(native.includes('w:tooltip="local only"'));
  const revised = s.ast().word.revisions.find(a => a.id === '777');
  assert.equal(revised.author, 'First');
  assert.equal(revised.text, ins);
  const linked = paragraph(s).runs.find(a => a.href === local);
  assert.ok(linked.italic);
  assert.equal(linked.text, 'Li');
  return { ...preserved(s), retainedInsertion: ins, deletion: 'OLD', author: revised.author };
}
(await apply(ordinary, 'trim-insertion-from-left', range, current => {
  assert.equal(paragraph(current).text, leftText + 'Li改lloOLD' + rightText);
  assert.equal(current.reviewAst('final').word.blocks[0].text, leftText + 'Li改llo' + rightText);
  assert.ok(paraXml(current).includes(pending('llo')));
  return keptChanges(current, 'llo');
})).close();
const reverse = source('reverse', p(1, left + pending('Hello') + r(' / ') + link + priorDeletion + right));
(await apply(reverse, 'trim-insertion-from-right', edit(leftText.length + 3, 'lo / Li', '保留'), current => {
  const native = paraXml(current);
  assert.equal(paragraph(current).text, leftText + 'Hel保留nkOLD' + rightText);
  assert.ok(native.includes(pending('Hel')) && native.includes(priorDeletion));
  assert.equal(paragraph(current).runs.find(a => a.href === local).text, 'nk');
  return { ...preserved(current), text: paragraph(current).text };
})).close();
const tracked = source('review', changeSource);
const trackedRange = { ...range, kind: 'word.replaceTextAsRevision', expected: range.expectedText, revisionAuthor: 'Second' };
denied(tracked, { ...trackedRange, endOffset: start + 13, expectedText: 'nk / HelloOLD', expected: 'nk / HelloOLD' },
  'cannot-revise-deleted-text', /deleted Word revisions/u);
(await apply(tracked, 'revision-through-link-and-pending', trackedRange, current => {
  const before = current.reviewAst('original').word.blocks[0].text;
  const after = current.reviewAst('final').word.blocks[0].text;
  assert.equal(before, leftText + 'Link / OLD' + rightText);
  assert.equal(after, leftText + 'Li改llo' + rightText);
  const fresh = current.ast().word.revisions.filter(a => a.author === 'Second');
  assert.deepEqual(fresh.filter(a => a.type === 'delete').map(a => a.text), ['nk', ' / ', 'He']);
  assert.deepEqual(fresh.filter(a => a.type === 'insert').map(a => a.text), ['改']);
  return { ...keptChanges(current, 'Hello'), before, after };
})).close();

const secondInsertion = pending('World').replace('"777"', '"779"').replace('"First"', '"Third"');
const dual = source('dual', p(1, left + pending('Hello') + link + secondInsertion + priorDeletion + right));
const twoChanges = 'loLinkWo';
(await apply(dual, 'revision-between-two-pending', {
  ...edit(leftText.length + 3, twoChanges, '换'), kind: 'word.replaceTextAsRevision',
  expected: twoChanges, revisionAuthor: 'Another',
}, current => {
  const native = paraXml(current);
  for (const id of ['777', '779', '888']) assert.equal(native.split('w:id="' + id + '"').length, 2);
  assert.ok(native.includes(priorDeletion));
  const original = current.reviewAst('original').word.blocks[0].text;
  const final = current.reviewAst('final').word.blocks[0].text;
  assert.equal(original, leftText + 'LinkOLD' + rightText);
  assert.equal(final, leftText + 'Hel换rld' + rightText);
  return { ...preserved(current), original, final };
})).close();
const complete = source('complete', changeSource);
const covered = 'nk / Hello';
(await apply(complete, 'revision-over-whole-pending', {
  ...edit(start, covered, '保留作者'), kind: 'word.replaceTextAsRevision', expected: covered, revisionAuthor: 'Second',
}, current => {
  assert.equal(current.reviewAst('original').word.blocks[0].text, leftText + 'Link / OLD' + rightText);
  assert.equal(current.reviewAst('final').word.blocks[0].text, leftText + 'Li保留作者' + rightText);
  return keptChanges(current, 'Hello');
})).close();

// ED-07. Keep the section-ending paragraph distinct from the final
// paragraph and its body-level section definition.
const section = '<w:sectPr><w:type w:val="continuous"/><w:cols w:num="2"/></w:sectPr>';
const props = (align, end = false) => '<w:pPr><w:jc w:val="' + align + '"/>' + (end ? section : '') + '</w:pPr>';
const formatted = p(1, props('center', true) + left + right);
const verifyParas = (s, texts, align, expectedSection, tail = false) => {
  const paragraphs = tail ? s.ast().word.blocks.slice(-texts.length) : s.ast().word.blocks.slice(0, texts.length);
  const ids = paragraphs.map(a => a.id);
  assert.equal(new Set(ids).size, texts.length);
  assert.deepEqual(paragraphs.map(a => a.text), texts);
  assert.equal(ids[0], pid(1));
  const document = xml(s);
  assert.ok(document.endsWith(bodyEnd));
  const sections = [];
  const alignment = ids.map((id, index) => {
    const native = document.split('w14:paraId="' + id.split(':').at(-1) + '"')[1].split('</w:p>')[0];
    if (native.includes(section)) sections.push(index);
    return native.match(/<w:jc w:val="([^"]+)"/u)?.[1];
  });
  assert.deepEqual(alignment, align);
  assert.deepEqual(paragraphs.map(a => a.paragraphFormat.alignment), align);
  const structure = s.ast().word.sections.map(a => [a.startBlockIndex, a.endBlockIndex, a.pageLayout.columns.count]);
  const length = s.ast().word.blocks.length;
  const stop = expectedSection[0] + 1;
  assert.deepEqual(structure, expectedSection.length ? [[0, stop, 2], [stop, length, 1]] : [[0, length, 1]]);
  assert.deepEqual(sections, expectedSection);
  assert.equal(document.split(section).length - 1, expectedSection.length);
  assert.equal(s.ast().word.sections.length, expectedSection.length + 1);
  if (tail) assert.ok(document.slice(0, -bodyEnd.length).endsWith('</w:p>'));
  return { texts, alignment, sections, structure, finalSection: hash(bodyEnd) };
};
const split = source('split', formatted);
const splitHead = await apply(split, 'split-at-start', {
  kind: 'word.splitAtSelection', paragraphId: pid(1), startOffset: 0, endOffset: 0, newParagraphId: pid(2),
}, current => {
  const result = verifyParas(current, ['', leftText + rightText], ['center', 'center'], [1]);
  return { ...result, ...preserved(current, 2) };
});
const joinWithNext = { kind: 'word.joinParagraphs', paragraphId: pid(1), nextParagraphId: pid(2) };
(await apply(splitHead, 'join-after-split', joinWithNext, current => ({
  ...verifyParas(current, [leftText + rightText], ['center'], [0]), ...preserved(current),
}))).close();
const leading = source('leading', p(1, props('right')) + p(2, props('center', true) + left + right));
(await apply(leading, 'join-leading-blank', joinWithNext, current => ({
  ...verifyParas(current, [leftText + rightText], ['center'], [0]), ...preserved(current),
}))).close();
const trailing = source('trailing', p(1, props('center') + left + right) + p(2, props('right')), true);
(await apply(trailing, 'join-final-blank', joinWithNext, current => ({
  ...verifyParas(current, [leftText + rightText], ['center'], [], true), ...preserved(current),
}))).close();
const simple = p(1, props('center', true) + r('AB'));
const paste = { kind: 'word.pasteParagraphs', paragraphId: pid(1), beforeRuns: runs('A'), afterRuns: runs('B'),
  paragraphs: [{ runs: runs('分\t行') }, { runs: [], paragraphFormat: { alignment: 'right' } }, { runs: runs('末\n尾') }] };
const pasted = ['A分\t行', '', '末\n尾B'];
const classic = source('classic', simple);
(await apply(classic, 'paste-lines', paste, current =>
  verifyParas(current, pasted, ['center', 'right', 'center'], [2]))).close();
const multiple = source('multi-selection', p(1, props('left') + r('A头')) + p(2, props('center', true) + r('尾B')));
const replaceTwo = { ...paste, removeParagraphIds: [pid(2)] };
(await apply(multiple, 'replace-last-section-mark', replaceTwo, current =>
  verifyParas(current, pasted, ['left', 'right', 'center'], [2]))).close();
const cross = source('cross-section', simple + p(2, props('left') + r('AB')));
denied(cross, replaceTwo, 'cannot-drop-intermediate-section', /section break/u);
denied(cross, joinWithNext, 'cannot-join-sections', /same section/u);
cross.close();
const generic = { kind: paste.kind, paragraphId: pid(1), startOffset: 1, endOffset: 1,
  fragment: { paragraphs: paste.paragraphs.map(({ runs }) => ({ runs })), marks: [], tables: [], images: [] } };
const rich = source('rich', simple);
(await apply(rich, 'paste-rich-at-section', generic, current =>
  verifyParas(current, pasted, ['center', 'center', 'center'], [2]))).close();
const last = source('last', p(1, props('right') + r('AB')), true);
(await apply(last, 'paste-rich-at-body-end', generic, current =>
  verifyParas(current, pasted, ['right', 'right', 'right'], [], true))).close();

for (const kind of ['ins', 'del']) {
  const mark = '<w:pPr><w:rPr><w:' + kind + ' w:author="First" w:id="777"/></w:rPr></w:pPr>';
  const pendingMark = source('mark-' + kind, p(1, mark) + p(2, r('B')));
  denied(pendingMark, joinWithNext, 'join-mark-' + kind, /paragraph mark revisions/u);
  denied(pendingMark, { kind: 'word.splitAtSelection', paragraphId: pid(1), startOffset: 0, endOffset: 0, newParagraphId: pid(3) },
    'split-mark-' + kind, /paragraph mark revisions/u);
  denied(pendingMark, { ...paste, beforeRuns: [], afterRuns: [] }, 'paste-mark-' + kind, /paragraph mark revisions/u);
  pendingMark.close();
}
const pendingTarget = source('pending-target', p(1, r('A')) + p(2, pending('B')));
denied(pendingTarget, replaceTwo, 'pending-removed-paragraph', /Word revisions/u);
pendingTarget.close();

assert.equal(hash(readFileSync(join(fixtures, name))), report.sources[name]);
assert.equal(buildId(), report.build);
report.verified = ['WM-04', 'ED-07'];
dump();
console.log(report.verified.join(', '), report.cases.length, 'writes,', report.refused.length, 'guarded');
