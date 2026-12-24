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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from '../document-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory } from './support/native-edits.mjs';

const { read: sample, output, build } = decks('collaboration-changes');
const { createPptxDocumentSession: open } = await runtime();
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const file = 'regressions/xsd-comment-extensions/pptx-comment-change-moniker-owners.pptx';
const original = sample(file);
const sourcePart = 'ppt/changesInfo/comment-owner-changes.xml';
const commentPart = 'ppt/comments/thread1.xml';
writeFileSync(join(output,'source.pptx'),original);
verifyParts('change-attributes',[output,sourcePart],{schemas:false});
const evidence = JSON.parse(readFileSync(join(output,'attributes.json')));

function readDeclarations(session) {
  const text=session.readPart(sourcePart).toString('utf8');
  assert.equal(evidence.sha256, sha(original));
  assert.equal(evidence.owners.length, 19);
  return evidence.owners.map(({ key, witnesses }) => ({ key, observations: witnesses.map(witness => {
    const query = `name=${witness.name} parent=${witness.owner} path=${witness.path}`;
    const result = session.inspectPackage({ section: 'source-attributes', part: sourcePart, query });
    assert.equal(result.total, 1, query);
    const { detail } = result.rows[0];
    assert.deepEqual([detail.part, detail.name, detail.parent, detail.path, detail.value],
      [sourcePart, witness.name, witness.owner, witness.path, witness.value]);
    const lexeme = text.slice(detail.position, detail.end);
    assert.ok(lexeme.endsWith(detail.quote + detail.raw + detail.quote));
    const preceding = text.slice(0, detail.position).split(/\r\n|[\r\n]/u);
    assert.equal(detail.line, preceding.length);
    assert.equal(detail.column, preceding.at(-1).length + 1);
    return { ...detail, lexeme };
  }) }));
}

function verifyChangeOwners(session) {
  const { presentation } = session.ast();
  const { partPath, changeLists: [{ documentChanges: [change] }] } = presentation.changesInfo;
  assert.equal(partPath, sourcePart);
  assert.deepEqual(change.types, ['modSld', 'modMainMaster', 'modCmAuthor']);
  assert.deepEqual([change.metadata.name, change.metadata.userId, change.metadata.createdAt],
    ['Mira Quay', 'mira-quay', '2026-03-18T07:45:00Z']);
  const [slideChange] = change.slideChanges;
  const [masterChange] = change.masterChanges;
  const [layoutChange] = masterChange.slideLayoutChanges;
  assert.deepEqual(slideChange.target, { slideId: '256', creationId: 2104248528 });
  assert.deepEqual(masterChange.target, { masterId: '2147483648', creationId: 2104248529 });
  assert.deepEqual(layoutChange.target, { masterId: '2147483648', masterCreationId: 2104248529,
    slideLayoutId: '2147483654', creationId: 2104248530 });
  const slide = presentation.slides.find(({ id }) => id === slideChange.target.slideId);
  const legacyComment = slide.comments.find(({ authorId, id }) => authorId === '0' && id === '1');
  assert.equal(change.commentAuthorChanges[0].target.authorId, Number(legacyComment.authorId));
  assert.equal(slideChange.comments[0].target.index, Number(legacyComment.id));
  const [current] = slide.modernComments;
  const [modern] = slideChange.modernComments;
  assert.deepEqual(modern.target, { slideId: slide.id, slideCreationId: slideChange.target.creationId, commentId: current.id });
  assert.deepEqual(modern.replies[0].target, { ...modern.target, replyId: current.replies[0].id });
  assert.deepEqual(modern.types, ['modTsk', 'modRxn']);
  assert.deepEqual(modern.replies[0].types, ['modRxn']);
  assert.equal(modern.metadata.name, 'Jun Narrows');
  assert.equal(slideChange.hasExtensions, true);
  return { change, declarations: readDeclarations(session), current, slide };
}

// The companion change-targets suite covers both wrong-slide and wrong-parent rejections.
test('PPTX resolves the current authored legacy and modern change owners and leaves the change log intact after AST save', async () => {
  const sourceEntries = readOoxmlArchive(original);
  const session = open(file, original);
  try {
    const before = verifyChangeOwners(session);
    const schema = await session.validateSchema({});
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    assert.deepEqual(session.save(), original);
    const text = 'Final calibration measurements confirmed beside the dock.';
    applyWithHistory(session,{ kind: 'presentation.updateModernComment', slideId: before.slide.id,
      commentId: before.current.id, replyId: before.current.replies[0].id, text });
    assert.equal(verifyChangeOwners(session).current.replies[0].text, text);
    const saved = session.save();
    const savedParts = readOoxmlArchive(saved);
    assert.deepEqual([...savedParts.keys()].sort(), [...sourceEntries.keys()].sort());
    const changed = [...savedParts.keys()].filter(part => !Buffer.from(savedParts.get(part)).equals(sourceEntries.get(part)));
    assert.deepEqual(changed, [commentPart]);
    assert.equal(session.state().dirty,false);
    assert.deepEqual(session.lastCompilation().changedParts,[commentPart]);
    const savedPath='edited.pptx';
    writeFileSync(join(output,savedPath),saved);
    const fromDisk=readFileSync(join(output,savedPath));
    assert.deepEqual(fromDisk,saved);
    const cold = open(file, fromDisk);
    try {
      const after = verifyChangeOwners(cold);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      assert.equal(after.current.replies[0].text, text);
      assert.deepEqual(after.change, before.change);
      assert.deepEqual(after.declarations, before.declarations);
      writeFileSync(join(output,'collaboration-owner-native.json'),JSON.stringify({build,file,savedPath,
        fixtureSha256:sha(original),savedSha256:sha(saved),sourcePart,changed,
        sourceDeclarations:before.declarations,coldDeclarations:after.declarations,change:after.change},null,2)+'\n');
    } finally { cold.close(); }
  } finally { session.close(); }
});
