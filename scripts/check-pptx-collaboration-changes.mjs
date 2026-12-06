import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = process.argv[3] && resolve(process.argv[3]);
const evidence = process.argv[4] && JSON.parse(readFileSync(process.argv[4], 'utf8'));
const load = (pack, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pack, 'dist', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { readOoxmlArchive, writeOoxmlArchive, writeArchiveText } = await load('document', 'opc/opc/package.js');
const { decodeOoxmlXmlSource } = await load('document', 'opc/ooxml/xmlAst.js');
const file = join(fixtures, 'regressions/xsd-comment-extensions/pptx-comment-change-moniker-owners.pptx');
const original = readFileSync(file);
const sourcePart = 'ppt/changesInfo/comment-owner-changes.xml';
const commentPart = 'ppt/comments/thread1.xml';
const sha = bytes => createHash('sha256').update(bytes).digest('hex');

function readDeclarations(session) {
  if (!evidence) return [];
  assert.equal(evidence.sha256, sha(original));
  assert.equal(evidence.validatedDeclarations.length, 19);
  return evidence.validatedDeclarations.map(({ key, witnesses }) => ({ key, observations: witnesses.map(witness => {
    const query = `name=${witness.name} parent=${witness.owner} path=${witness.path}`;
    const result = session.inspectPackage({ section: 'source-attributes', part: sourcePart, query });
    assert.equal(result.total, 1, query);
    const { detail } = result.rows[0];
    assert.deepEqual([detail.part, detail.name, detail.parent, detail.path, detail.value],
      [sourcePart, witness.name, witness.owner, witness.path, witness.value]);
    const text = decodeOoxmlXmlSource(session.readPart(sourcePart));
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

test('PPTX resolves the current authored legacy and modern change owners and leaves the change log intact after AST save', async () => {
  const sourceEntries = readOoxmlArchive(original);
  const session = createPptxDocumentSession(file, original);
  try {
    const before = verifyChangeOwners(session);
    const schema = await session.validateSchema({});
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    assert.deepEqual(session.save(), original);
    const text = 'Final calibration measurements confirmed beside the dock.';
    const edited = session.apply({ kind: 'presentation.updateModernComment', slideId: before.slide.id,
      commentId: before.current.id, replyId: before.current.replies[0].id, text });
    assert.equal(edited.changed, true);
    assert.equal(session.state().legacyFallbackCount, 0);
    assert.equal(verifyChangeOwners(session).current.replies[0].text, text);
    const saved = session.save();
    const savedParts = readOoxmlArchive(saved);
    assert.deepEqual([...savedParts.keys()].sort(), [...sourceEntries.keys()].sort());
    const changed = [...savedParts.keys()].filter(part => !Buffer.from(savedParts.get(part)).equals(sourceEntries.get(part)));
    assert.deepEqual(changed, [commentPart]);
    const cold = createPptxDocumentSession(file, saved);
    try {
      const after = verifyChangeOwners(cold);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      assert.equal(after.current.replies[0].text, text);
      assert.deepEqual(after.change, before.change);
      assert.deepEqual(after.declarations, before.declarations);
      if (output) {
        mkdirSync(output, { recursive: true });
        const savedPath = join(output, basename(file));
        writeFileSync(savedPath, saved);
        writeFileSync(join(output, 'collaboration-owner-native.json'), JSON.stringify({ file, savedPath,
          fixtureSha256: sha(original), savedSha256: sha(saved), sourcePart, changed,
          treeLockSha256: sha(readFileSync(join(tree, 'tree-lock.json'))),
          sourceDeclarations: before.declarations, coldDeclarations: after.declarations, change: after.change }, null, 2) + '\n');
      }
    } finally { cold.close(); }
  } finally { session.close(); }
});

test('PPTX rejects modern change monikers referring to a different slide or parent comment', () => {
  function corrupt(pattern, from, to, message) {
    const parts = readOoxmlArchive(original);
    const markup = decodeOoxmlXmlSource(parts.get(sourcePart));
    const changed = markup.replace(pattern, match => match.replace(from, to));
    assert.notEqual(changed, markup);
    writeArchiveText(parts, sourcePart, changed);
    assert.throws(() => createPptxDocumentSession(file, writeOoxmlArchive(parts)), message);
  }
  corrupt(/<pc2:cmMkLst>[\s\S]*?<\/pc2:cmMkLst>/u, 'sldId="256"', 'sldId="257"', /does not match its parent/u);
  corrupt(/<pc2:cmRplyMkLst>[\s\S]*?<\/pc2:cmRplyMkLst>/u, 'AA182}', 'AA183}', /does not match its parent comment/u);
});
