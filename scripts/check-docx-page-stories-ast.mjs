import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { parseOoxmlPackageModel } from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/packageModel.js';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { createDocxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import {
  relayPageStoryCommands, relayPageStoryFixture, relayPageStoryText,
  revisedTidalHeader, storyEdit, strictPageStoryCommands, strictPageStoryFixture, strictPageStoryText, tidalPageStoryFixture,
} from './docx-page-story-cases.mjs';

const fixtureRoot = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const fixture = name => join(fixtureRoot, '__echoink_document_fixtures__', 'docx', name);
const read = name => readFileSync(fixture(name));
const batch = commands => ({ kind: 'document.batch', commands });
const variant = (section, story, type = 'default') => section[story + 's'].find(value => value.type === type);
const part = (snapshot, path) => snapshot.xmlParts.find(value => value.path === path);
const root = value => value.tree.children.find(node => node.kind === 'element');
const xml = (archive, path) => Buffer.from(archive[path]).toString('utf8');
const partBytes = (archive, name) => Buffer.from(archive[name]);
const strictWord = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const strictRelationship = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const wordContentType = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

function save(name, buffer) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), buffer);
}

function compileSnapshot(snapshot, input, expected) {
  const resources = new Map(Object.entries(unzipSync(input)));
  const result = compileDocxArchive(snapshot, resources);
  assert.deepEqual(unzipSync(result), unzipSync(expected));
  return result;
}

function assertArchive(buffer, main, roles, family) {
  const archive = unzipSync(buffer);
  const entries = new Map(Object.entries(archive));
  const model = parseOoxmlPackageModel(entries);
  const bySource = source => model.relationshipSets.find(set => set.sourcePart === source)?.relationships ?? [];
  const mainRelationship = bySource('').find(rel => rel.type.endsWith('/officeDocument'));
  assert.equal(mainRelationship?.resolvedTarget, main);
  assert.equal(mainRelationship.targetMode, 'Internal');
  assert.equal(model.contentTypes.overrides['/' + main], wordContentType + '.document.main+xml');
  const relationshipNamespace = family === 'strict'
    ? strictRelationship : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  assert.equal(mainRelationship.type, relationshipNamespace + '/officeDocument');
  for (const [path, role] of roles) {
    assert.equal(model.contentTypes.overrides['/' + path], wordContentType + '.' + role + '+xml');
    assert.ok(bySource(main).some(rel => rel.type === relationshipNamespace + '/' + role && rel.resolvedTarget === path));
  }
  for (const set of model.relationshipSets) {
    for (const relation of set.relationships) {
      if (relation.targetMode === 'Internal') assert.ok(entries.has(relation.resolvedTarget), relation.resolvedTarget);
    }
  }
  return { archive, bySource };
}

function assertRelay(word) {
  const [first, second] = word.sections;
  assert.equal(word.evenAndOddHeaders, true);
  assert.equal(first.differentFirstPage, false);
  assert.equal(second.differentFirstPage, true);
  assert.equal(second.pageLayout.pageNumberStart, 20);
  assert.equal(variant(second, 'header').inherited, true);
  assert.equal(variant(second, 'header').partPath, variant(first, 'header').partPath);
  assert.equal(variant(second, 'header', 'first').textParagraphs[0][0], relayPageStoryText.first);
  const originalFooter = variant(first, 'footer');
  const localFooter = variant(second, 'footer');
  assert.equal(localFooter.inherited, false);
  assert.notEqual(localFooter.partPath, originalFooter.partPath);
  assert.equal(localFooter.textParagraphs[0][0], relayPageStoryText.footer);
  assert.equal(originalFooter.textParagraphs[0][0], 'Service records · ');
  const evenFooter = variant(second, 'footer', 'even');
  assert.equal(evenFooter.textParagraphs[0][0], relayPageStoryText.even);
  assert.equal(evenFooter.pageNumber, 'page');
  return [
    [variant(second, 'header', 'first').partPath, 'header'],
    [localFooter.partPath, 'footer'],
    [evenFooter.partPath, 'footer'],
    ['word/settings.xml', 'settings'],
  ];
}

test('DOCX relay cabinet page Stories share one native AST transaction and reopen with valid relationships', async () => {
  const input = read(relayPageStoryFixture);
  const original = unzipSync(input);
  const session = createDocxDocumentSession(relayPageStoryFixture, input);
  const before = session.ast();
  const baselineSchema = await session.validateSchema();
  const sectionId = before.word.sections[1].id;
  assert.equal(before.word.evenAndOddHeaders, false);
  assert.equal(variant(before.word.sections[1], 'footer').inherited, true);
  const fork = storyEdit(sectionId, 'independent', { story: 'footer', type: 'default' });
  assert.ok(session.apply(fork).changed);
  const forked = session.ast();
  const forkedFooter = variant(forked.word.sections[1], 'footer');
  assert.equal(forkedFooter.inherited, false);
  assert.strictEqual(part(forked, forkedFooter.partPath).tree, part(before, 'word/footer1.xml').tree);
  const footerStories = session.preview().word.stories.filter(story => story.kind === 'footer');
  assert.equal(footerStories.find(story => story.partPath === 'word/footer1.xml').id, 'word:story:footer:word/footer1.xml');
  assert.notEqual(footerStories.find(story => story.partPath === forkedFooter.partPath).id, 'word:story:footer:word/footer1.xml');
  assert.deepEqual(session.readPart(forkedFooter.partPath), partBytes(original, 'word/footer1.xml'));
  assert.ok(session.undo());
  assert.strictEqual(session.ast(), before);
  assert.throws(() => session.apply(batch([
    ...relayPageStoryCommands(sectionId),
    storyEdit(sectionId, 'setText', { story: 'header', type: 'first', paragraph: 99, slot: 0, text: 'invalid' }),
  ])), /paragraph was not found/u);
  assert.strictEqual(session.ast(), before);
  assert.equal(session.state().revision, 0);
  assert.deepEqual(session.serialize(), input);

  const receipt = session.apply(batch(relayPageStoryCommands(sectionId)));
  const after = session.ast();
  const roles = assertRelay(after.word);
  assertRelay(session.preview().word);
  assert.equal(receipt.revision, 1);
  assert.ok(receipt.changedNodeIds.includes(after.word.sections[1].meta.nodeId));
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.deepEqual([...receipt.changedParts].sort(), [
    '[Content_Types].xml', 'word/_rels/document.xml.rels', 'word/_rels/footer2.xml.rels',
    'word/document.xml', 'word/footer2.xml', 'word/footer3.xml', 'word/header3.xml', 'word/settings.xml',
  ].sort());
  for (const [path, role] of roles) {
    const changed = part(after, path);
    assert.ok(Object.isFrozen(changed.tree.children), path);
    assert.equal(changed.modified, true, path);
    assert.equal(after.container.parts.find(item => item.path === path).contentType, wordContentType + '.' + role + '+xml');
    assert.equal(root(changed).name.localName, { footer: 'ftr', header: 'hdr', settings: 'settings' }[role]);
  }
  assert.strictEqual(part(after, 'word/footer1.xml'), part(before, 'word/footer1.xml'));
  assert.strictEqual(part(after, 'word/header1.xml'), part(before, 'word/header1.xml'));
  assert.strictEqual(part(after, 'word/styles.xml'), part(before, 'word/styles.xml'));
  assert.deepEqual(read(relayPageStoryFixture), input);
  assert.ok(session.undo());
  assert.strictEqual(session.ast(), before);
  assert.deepEqual(session.serialize(), input);
  assert.ok(session.redo());
  assert.strictEqual(session.ast(), after);

  const saved = session.save();
  session.close();
  const fromAst = compileSnapshot(after, input, saved);
  compileSnapshot(before, input, input);
  const { archive, bySource } = assertArchive(fromAst, 'word/document.xml', roles, 'transitional');
  assert.deepEqual(archive['word/footer1.xml'], original['word/footer1.xml']);
  assert.deepEqual(archive['word/_rels/footer2.xml.rels'], original['word/_rels/footer1.xml.rels']);
  assert.deepEqual(archive['word/header2.xml'], original['word/header2.xml']);
  assert.deepEqual(bySource('word/footer2.xml').map(({ id, type, target, targetMode }) => [id, type.split('/').at(-1), target, targetMode]),
    [['rId1', 'hyperlink', 'https://example.com/relay-inspection-log', 'External']]);
  assert.equal(bySource('word/document.xml').find(rel => rel.id === 'rId1').resolvedTarget, 'customXml/item1.xml');
  assert.match(xml(archive, 'word/footer2.xml'), /<w:t xml:space="preserve">Section checks · <\/w:t>/u);
  assert.match(xml(archive, 'word/footer3.xml'), /w:instr=" PAGE "/u);
  assert.match(xml(archive, 'word/document.xml'), /<w:pgNumType w:start="20"\s*\/>/u);
  assert.match(xml(archive, 'word/settings.xml'), /<w:evenAndOddHeaders\s*\/>/u);
  assert.deepEqual(Object.keys(archive).filter(path => !original[path] || !partBytes(archive, path).equals(partBytes(original, path))).sort(),
    [...receipt.changedParts].sort());
  const reopened = createDocxDocumentSession(relayPageStoryFixture, saved);
  assertRelay(reopened.ast().word);
  assert.deepEqual((await reopened.validateSchema()).issues, baselineSchema.issues);
  save('docx-22-page-stories-ast.docx', saved);
});

test('DOCX compiler writes a detached edited header snapshot with every other source part byte-identical', async () => {
  const input = read(tidalPageStoryFixture);
  const original = unzipSync(input);
  const session = createDocxDocumentSession(tidalPageStoryFixture, input);
  const first = session.ast().word.sections[0];
  const change = storyEdit(first.id, 'setText', { story: 'header', type: 'even', paragraph: 0, slot: 0, text: revisedTidalHeader });
  assert.deepEqual(session.apply(change).changedParts, ['word/header2.xml']);
  const editedSnapshot = session.ast();
  assert.equal(part(editedSnapshot, 'word/header2.xml').modified, true);
  assert.equal(editedSnapshot.mainPart.modified, false);
  const appBytes = session.save();
  session.close();

  const detachedBytes = compileSnapshot(editedSnapshot, input, appBytes);
  const compiledParts = unzipSync(detachedBytes);
  assert.deepEqual(Object.keys(compiledParts).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(compiledParts).filter(name => !partBytes(compiledParts, name).equals(partBytes(original, name))),
    ['word/header2.xml']);
  const reopened = createDocxDocumentSession(tidalPageStoryFixture, detachedBytes);
  const { word } = reopened.ast();
  assert.equal(word.evenAndOddHeaders, true);
  for (const [index, section] of word.sections.entries()) {
    assert.equal(section.differentFirstPage, true);
    assert.equal(variant(section, 'header', 'even').inherited, index > 0);
    assert.equal(variant(section, 'header', 'even').textParagraphs[0][0], revisedTidalHeader);
    assert.equal(variant(section, 'header', 'even').pageNumber, 'page');
    assert.equal(variant(section, 'header', 'first').textParagraphs[0][0], 'Tidal intake · first briefing · ');
    assert.equal(variant(section, 'header').textParagraphs[0][0], 'Tidal intake · odd watch · ');
  }
  assert.equal((await reopened.validateSchema()).invalidParts, 0);
  save('docx-69-compiled-header-ast.docx', detachedBytes);
});

test('DOCX Strict section and header changes retain namespaces, settings, live revision, and links on reopen', async () => {
  const input = read(strictPageStoryFixture);
  const source = unzipSync(input);
  const session = createDocxDocumentSession(strictPageStoryFixture, input);
  const before = session.ast();
  assert.equal(before.word.documentFamily, 'strict');
  assert.equal(before.mainPart.path, 'brief.xml');
  assert.equal((await session.validateSchema()).invalidParts, 0);
  const receipt = session.apply(batch(strictPageStoryCommands(before.word)));
  const after = session.ast();
  const assertStrictWord = word => {
    assert.equal(word.documentFamily, 'strict');
    assert.equal(word.sections.length, 2);
    assert.equal(word.blocks[0].text, 'Canal Service Notice');
    assert.ok(word.blocks[1].text.startsWith('Inspection window:'));
    assert.equal(word.sections[0].endBlockIndex, 1);
    assert.equal(word.sections[1].startBlockIndex, 1);
    assert.equal(word.sections[0].pageLayout.pageNumberStart, undefined);
    assert.equal(word.sections[1].pageLayout.pageNumberStart, 30);
    assert.equal(word.sections[1].differentFirstPage, true);
    assert.equal(word.evenAndOddHeaders, true);
    assert.equal(word.trackChanges, true);
    assert.equal(variant(word.sections[0], 'header').textParagraphs[0][0], strictPageStoryText.header);
    const firstHeader = variant(word.sections[1], 'header', 'first');
    assert.equal(firstHeader.textParagraphs[0][0], strictPageStoryText.first);
    assert.equal(firstHeader.pageNumber, 'page');
    assert.ok(word.revisions.some(item => item.type === 'insert' && item.text.includes(strictPageStoryText.revision.trim())));
    return [variant(word.sections[0], 'header').partPath, firstHeader.partPath];
  };
  const paths = assertStrictWord(after.word);
  assertStrictWord(session.preview().word);
  assert.equal(session.state().legacyFallbackCount, 0);
  assert.deepEqual([...receipt.changedParts].sort(), ['[Content_Types].xml', '_rels/brief.xml.rels', 'brief.xml', 'settings.xml', ...paths].sort());
  for (const path of ['brief.xml', 'settings.xml', ...paths]) {
    const changed = part(after, path);
    assert.equal(changed.modified, true, path);
    assert.equal(root(changed).name.namespaceUri, strictWord, path);
  }
  assert.deepEqual(read(strictPageStoryFixture), input);
  const saved = session.save();
  session.close();
  const fromAst = compileSnapshot(after, input, saved);
  const { archive, bySource } = assertArchive(fromAst, 'brief.xml',
    [...paths.map(path => [path, 'header']), ['settings.xml', 'settings']], 'strict');
  assert.deepEqual(archive['_rels/.rels'], source['_rels/.rels']);
  assert.ok(bySource('brief.xml').some(rel => rel.id === 'rDesk' && rel.targetMode === 'External'));
  assert.match(xml(archive, 'settings.xml'), /<w:trackRevisions\s*\/>/u);
  assert.match(xml(archive, 'settings.xml'), /<w:evenAndOddHeaders\s*\/>/u);
  assert.match(xml(archive, 'brief.xml'), /<w:ins\b/u);
  const reopened = createDocxDocumentSession(strictPageStoryFixture, saved);
  assertStrictWord(reopened.ast().word);
  const schema = await reopened.validateSchema();
  assert.deepEqual([schema.family, schema.invalidParts, schema.issueCount], ['strict', 0, 0], JSON.stringify(schema));
  save('docx-37-strict-page-stories-ast.docx', saved);
});
