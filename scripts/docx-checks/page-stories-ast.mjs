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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'page-stories-ast');
const { parseOoxmlPackageModel } = await installed('document/dist/opc/ooxml/packageModel.js');
const { createDocxXmlPartDraft } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {
  relayPageStoryCommands, relayPageStoryFixture, relayPageStoryText,
  revisedTidalHeader, storyEdit, strictPageStoryCommands, strictPageStoryFixture, strictPageStoryText, tidalPageStoryFixture,
} from '../docx-page-story-cases.mjs';

const fixtureRoot = checkFiles.root;
const output = checkFiles.output;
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
  assert.deepEqual(word.sections.map(({ startBlockIndex, endBlockIndex }) => [startBlockIndex, endBlockIndex]), [[0, 8], [8, 28]]);
  assert.deepEqual([word.blocks[first.startBlockIndex].text, word.blocks[second.startBlockIndex].text, word.blocks[26].text],
    ['Relay Cabinet Service Record', 'Cabinet Inspection', 'Distribution']);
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
  const forkedRelationships = forkedFooter.partPath.replace(/([^/]+)$/u, '_rels/$1.rels');
  assert.strictEqual(part(forked, forkedRelationships).tree, part(before, 'word/_rels/footer1.xml.rels').tree);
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
  assert.equal(session.state().revision, 2, 'undo publishes a new revision, failed batch does not');
  assert.equal(session.state().cursor, 0);
  assert.equal(session.state().dirty, false);
  assert.deepEqual(session.serialize(), input);

  const receipt = session.apply(batch(relayPageStoryCommands(sectionId)));
  const after = session.ast();
  const roles = assertRelay(after.word);
  assertRelay(session.preview().word);
  assert.equal(receipt.revision, 3);
  assert.ok(receipt.changedNodeIds.includes(after.word.sections[1].meta.nodeId));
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
  const { word } = reopened.preview();
  const body = word.stories.find(story => story.kind === 'body');
  assert.equal(body.partPath, 'word/document.xml');
  assert.ok(word.blocks.every(block => !block.id || body.blockIds.includes(block.id)));
  for (const [kind, type, text] of [['header', 'first', relayPageStoryText.first], ['footer', 'even', relayPageStoryText.even]]) {
    const pageStory = variant(word.sections[1], kind, type);
    const story = word.stories.find(value => value.kind === kind && value.partPath === pageStory.partPath);
    assert.deepEqual(story.references, [{ sectionId: word.sections[1].id, sourceSectionId: word.sections[1].id,
      slot: type, inherited: false }]);
    assert.ok(story.blockIds.every(id => !body.blockIds.includes(id)));
    assert.equal(pageStory.textParagraphs[0][0], text);
  }
  assert.deepEqual((await reopened.validateSchema()).issues, baselineSchema.issues);
  save('docx-22-page-stories-ast.docx', saved);

  const originalEntries = new Map(Object.entries(original));
  const full = compileDocxArchive(after, originalEntries, 'full');
  const regenerated = assertArchive(full, 'word/document.xml', roles, 'transitional');
  assert.notDeepEqual(regenerated.archive['word/footer1.xml'], original['word/footer1.xml']);
  assert.deepEqual(Object.keys(regenerated.archive).sort(), Object.keys(archive).sort());
  const modeled = new Set(after.xmlParts.map(value => value.path));
  for (const path of Object.keys(archive)) {
    if (!modeled.has(path)) assert.deepEqual(regenerated.archive[path], archive[path], path);
  }
  const fullReopen = createDocxDocumentSession(relayPageStoryFixture, full);
  assertRelay(fullReopen.ast().word);
  assert.deepEqual(fullReopen.ast().container.relationshipSets, reopened.ast().container.relationshipSets);
  const wordSemantics = value => JSON.parse(JSON.stringify(value, (key, item) => key === 'sourceSpan' ? undefined : item));
  assert.deepEqual(wordSemantics(fullReopen.preview().word), wordSemantics(reopened.preview().word));
  assert.deepEqual((await fullReopen.validateSchema()).issues, baselineSchema.issues);
  save('docx-22-page-stories-full.docx', full);
});

test('DOCX-C016 verifies the emitted relationship targets even when the detached AST index is stale', () => {
  const input = read(relayPageStoryFixture);
  const session = createDocxDocumentSession(relayPageStoryFixture, input);
  const baseline = session.ast();
  const entries = new Map(Object.entries(unzipSync(input)));
  assert.deepEqual(baseline.sourceMissingTargets, []);

  const relationshipPath = 'word/_rels/document.xml.rels';
  const draft = createDocxXmlPartDraft(part(baseline, relationshipPath));
  const relationship = draft.tree.children.find(node => node.kind === 'element').children.find(node =>
    node.kind === 'element' && node.attributes.some(value => value.name.localName === 'Id' && value.value === 'rId1'));
  relationship.attributes.find(value => value.name.localName === 'Target').value = '../customXml/missing.xml';
  const forged = { ...baseline, xmlParts: baseline.xmlParts.map(value => value.path === relationshipPath ? draft.commit() : value) };
  for (const mode of ['incremental', 'full']) {
    assert.throws(() => compileDocxArchive(forged, entries, mode),
      /word\/_rels\/document\.xml\.rels#rId1 -> \.\.\/customXml\/missing\.xml/u);
  }
  const removed = { ...baseline, container: { ...baseline.container,
    parts: baseline.container.parts.filter(value => value.path !== 'customXml/item1.xml') } };
  assert.throws(() => compileDocxArchive(removed, entries), /#rId1 -> /u);

  const damagedName = 'docx-36-north-weir-package-ledger.docx';
  const damaged = createDocxDocumentSession(damagedName, read(damagedName));
  const sourceIssues = damaged.ast().container.missingTargets;
  assert.ok(sourceIssues.some(value => value.id === 'rSlip'));
  const text = 'The operator added an entry after inspecting the original broken link.';
  damaged.apply({ kind: 'word.insertParagraph', text });
  const saved = damaged.save();
  const reopened = createDocxDocumentSession(damagedName, saved);
  assert.deepEqual(reopened.ast().container.missingTargets, sourceIssues);
  assert.ok(reopened.preview().word.blocks.some(block => block.text === text));
  save('docx-36-compiler-existing-diagnostics.docx', saved);
});

test('DOCX forks a nested footer relationship AST and rebases its internal target', () => {
  const original = unzipSync(read(relayPageStoryFixture));
  const originalFooter = 'word/footer1.xml';
  const originalRelationships = 'word/_rels/footer1.xml.rels';
  const nestedFooter = 'word/stories/footer1.xml';
  const nestedRelationships = 'word/stories/_rels/footer1.xml.rels';
  original[nestedFooter] = original[originalFooter];
  delete original[originalFooter];
  original[nestedRelationships] = Buffer.from(xml(original, originalRelationships).replace('</Relationships>',
    '<Relationship Id="rId2" Type="urn:mokrew:fixture:style" Target="../styles.xml#fixture"/></Relationships>'));
  delete original[originalRelationships];
  original['[Content_Types].xml'] = Buffer.from(xml(original, '[Content_Types].xml').replace('/' + originalFooter, '/' + nestedFooter));
  original['word/_rels/document.xml.rels'] = Buffer.from(xml(original, 'word/_rels/document.xml.rels').replace('Target="footer1.xml"', 'Target="stories/footer1.xml"'));
  const input = zipSync(original);
  const session = createDocxDocumentSession(relayPageStoryFixture, input);
  const section = session.ast().word.sections[1];
  assert.equal(variant(section, 'footer').partPath, nestedFooter);
  session.apply(storyEdit(section.id, 'independent', { story: 'footer', type: 'default' }));
  const snapshot = session.ast();
  const target = variant(snapshot.word.sections[1], 'footer').partPath;
  const relationships = target.replace(/([^/]+)$/u, '_rels/$1.rels');
  assert.equal(part(snapshot, relationships).modified, true);
  const saved = compileSnapshot(snapshot, input, session.serialize());
  const reopened = createDocxDocumentSession(relayPageStoryFixture, saved);
  const relations = reopened.ast().container.relationshipSets.find(set => set.sourcePart === target).relationships;
  assert.deepEqual(relations.map(({ target, resolvedTarget }) => [target, resolvedTarget]), [
    ['https://example.com/relay-inspection-log', 'https://example.com/relay-inspection-log'],
    ['styles.xml#fixture', 'word/styles.xml#fixture'],
  ]);
  assert.deepEqual(reopened.readPart(nestedRelationships), partBytes(original, nestedRelationships));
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

test('DOCX header/footer compatibility edits retain a shared story and its relationships until the last reference is deleted', async () => {
  const main = 'word/document.xml';
  const mainRels = 'word/_rels/document.xml.rels';
  const partPath = 'word/footer1.xml';
  const storyRels = 'word/_rels/footer1.xml.rels';
  const original = unzipSync(read(relayPageStoryFixture));
  const anchor = '<w:headerReference w:type="default" r:id="rId11"/>';
  assert.ok(xml(original, main).includes(anchor));
  original[main] = Buffer.from(xml(original, main).replace(anchor, `${anchor}<w:footerReference w:type="default" r:id="rShared"/>`));
  original[mainRels] = Buffer.from(xml(original, mainRels).replace('</Relationships>',
    '<Relationship Id="rShared" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="FOOTER1.XML"/></Relationships>'));
  const input = zipSync(original);
  const session = createDocxDocumentSession(relayPageStoryFixture, input);
  const before = session.ast();
  const baselineSchema = await session.validateSchema();
  const [first, second] = before.word.sections;
  assert.equal(variant(first, 'footer').partPath, partPath);
  assert.equal(variant(second, 'footer').partPath, partPath);
  assert.equal(variant(second, 'footer').inherited, false);

  const text = 'Relay dispatch footer';
  const change = { kind: 'word.setHeaderFooter', sectionId: second.id, story: 'footer', type: 'default', text, alignment: 'center', pageNumber: 'page' };
  assert.deepEqual(session.apply(change).changedParts, [partPath]);
  const replaced = session.ast();
  assert.strictEqual(replaced.mainPart, before.mainPart);
  assert.strictEqual(part(replaced, storyRels), part(before, storyRels));
  assert.equal(part(replaced, partPath).modified, true);
  for (const section of replaced.word.sections) {
    assert.equal(variant(section, 'footer').textParagraphs[0][0], text);
    assert.equal(variant(section, 'footer').pageNumber, 'page');
  }
  const replacement = session.save();
  compileSnapshot(replaced, input, replacement);
  const remove = section => ({ kind: 'word.deleteHeaderFooter', sectionId: section.id, story: 'footer', type: 'default' });
  // Remove the canonical relationship first, leaving the living case-equivalent relationship.
  assert.deepEqual(session.apply(remove(first)).changedParts, [mainRels, main]);
  const retained = session.ast();
  const [without, withAlias] = retained.word.sections;
  assert.ok(!without.footers?.some(footer => footer.type === 'default'));
  assert.equal(variant(withAlias, 'footer').partPath, partPath);
  assert.strictEqual(part(retained, partPath), part(replaced, partPath));
  assert.strictEqual(part(retained, storyRels), part(before, storyRels));
  const retainedBytes = session.save();
  compileSnapshot(retained, input, retainedBytes);
  const reopened = createDocxDocumentSession(relayPageStoryFixture, retainedBytes);
  assert.equal(variant(reopened.ast().word.sections[1], 'footer').textParagraphs[0][0], text);
  assert.deepEqual((await reopened.validateSchema()).issues, baselineSchema.issues);
  const retainedArchive = unzipSync(retainedBytes);
  assert.deepEqual(retainedArchive[storyRels], original[storyRels]);
  assert.match(xml(retainedArchive, mainRels), /Id="rShared"[^>]+Target="FOOTER1\.XML"/u);
  save('docx-22-compatibility-footer-retained.docx', retainedBytes);

  assert.deepEqual(session.apply(remove(second)).changedParts, ['[Content_Types].xml', mainRels, storyRels, main, partPath].sort());
  const deleted = session.ast();
  assert.ok(!deleted.container.parts.some(entry => entry.path === partPath || entry.path === storyRels));
  assert.equal(part(deleted, partPath), undefined);
  assert.equal(part(deleted, storyRels), undefined);
  assert.ok(session.undo());
  assert.strictEqual(session.ast(), retained);
  assert.ok(session.redo());
  assert.strictEqual(session.ast(), deleted);
  const deletedBytes = session.save();
  session.close();
  const deletedArchive = unzipSync(compileSnapshot(deleted, input, deletedBytes));
  assert.ok(!deletedArchive[partPath] && !deletedArchive[storyRels]);
  assert.doesNotMatch(xml(deletedArchive, '[Content_Types].xml'), /PartName="\/word\/footer1\.xml"/u);
  assert.deepEqual(deletedArchive['word/header1.xml'], original['word/header1.xml']);
  const final = createDocxDocumentSession(relayPageStoryFixture, deletedBytes);
  assert.ok(final.ast().word.sections.every(section => !section.footers?.some(footer => footer.type === 'default')));
  save('docx-22-compatibility-footer-deleted.docx', deletedBytes);
});

test('DOCX Strict header/footer compatibility creates and deletes native first and even stories and updates their settings', async () => {
  const input = read(strictPageStoryFixture);
  const session = createDocxDocumentSession(strictPageStoryFixture, input);
  const sectionId = session.ast().word.sections[0].id;
  const header = { story: 'header', type: 'first' };
  const footer = { story: 'footer', type: 'even' };
  const result = session.apply(batch([
    { kind: 'word.setHeaderFooter', sectionId, ...header, text: 'First canal report' },
    { kind: 'word.setHeaderFooter', sectionId, ...footer, text: 'Even shift log · ', pageNumber: 'pageOfPages' },
  ]));
  const after = session.ast();
  assert.deepEqual([...result.changedParts].sort(), ['[Content_Types].xml', '_rels/brief.xml.rels', 'brief.xml', 'footer1.xml', 'header1.xml', 'settings.xml']);
  assert.equal(after.word.evenAndOddHeaders, true);
  const section = after.word.sections[0];
  assert.equal(section.differentFirstPage, true);
  assert.equal(variant(section, 'header', 'first').textParagraphs[0][0], 'First canal report');
  assert.equal(variant(section, 'footer', 'even').textParagraphs[0][0], 'Even shift log · ');
  assert.equal(variant(section, 'footer', 'even').pageNumber, 'pageOfPages');
  for (const path of ['header1.xml', 'footer1.xml', 'settings.xml']) {
    assert.equal(part(after, path).modified, true);
    assert.equal(root(part(after, path)).name.namespaceUri, strictWord);
  }
  const saved = session.save();
  assertArchive(compileSnapshot(after, input, saved), 'brief.xml', [['header1.xml', 'header'], ['footer1.xml', 'footer'], ['settings.xml', 'settings']], 'strict');
  const reopened = createDocxDocumentSession(strictPageStoryFixture, saved);
  assert.equal((await reopened.validateSchema()).invalidParts, 0);
  save('docx-37-compatibility-first-and-even-stories.docx', saved);

  const deleter = roles => roles.map(role => ({ kind: 'word.deleteHeaderFooter', sectionId, ...role }));
  assert.equal(reopened.apply(batch(deleter([header, footer]))).changed, true);
  const deleted = reopened.ast();
  assert.equal(deleted.word.evenAndOddHeaders, false);
  assert.equal(deleted.word.sections[0].differentFirstPage, false);
  const free = reopened.save();
  const archive = unzipSync(compileSnapshot(deleted, saved, free));
  assert.ok(!archive['header1.xml'] && !archive['footer1.xml']);
  assert.doesNotMatch(xml(archive, 'settings.xml'), /evenAndOddHeaders/u);
  assert.doesNotMatch(xml(archive, 'brief.xml'), /titlePg/u);
  assert.equal((await createDocxDocumentSession(strictPageStoryFixture, free).validateSchema()).invalidParts, 0);
  save('docx-37-compatibility-stories-deleted.docx', free);
});
