import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { unzipSync } from 'fflate';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { createDocxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1', '__echoink_document_fixtures__', 'docx');
const output = process.argv[3];
const source = name => readFileSync(join(fixtures, name));
const open = (name, bytes = source(name)) => createDocxDocumentSession(name, bytes);
const raw = bytes => Buffer.from(bytes).toString('utf8');
const paragraph = (ast, prefix) => ast.word.blocks.find(block => block.type === 'paragraph' && block.text.startsWith(prefix));
const style = (ast, id) => ast.word.styleSheet.styles.find(item => item.id === id);
const pendingParts = ast => ast.xmlParts.filter(part => part.modified).map(part => part.path).sort();

function nativePackage(session, original, ast, expected) {
  const saved = session.serialize();
  const sourceParts = unzipSync(original);
  const savedParts = unzipSync(saved);
  assert.deepEqual(pendingParts(ast), [...expected].sort());
  assert.deepEqual(Object.keys(savedParts).filter(path => !sourceParts[path]
    || !Buffer.from(savedParts[path]).equals(sourceParts[path])).sort(), [...expected].sort());
  assert.equal(session.state().legacyFallbackCount, 0);
  session.close();
  const compiled = compileDocxArchive(ast, new Map(Object.entries(sourceParts)));
  assert.deepEqual(unzipSync(compiled), savedParts);
  return saved;
}

function witness(name, bytes) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
}

test('DOCX updates a named style graph and its companion part without publishing intermediate XML', async () => {
  const name = 'docx-18-named-style-inheritance.docx';
  const bytes = source(name);
  const session = open(name);
  const before = session.ast();
  const originalParagraph = paragraph(before, 'Unstyled dispatch');
  const paragraphId = originalParagraph.id;
  assert.equal(originalParagraph.runs[0].fontSize, 11);
  assert.equal(before.word.styleSheet.documentDefaults.run.children.find(child => child.name === 'sz').attributes[0].value, '22');
  assert.throws(() => session.apply({ kind: 'word.updateStyle', styleId: 'MeasurementBase', basedOn: 'TransferNote' }),
    /style inheritance cycle/u);
  const add = { kind: 'word.createStyle', styleId: 'NativeDispatch', name: 'Native Dispatch', styleType: 'paragraph',
    basedOn: 'TransferNote', quickFormat: true };
  const adopt = { kind: 'word.setParagraphFormat', paragraphId, paragraphFormat: { styleId: add.styleId } };
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [add, adopt,
    { kind: 'word.deleteStyle', styleId: add.styleId }] }), /style is in use/u);
  assert.equal(session.ast(), before, 'the style graph and paragraph adoption roll back together');
  assert.deepEqual(session.serialize(), bytes);

  const commands = [add, adopt,
    { kind: 'word.updateStyle', styleId: 'TransferNote', basedOn: 'ReleaseBase' },
    { kind: 'word.updateStyle', styleId: 'ReleaseBase', runFormat: { color: '#23536A' } },
    { kind: 'word.deleteStyle', styleId: 'SpareJacket' }];
  const result = session.apply({ kind: 'document.batch', commands });
  const changed = ['word/document.xml', 'word/styles.xml', 'word/stylesWithEffects.xml'];
  assert.deepEqual([...result.changedParts].sort(), changed);
  const verify = ast => {
    assert.deepEqual([style(ast, add.styleId).basedOn, style(ast, 'TransferNote').basedOn,
      style(ast, 'TransferNote').linkedStyle.id, style(ast, 'TransferNote').nextStyle],
      ['TransferNote', 'ReleaseBase', 'ReadingEmphasis', 'Normal']);
    assert.equal(style(ast, 'TransferNote').quickFormat, false);
    assert.equal(style(ast, 'TransferNote').runFormat.bold, false);
    assert.equal(style(ast, 'SpareJacket'), undefined);
    const adopted = paragraph(ast, 'Unstyled dispatch');
    assert.deepEqual([adopted.styleId, adopted.paragraphFormat.rightIndent, adopted.runs[0].fontSize], [add.styleId, 35, 17]);
    const inherited = paragraph(ast, 'Transfer entry');
    assert.deepEqual([inherited.paragraphFormat.leftIndent, inherited.runs[0].fontFamily, inherited.runs[0].fontSize,
      inherited.runs[0].color], [28, 'Georgia', 17, '#23536A']);
    assert.deepEqual(inherited.runs[1].directFormat, paragraph(before, 'Transfer entry').runs[1].directFormat);
    assert.equal(inherited.runs[1].fontSize, 21);
  };
  const ast = session.ast();
  verify(ast);
  const saved = nativePackage(session, bytes, ast, changed);
  const after = unzipSync(saved);
  assert.match(raw(after['word/stylesWithEffects.xml']), /<w:aliases w:val="EffectsAlias"\s*\/\s*>\s*<w:basedOn w:val="ReleaseBase"/u);
  assert.match(raw(after['word/styles.xml']), /<w:aliases w:val="ShiftTransfer"\s*\/\s*>\s*<w:basedOn w:val="ReleaseBase"/u);
  const reopened = open(name, saved);
  verify(reopened.ast());
  assert.deepEqual((await reopened.validateSchema()).issues, (await open(name).validateSchema()).issues);
  witness('docx-18-style-ast.docx', saved);
});

test('DOCX rebases theme colors and font roles from the same AST part with no auxiliary writes', async () => {
  const name = 'docx-73-south-reach-theme-schemes.docx';
  const original = source(name);
  const session = open(name);
  const before = session.ast();
  const theme = 'word/theme/theme1.xml';
  const controls = [
    { kind: 'word.setDocumentTheme', colorName: 'South Reach Inspection', colors: { accent1: '#B44918' } },
    { kind: 'word.setDocumentTheme', fontName: 'Inspection Faces',
      fonts: { major: { latin: 'Georgia' }, minor: { latin: 'Courier New', ea: 'Hiragino Mincho ProN', cs: 'Arial' } } },
  ];
  assert.deepEqual(session.apply({ kind: 'document.batch', commands: controls }).changedParts, [theme]);
  assert.equal(session.apply(controls[1]).changed, false);
  const verify = ast => {
    const { themeFonts, themePalette } = ast.word;
    assert.deepEqual([themePalette.palette.accent1, themePalette.colorName, themePalette.fontName],
      ['B44918', 'South Reach Inspection', 'Inspection Faces']);
    assert.deepEqual(themePalette.mappings, before.word.themePalette.mappings);
    assert.deepEqual([themeFonts.major.latin, themeFonts.minor.latin, themeFonts.minor.eastAsia, themeFonts.minor.complexScript],
      ['Georgia', 'Courier New', 'Hiragino Mincho ProN', 'Arial']);
    assert.deepEqual(themeFonts.minor.scripts, before.word.themeFonts.minor.scripts);
    const blocks = ast.word.blocks;
    for (const [id, expected] of [['2', '#B44918'], ['7', '#2B6938']]) {
      assert.equal(blocks.find(block => block.id === 'word:para:0000735' + id).runs[0].color, expected);
    }
    assert.deepEqual(blocks.find(block => block.id === 'word:para:00007352').runs[0].fontReferences,
      { asciiTheme: 'majorAscii', hAnsiTheme: 'majorHAnsi' });
  };
  const ast = session.ast();
  verify(ast);
  const saved = nativePackage(session, original, ast, [theme]);
  const block = bytes => raw(unzipSync(bytes)[theme]).match(/<a:fmtScheme\b[\s\S]*?<\/a:fmtScheme>/u)[0];
  assert.equal(block(saved), block(original));
  const reopened = open(name, saved);
  verify(reopened.ast());
  assert.deepEqual((await reopened.validateSchema()).issues, (await open(name).validateSchema()).issues);
  witness('docx-73-theme-ast.docx', saved);
});

test('a Strict DOCX creates linked theme and style parts in one transaction', async () => {
  const name = 'docx-37-canal-service-notice-strict.docx';
  const original = source(name);
  const session = open(name);
  const before = session.ast();
  assert.equal(before.word.documentFamily, 'strict');
  const command = { kind: 'document.batch', commands: [
    { kind: 'word.setDocumentTheme', colorName: 'Canal Signals', colors: { accent1: '9A210C' } },
    { kind: 'word.createStyle', styleId: 'StrictSignal', name: 'Strict Signal', styleType: 'paragraph',
      runFormat: { fontFamily: 'Georgia', color: '#9A210C' } },
    { kind: 'word.setParagraphFormat', paragraphId: before.word.blocks[0].id, paragraphFormat: { styleId: 'StrictSignal' } },
    { kind: 'word.setDocumentTheme', fontName: 'Canal Faces', fonts: { major: { latin: 'Georgia' } } },
  ] };
  const changed = ['[Content_Types].xml', '_rels/brief.xml.rels', 'brief.xml', 'styles.xml', 'theme/theme1.xml'];
  assert.deepEqual([...session.apply(command).changedParts].sort(), changed);
  const verify = ast => {
    assert.equal(ast.word.documentFamily, 'strict');
    assert.equal(ast.word.themePalette.palette.accent1, '9A210C');
    assert.equal(ast.word.themePalette.fontName, 'Canal Faces');
    assert.equal(ast.word.themeFonts.major.latin, 'Georgia');
    assert.equal(style(ast, 'StrictSignal').runFormat.color, '#9A210C');
    assert.equal(ast.word.blocks[0].styleId, 'StrictSignal');
    assert.equal(ast.word.blocks[0].runs[0].fontFamily, 'Georgia');
  };
  const ast = session.ast();
  verify(ast);
  const saved = nativePackage(session, original, ast, changed);
  const after = unzipSync(saved);
  const relationships = raw(after['_rels/brief.xml.rels']);
  for (const kind of ['styles', 'theme']) {
    assert.equal(relationships.split('http://purl.oclc.org/ooxml/officeDocument/relationships/' + kind).length, 2);
  }
  assert.match(raw(after['styles.xml']), /http:\/\/purl.oclc.org\/ooxml\/wordprocessingml\/main/u);
  assert.match(raw(after['theme/theme1.xml']), /http:\/\/purl.oclc.org\/ooxml\/drawingml\/main/u);
  const reopened = open(name, saved);
  verify(reopened.ast());
  assert.deepEqual((await reopened.validateSchema()).issues, []);
  witness('docx-37-strict-style-theme-ast.docx', saved);
});
