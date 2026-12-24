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
import test from 'node:test';
import { unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'style-ast');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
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
  session.close();
  const compiled = compileDocxArchive(ast, new Map(Object.entries(sourceParts)));
  assert.deepEqual(unzipSync(compiled), savedParts);
  return saved;
}

function witness(name, bytes) {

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

test('DOCX-K-085 removal of explicit false restores live inheritance on 18, through two cold saves',()=>{
  const name='docx-18-named-style-inheritance.docx';
  const s=open(name);
  const bold=session=>paragraph(session.ast(),'Transfer entry').runs.map(run=>run.bold);
  assert.deepEqual(bold(s),[false,true,false]);
  assert.equal(style(s.ast(),'MeasurementBase').runFormat.bold,true);
  const clear={kind:'word.updateStyle',styleId:'TransferNote',runFormat:{bold:null}};
  const original=s.ast();
  s.apply(clear);
  assert.deepEqual(bold(s),[true,true,true]);
  assert.ok(!Object.hasOwn(style(s.ast(),'TransferNote').runFormat,'bold'));
  assert.ok(s.undo());assert.strictEqual(s.ast(),original);
  assert.ok(s.redo());assert.deepEqual(bold(s),[true,true,true]);
  const one=s.save(), reopened=open(name,one);
  assert.deepEqual(bold(reopened),bold(s));
  const p=paragraph(reopened.ast(),'Transfer entry');
  const direct={kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:1};
  reopened.apply({...direct,format:{bold:false}});
  assert.equal(paragraph(reopened.ast(),'Transfer entry').runs[0].directFormat.bold,false);
  reopened.apply({...direct,format:{clear:true}});
  const cleared=paragraph(reopened.ast(),'Transfer entry').runs[0];
  assert.equal(cleared.bold,true);
  assert.equal(Object.hasOwn(cleared.directFormat,'bold'),false);
  reopened.apply({kind:'word.updateStyle',styleId:'MeasurementBase',runFormat:{bold:false}});
  const after=bold(reopened);
  assert.equal(after[0],false);assert.equal(after.at(-1),false);
  assert.equal(after.filter(Boolean).length,1);
  assert.ok(reopened.undo());assert.ok(bold(reopened).every(Boolean));
  assert.ok(reopened.redo());assert.deepEqual(bold(reopened),after);
  const two=reopened.save(), cold=open(name,two);
  // Source byte spans change when edited XML is emitted. All logical IDs,
  // authored properties, inheritance and content must be identical.
  const semantic=s=>JSON.parse(JSON.stringify(s.ast().word,(key,value)=>key==='sourceSpan'?undefined:value));
  assert.deepEqual(semantic(cold),semantic(reopened));
  assert.deepEqual(bold(cold),after);
  witness('18-inherited.docx',one);witness('18-parent-changed.docx',two);
  for(const session of [s,reopened,cold])session.close();
});

test('DOCX-K-086 diagnostics for cyclic, missing, duplicate and incompatible style references on a copy of 18',()=>{
  const name='docx-18-named-style-inheritance.docx',entries=unzipSync(source(name)),part='word/styles.xml';
  const definition=(id,parent)=>'<w:style w:type="paragraph" w:styleId="'+id+'"><w:name w:val="'+id+'"/><w:basedOn w:val="'+parent+'"/></w:style>';
  const extra=[['LoopA','LoopB'],['LoopB','LoopA'],['Orphan','Lost'],['Conflict','Normal'],
    ['Conflict','TransferNote'],['WrongKind','ReadingEmphasis']].map(args=>definition(...args)).join('');
  entries[part]=Buffer.from(raw(entries[part]).replace('</w:styles>',extra+'</w:styles>'));
  const sample=Buffer.from(zipSync(entries)),session=open(name,sample),reference=open(name);
  const query=(s,id)=>s.read({scope:'styles',id}).word.style;
  const validate=s=>{
    for(const id of ['LoopA','LoopB'])assert.equal(query(s,id).inheritanceCycle,true);
    assert.equal(query(s,'Conflict').duplicateId,true);
    assert.equal(query(s,'WrongKind').invalidParentType,'ReadingEmphasis');
    assert.equal(query(s,'Orphan').missingParent,'Lost');
    assert.deepEqual(paragraph(s.ast(),'Transfer entry').runs,paragraph(reference.ast(),'Transfer entry').runs);
  };
  validate(session);
  const before=session.ast();
  const rename={kind:'word.updateStyle',styleId:'TransferNote',name:'交班记录'};
  for(const command of [{...rename,styleId:'Conflict'},{...rename,basedOn:'Conflict'}]){
    assert.throws(()=>session.apply(command),{code:'docx-ambiguous-style',styleId:'Conflict'});
    assert.strictEqual(session.ast(),before);
  }
  session.apply(rename);
  assert.equal(query(session,'TransferNote').name,rename.name);
  assert.ok(session.undo());assert.strictEqual(session.ast(),before);
  assert.ok(session.redo());validate(session);
  const saved=session.save(),cold=open(name,saved);
  validate(cold);
  assert.equal(query(cold,'TransferNote').name,rename.name);
  assert.equal(paragraph(cold.ast(),'Transfer entry').styleId,'TransferNote');
  assert.equal((raw(unzipSync(saved)[part]).match(/w:styleId="Conflict"/gu)??[]).length,2);
  witness('18-style-graph.docx',saved);
  for(const s of [session,cold,reference])s.close();
});

test('DOCX applies a character style to a range without replacing text, paragraph styles or direct properties', () => {
  const name = 'docx-18-named-style-inheritance.docx';
  const bytes = source(name), session = open(name,bytes);
  const before = session.ast(), first = paragraph(before,'Transfer entry');
  const direct = first.runs[1];
  assert.equal(direct.styleId,'ReadingEmphasis');
  const startOffset = first.runs[0].text.length - 1;
  const endOffset = startOffset + direct.text.length + 2;
  const change = styleId => ({kind:'word.setRunFormat',paragraphId:first.id,startOffset,endOffset,format:{styleId}});
  for (const id of ['MissingCharacterStyle','TransferNote','']) {
    assert.throws(()=>session.apply(change(id)));
    assert.equal(session.ast(),before);
  }
  const verify = (ast,id) => {
    const line = paragraph(ast,'Transfer entry');
    assert.equal(line.styleId,first.styleId);
    assert.equal(line.text,first.text);
    assert.deepEqual(line.runs.filter(run=>run.styleId===id).map(run=>run.text).join(''),
      id ? first.text.slice(startOffset,endOffset) : first.text);
    const middle = line.runs.find(run=>run.text===direct.text);
    assert.deepEqual(middle.directFormat,direct.directFormat);
    assert.equal(middle.fontSize,21);
    assert.deepEqual(paragraph(ast,'Sibling transfer').runs,paragraph(before,'Sibling transfer').runs);
  };
  session.apply(change('Emphasis'));
  verify(session.ast(),'Emphasis');
  assert.ok(session.undo());
  assert.equal(session.ast(),before);
  assert.ok(session.redo());
  verify(session.ast(),'Emphasis');
  const saved = nativePackage(session,bytes,session.ast(),['word/document.xml']);
  const cold = open(name,saved);
  verify(cold.ast(),'Emphasis');
  cold.apply(change(null));
  verify(cold.ast(),undefined);
  assert.ok(cold.undo());
  verify(cold.ast(),'Emphasis');
  assert.ok(cold.redo());
  const cleared = open(name,cold.save());
  verify(cleared.ast(),undefined);
  cold.close();
  cleared.close();
  witness('18-character-style.docx',saved);
});

test('DOCX direct RGB, theme and automatic colors replace the whole inherited color on a styled heading', () => {
  const name = 'docx-73-south-reach-cell-border-priorities.docx';
  const bytes = source(name), session = open(name,bytes);
  const before = session.ast(), heading = paragraph(before,'South reach');
  const attrs = run => [run.color,run.themeColor,run.themeTint,run.themeShade];
  const inherited = attrs(heading.runs[0]);
  // A BF luminance shade in the title theme resolves to RGB 23, 54, 93.
  assert.deepEqual(inherited,['#17365D','text2',undefined,'BF']);
  const change = (startOffset,endOffset,color,themeColor=null) => ({
    kind:'word.setRunFormat',paragraphId:heading.id,startOffset,endOffset,format:{color,themeColor},
  });
  const commands = [change(0,5,'#4F81BD'),change(6,11,'#4F81BD','accent1'),change(12,22,'auto')];
  session.apply({kind:'document.batch',commands});
  const verify = (ast,accent) => {
    const block = paragraph(ast,'South reach');
    assert.equal(block.text,heading.text);
    assert.equal(block.styleId,heading.styleId);
    const all = block.runs.flatMap(run=>run.text.split('').map(()=>attrs(run)));
    assert.deepEqual(all[0],['#4F81BD',undefined,undefined,undefined]);
    assert.deepEqual(all[6],[accent,'accent1',undefined,undefined]);
    assert.deepEqual(all[12],[undefined,undefined,undefined,undefined]);
    for (const index of [5,11,22,23]) assert.deepEqual(all[index],inherited);
  };
  verify(session.ast(),'#4F81BD');
  assert.ok(session.undo());
  assert.equal(session.ast(),before);
  assert.ok(session.redo());
  verify(session.ast(),'#4F81BD');
  const saved = nativePackage(session,bytes,session.ast(),['word/document.xml']);
  const cold = open(name,saved);
  verify(cold.ast(),'#4F81BD');
  cold.apply({kind:'word.setDocumentTheme',colors:{accent1:'#B44918'}});
  verify(cold.ast(),'#B44918');
  cold.apply(change(12,22,null));
  const cleared = open(name,cold.save());
  const restored = paragraph(cleared.ast(),'South reach').runs.find(run=>run.text.includes('inspection'));
  assert.deepEqual(attrs(restored),inherited);
  cold.close();
  cleared.close();
  witness('73-direct-font-colors.docx',saved);
});

test('Style priorities keep linked, table, numbering and companion data independent',async()=>{
  const {stylePrioritySample,linkedStyles,styleParts,checkStyleParts}=await import('../docx-style-priority-sample.mjs');
  const name='docx-18-named-style-inheritance.docx';
  for(const method of ['priority','0001']){
    const entries=unzipSync(source(name));stylePrioritySample(entries,method);
    const bytes=Buffer.from(zipSync(entries)),session=open(name,bytes);
    const style=(doc,id)=>doc.read({scope:'styles',id}).word.style;
    const before=session.ast();
    assert.equal(before.word.settings.values.stylePaneSortMethod,method);
    assert.equal(style(session,'TransferNote').priority,46);
    for(const priority of [0.5,NaN,'1',Number.MAX_SAFE_INTEGER+1]){
      assert.throws(()=>session.apply({kind:'word.updateStyle',styleId:'TransferNote',priority}),/priority/u);
      assert.strictEqual(session.ast(),before);
    }
    for(const styleId of linkedStyles)assert.throws(()=>session.apply({kind:'word.deleteStyle',styleId}),/in use/u);
    const priorities=[-8,0,16,403];
    session.apply({kind:'document.batch',commands:linkedStyles.map((styleId,i)=>({kind:'word.updateStyle',styleId,priority:priorities[i]}))});
    const updated=session.ast();
    assert.deepEqual(updated.word.latentStyles,before.word.latentStyles);
    assert.deepEqual(updated.word.numbering,before.word.numbering);
    assert.equal(style(session,'TransferNote').link,'ReadingEmphasis');
    assert.equal(style(session,'ReadingEmphasis').link,'TransferNote');
    assert.deepEqual(linkedStyles.map(id=>style(session,id).priority),priorities);
    session.apply({kind:'word.updateStyle',styleId:'TransferNote',priority:null});
    assert.equal(style(session,'TransferNote').priority,46);
    assert.ok(session.undo());assert.strictEqual(session.ast(),updated);
    assert.ok(session.undo());assert.strictEqual(session.ast(),before);
    assert.ok(session.redo());
    const saved=nativePackage(session,bytes,updated,styleParts),reopened=open(name,saved);
    checkStyleParts(unzipSync(saved),priorities);
    assert.deepEqual(linkedStyles.map(id=>style(reopened,id).priority),priorities);
    assert.deepEqual(reopened.ast().word.numbering,before.word.numbering);
    assert.deepEqual(reopened.ast().word.latentStyles,before.word.latentStyles);
    reopened.close();
  }
});

test('Updating uiPriority moves only the requested out-of-order style property',async()=>{
  const name='docx-98-wps-vendor-text-box.docx',bytes=source(name),session=open(name,bytes);
  const stylePart=source=>raw(unzipSync(source)['word/styles.xml']);
  const byId=(xml,id)=>xml.match(new RegExp('<w:style\\b[^>]*w:styleId="'+id+'".*?</w:style>','su'))?.[0];
  const initial=stylePart(bytes);
  assert.deepEqual(session.serialize(),bytes);
  const ids=['1','3','2'];
  for(const [index,styleId]of ids.entries()){
    session.apply({kind:'word.updateStyle',styleId,priority:index+7});
    const xml=stylePart(session.serialize());
    for(const untouched of ids.slice(index+1))assert.equal(byId(xml,untouched),byId(initial,untouched));
    const node=byId(xml,styleId);
    assert.match(node,/<w:uiPriority\b[^>]*\/>.*?<w:(?:qFormat|semiHidden)/su);
  }
  const bytesOut=nativePackage(session,bytes,session.ast(),['word/styles.xml']);
  const cold=open(name,bytesOut);
  assert.deepEqual(ids.map(id=>cold.read({scope:'styles',id}).word.style.priority),[7,8,9]);
  assert.deepEqual((await cold.validateSchema()).issues,[]);
  cold.close();
});
