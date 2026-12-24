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
import { basename, join } from 'node:path';
import { test } from 'node:test';

const checkFiles = documentCheck('docx', 'editing');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const source = checkFiles.root;
const output = checkFiles.output;

const fixture = name => join(source, '__echoink_document_fixtures__', 'docx', name);
const fixtureName = 'docx-43-east-canal-shift-register.docx';
const part = 'word/document.xml';
const word = session => session.ast().word;
const blocks = session => word(session).blocks;
const paragraph = (session, start) => blocks(session).find(node => node.type === 'paragraph' && node.text.startsWith(start));
const pressure = session => blocks(session).find(block => block.caption === 'Pressure readings');
const control = (session, id) => word(session).contentControls.find(node => node.id === id || node.title === id);
const cells = table => table.rows.map(row => row.cells.map(cell => cell.blocks.map(paragraph => paragraph.text).join('\n')));
const range = (session, first, last) => ({ startParagraphId: paragraph(session, first).id, endParagraphId: paragraph(session, last).id });
const boldMarker = session => ({ kind: 'word.setRunFormat', paragraphId: paragraph(session, 'Maintenance packet').id, startOffset: 0, endOffset: 11, format: { bold: true } });
const newControl = (controlType, values) => ({ kind: 'word.insertContentControl', controlType, value: '', ...values });
const paint = session => session.preview({ resourceUrlBuilder: String }).word.blocks;
const xml = (session, name = part) => Buffer.from(session.readPart(name)).toString();
function trip(id, description, command, verify, name = fixtureName) {
  test(id + ' ' + description, () => {
    const input = readFileSync(fixture(name));
    const session = open(name, input);
    const edit = command(session);
    const { changed, changedParts, changedNodeIds } = session.apply(edit);
    assert.equal(changed, true);
    assert.ok(changedParts.length);
    assert.ok(changedNodeIds.length);
    verify(session, input);
    assert.ok(session.undo());
    assert.deepEqual(session.serialize(), input);
    assert.ok(session.redo());
    const saved = session.serialize();
    const reopened = open(name, saved);
    verify(reopened, input);
    assert.deepEqual(readFileSync(fixture(name)), input);
    writeFileSync(join(output, id.toLowerCase() + '-' + basename(name)), saved);
  });
}

trip('DOCX-E166', 'sort numeric rows, retain header, ties and native IDs', session => ({
  kind: 'word.sortTableRows', tableId: pressure(session).id, column: 1, order: 'ascending', dataType: 'number',
}), (session, original) => {
  const table = pressure(session);
  assert.deepEqual(cells(table).map(row => row.slice(0, 2)), [
    ['Checkpoint', 'Pressure'], ['Canal east', '9'], ['Canal north', '14'], ['Canal yard', '14'], ['Canal west', '26'],
  ]);
  assert.equal(table.rows[0].repeatHeader, true);
  assert.equal(table.rows[1].cells[0].blocks[0].id, 'word:para:43000110');
  assert.deepEqual(session.readPart('word/styles.xml'), open(fixtureName, original).readPart('word/styles.xml'));
});
trip('DOCX-E167', 'convert tabs across two source paragraphs while keeping run styles', session => ({
  kind: 'word.convertTextToTable', ...range(session, 'Bay X', 'Bay Y'), separator: 'tab',
}), session => {
  const table = blocks(session).find(block => block.type === 'table' && !block.caption);
  assert.deepEqual(cells(table), [['Bay X', '13'], ['Bay Y', '8']]);
  assert.equal(table.rows[0].cells[0].blocks[0].runs[0].bold, true);
  assert.equal(table.rows[0].cells[1].blocks[0].runs[0].italic, true);
  assert.ok(paragraph(session, 'Keep Last intake,21 unchanged.'));
});
test('partial single-paragraph conversion retains both nonselected fragments and their source markup', () => {
  const name = fixtureName;
  const session = open(name, readFileSync(fixture(name)));
  const id = paragraph(session, 'Keep ').id;
  session.apply({ kind: 'word.convertTextToTable', startParagraphId: id, endParagraphId: id, startOffset: 5, endOffset: 19, separator: 'comma' });
  const saved = open(name, session.serialize());
  const table = blocks(saved).find(node => node.type === 'table' && !node.caption);
  assert.deepEqual(cells(table), [['Last intake', '21']]);
  assert.equal(table.rows[0].cells[0].blocks[0].runs[0].bold, true);
  assert.equal(paragraph(saved, 'Keep ').id, id);
  assert.equal(paragraph(saved, ' unchanged.').text, ' unchanged.');
});
trip('DOCX-E168', 'turn a native table into tab-separated paragraphs', session => ({
  kind: 'word.convertTableToText', tableId: pressure(session).id, separator: 'tab',
}), session => {
  assert.equal(pressure(session), undefined);
  assert.ok(paragraph(session, 'Canal east\t9\tNew packing'));
  assert.equal(paragraph(session, 'Checkpoint\tPressure\tInspection').id, 'word:para:43000100');
  assert.match(xml(session), /<w:tab\/>/u);
});
trip('DOCX-E055', 'create XML grid and native cells from tabular clipboard text', session => ({
  kind: 'word.pasteTable', afterParagraphId: paragraph(session, 'Archive this').id, text: 'Reading\tValve\r\n13\tNorth\r\n18\t',
}), session => {
  const table = blocks(session).filter(block => block.type === 'table').at(-1);
  assert.deepEqual(cells(table), [['Reading', 'Valve'], ['13', 'North'], ['18', '']]);
  assert.deepEqual(table.columnWidths, [120, 120]);
  assert.match(xml(session), /<w:tblGrid><w:gridCol[^>]*\/><w:gridCol[^>]*\/><\/w:tblGrid>/u);
});
trip('DOCX-E113', 'reorder paragraphs stably without regenerating their native IDs', session => ({
  kind: 'word.sortParagraphs', ...range(session, 'Depot C', 'Depot B'), order: 'ascending', dataType: 'text',
}), session => {
  assert.deepEqual(blocks(session).filter(block => block.text?.startsWith('Depot')).map(block => [block.text.slice(0, 7), block.id]), [
    ['Depot A', 'word:para:43000003'], ['Depot B', 'word:para:43000004'], ['Depot C', 'word:para:43000002'],
  ]);
});
trip('DOCX-E223', 'insert two lines into a native rich text content control', () =>
  newControl('rich-text', { title: 'Meter observation', value: 'Line inspected\nValve cleared' }), session => {
  const item = control(session, 'Meter observation');
  assert.equal(item.type, 'rich-text');
  assert.equal(item.text, 'Line inspected\nValve cleared');
  assert.match(xml(session), /<w:richText\/>/u);
  assert.equal(item.valueAst.name, 'sdtContent');
});
trip('DOCX-E226', 'update list labels and preserve original option IDs with a new selected value', session => ({
  kind: 'word.updateContentControlOptions', contentControlId: control(session, '4301').contentControlId,
  options: [{ value: 'continue', displayText: 'Resume service' }, { value: 'hold', displayText: 'On standby' },
    { value: 'inspect', displayText: 'Inspect again' }], selectedValue: 'hold',
}), session => {
  assert.deepEqual(control(session, '4301').listItems.map(item => item.value), ['continue', 'hold', 'inspect']);
  assert.equal(control(session, '4301').selectedValue, 'hold');
  assert.equal(control(session, '4301').text, 'On standby');
});
trip('DOCX-E227', 'insert checked state and source glyphs from the Word checkbox namespace', () =>
  newControl('checkbox', { title: 'Seal accepted', checked: true }), session => {
  const item = control(session, 'Seal accepted');
  assert.equal(item.type, 'checkbox');
  assert.equal(item.checked, true);
  assert.equal(item.text, '☒');
  assert.match(xml(session), /<w14:checkedState w14:val="2612"[^>]*\/>.*<w14:uncheckedState w14:val="2610"/su);
});
trip('DOCX-E228', 'wrap an actual native image relationship in a picture control', () =>
  newControl('picture', { title: 'Gauge image', fileName: 'gauge.png', mimeType: 'image/png',
    base64: readFileSync(join(source, 'files', 'monalisa-500x500.png')).toString('base64'), width: 88, height: 88 }), session => {
  const item = control(session, 'Gauge image');
  assert.equal(item.type, 'picture');
  assert.match(xml(session), /<w:picture\/>[\s\S]+<a:blip r:embed="[^"]+"/u);
  assert.deepEqual(session.readPart('word/media/gauge.png'), readFileSync(join(source, 'files', 'monalisa-500x500.png')));
  assert.match(xml(session, 'word/_rels/document.xml.rels'), /Target="media\/gauge\.png"/u);
});
trip('DOCX-E229', 'insert a glossary building block with native category and formatting', () =>
  newControl('building-block', { title: 'Gate release note', glossaryName: 'Gate release note' }), (session, input) => {
  const item = control(session, 'Gate release note');
  assert.equal(item.type, 'building-block');
  assert.deepEqual(item.buildingBlock, { gallery: 'autoText', category: 'Shift handover', unique: false });
  assert.equal(paragraph(session, 'Gate release note').runs[0].bold, true);
  assert.ok(paragraph(session, 'Dispatch confirms'));
  assert.deepEqual(session.readPart('word/glossary/document.xml'), open(fixtureName, input).readPart('word/glossary/document.xml'));
});
trip('DOCX-E230', 'insert a repeat item with independent paragraph and control identities', session => ({
  kind: 'word.insertRepeatingSectionItem', contentControlId: control(session, '4302').contentControlId, itemIndex: 0, position: 'after',
}), session => {
  assert.equal(control(session, '4302').repeatingSection.itemCount, 3);
  const items = blocks(session).filter(block => block.text?.startsWith('Assignment'));
  assert.deepEqual(items.map(block => block.text), ['Assignment North intake', 'Assignment ', 'Assignment South intake']);
  assert.equal(new Set(items.map(block => block.id)).size, 3);
  const ids = word(session).contentControls.map(item => item.id);
  assert.equal(new Set(ids).size, ids.length);
  assert.equal(xml(session).match(/<w15:repeatingSectionItem\/>/gu).length, 3);
});
trip('DOCX-P151', 'keep conditional table regions and authored mask on roundtrip', boldMarker, session => {
  assert.equal(pressure(session).look.lastRow, true);
  assert.equal(pressure(session).rowBandSize, 2);
  assert.equal(pressure(session).rows[0].conditionalRegion.flags.firstRow, true);
  assert.equal(pressure(session).rows[0].conditionalRegion.flags.lastRow, false);
  assert.match(xml(session), /<w:cnfStyle w:val="100000000000"\/>/u);
});
trip('DOCX-R051', 'retain table style colors for first and last rows and two consecutive bands', boldMarker, session => {
  const table = paint(session).find(block => block.caption === 'Pressure readings');
  assert.deepEqual(table.rows.map(row => row.cells[0].shading.fill), ['#D8E5EA', '#F0F5F6', '#F0F5F6', '#F5F0E6', '#E2EEE4']);
  assert.equal(table.rows[0].cells[0].blocks[0].runs[0].bold, true);
  assert.equal(table.rows.at(-1).cells[0].blocks[0].runs[0].italic, true);
});
trip('DOCX-E027', 'apply formatting and a dependent table edit as one native undo step', session => {
  const change = boldMarker(session);
  return { kind: 'document.batch', commands: [change, { kind: 'word.sortTableRows', tableId: pressure(session).id, column: 1, order: 'ascending', dataType: 'number' }] };
}, session => {
  assert.equal(paragraph(session, 'Maintenance packet').runs[0].bold, true);
  assert.equal(cells(pressure(session))[1][0], 'Canal east');
});
test('an invalid later edit leaves a structural table batch unchanged', () => {
  const original = readFileSync(fixture(fixtureName));
  const session = open(fixtureName, original);
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [boldMarker(session), {
    kind: 'word.sortTableRows', tableId: pressure(session).id, column: 99, order: 'ascending', dataType: 'number',
  }] }), /rectangular DOCX table/u);
  assert.deepEqual(session.serialize(), original);
  assert.equal(session.state().canUndo, false);
});

const historyFixture = 'docx-44-gate-station-change-register.docx';
const pairedFixture = 'docx-26-tide-gate-revision-batches.docx';
const commentsFixture = 'docx-27-spillway-relay-comment-threads.docx';
const formatTitle = session => ({ kind: 'word.setRunFormat', paragraphId: blocks(session)[0].id, startOffset: 0, endOffset: 3, format: { italic: true } });
const revision = (session, id) => word(session).revisions.find(item => item.id === id);
const comment = (session, id) => word(session).comments.find(item => item.id === id);
const prior = (session, id, key, name = 'val') => revision(session, id).previousProperties.children
  .find(node => node.name === key).attributes.find(item => item.name === name).value;
const settings = session => word(session).settings;
const reviewTrip = (id, description, verify, name = historyFixture, command = formatTitle) => trip('DOCX-' + id, description, command, verify, name);
reviewTrip('P140', 'read active and disabled legacy line-metrics switches', session => {
  assert.equal(settings(session).legacyCompatibility.noLeading, true);
  assert.equal(settings(session).legacyCompatibility.usePrinterMetrics, false);
});
reviewTrip('P141', 'read legacy Word 6 and Word 97 line-breaking directives', session => {
  assert.equal(settings(session).legacyCompatibility.lineWrapLikeWord6, true);
  assert.equal(settings(session).legacyCompatibility.useWord97LineBreakRules, true);
});
reviewTrip('P179', 'read native East Asian spacing and locale-specific prohibited characters', session => {
  assert.equal(settings(session).flags.strictFirstAndLastChars, true);
  assert.equal(word(session).characterSpacingControl, 'compressPunctuation');
  assert.deepEqual(settings(session).lineBreaking, { noLineBreaksBefore: { language: 'ja-JP', characters: '、。' },
    noLineBreaksAfter: { language: 'ja-JP', characters: '（［' } });
});
reviewTrip('P183', 'keep the legacy physical page background marker and effective original color', session => {
  assert.equal(word(session).pageBackground, 'F3EEE5');
  assert.match(xml(session), /<w:background w:color="F3EEE5"\/>/u);
});
reviewTrip('P194', 'read extended Transitional encryption-provider fields on the protection record', session => {
  const protection = settings(session).documentProtection;
  assert.equal(protection.cryptProvider, 'Office Fixture Provider');
  assert.equal(protection.algIdExt, '00000002');
  assert.equal(protection.algIdExtSource, 'Legacy gate register');
  assert.equal(protection.cryptProviderTypeExt, '00000001');
  assert.equal(protection.cryptProviderTypeExtSource, 'Office store');
});
reviewTrip('P195', 'use the actual Microsoft compatibility setting namespace for the effective mode', session => {
  assert.equal(settings(session).compatibilityMode, '14');
  assert.ok(settings(session).compatibility.some(entry => entry.uri === 'urn:gate:testing' && entry.value === '99'));
});
reviewTrip('P222', 'retain edit restriction, enforcement toggle and formatting flag', session => {
  assert.deepEqual(['forms', false, true], ['edit', 'enforcement', 'formatting'].map(key => settings(session).documentProtection[key]));
});
reviewTrip('P229', 'read the original run color and maintain the displayed changed color', session => {
  assert.equal(revision(session, '4401').type, 'run-format');
  assert.equal(prior(session, '4401', 'color'), '8A263E');
  assert.equal(paragraph(session, 'The redline').runs[0].color, '#216850');
});
reviewTrip('P230', 'retain the original paragraph alignment as a native revision snapshot', session => {
  assert.equal(revision(session, '4402').type, 'paragraph-format');
  assert.equal(prior(session, '4402', 'jc'), 'right');
  assert.equal(paragraph(session, 'Alignment updated').paragraphFormat.alignment, 'center');
});
reviewTrip('P231', 'retain distinct prior table, row and cell formatting snapshots', session => {
  assert.deepEqual(['4403', '4404', '4405'].map(id => revision(session, id).type), ['table-format', 'row-format', 'cell-format']);
  assert.equal(prior(session, '4403', 'jc'), 'left');
  assert.equal(prior(session, '4404', 'trHeight'), '480');
  assert.equal(prior(session, '4405', 'shd', 'fill'), 'E8CBD2');
});
reviewTrip('P232', 'resolve correct current page section while retaining the historical portrait and landscape variants', session => {
  assert.equal(revision(session, '4406').type, 'section-format');
  assert.equal(prior(session, '4406', 'pgSz', 'orient'), 'landscape');
  assert.equal(word(session).sections.length, 1);
  assert.equal(word(session).sections[0].pageLayout.margins.left, 63);
  assert.equal(session.preview({ reviewMode: 'original' }).word.sections[0].pageLayout.orientation, 'landscape');
}, historyFixture, () => ({ kind: 'word.setSectionLayout', sectionId: 'word:section:0', margins: { left: 63 } }));
reviewTrip('P228', 'pair each authored move with its exact counterpart', session => {
  assert.deepEqual(['621', '623', '632', '637'].map(id => revision(session, id).pairedRevisionId), ['623', '621', '637', '632']);
}, pairedFixture);
reviewTrip('V014', 'save the move group metadata when formatting a different paragraph', session => {
  assert.deepEqual(revision(session, '632').moveMembers.map(member => member.id), ['631', '632', '633', '634']);
  assert.equal(revision(session, '637').pairedRevisionId, '632');
  assert.match(xml(session), /<w:moveFromRangeStart[^>]*w:name="RelocatedInspectionSteps"/u);
  assert.match(xml(session), /<w:moveToRangeStart[^>]*w:name="RelocatedInspectionSteps"/u);
}, pairedFixture);
reviewTrip('P113', 'preserve different paragraph ends and offsets for a cross-paragraph comment', session => {
  const item = comment(session, '7');
  assert.deepEqual([item.startParagraphId, item.startOffset, item.endParagraphId, item.endOffset],
    ['word:para:2700010D', 20, 'word:para:2700010E', 21]);
}, commentsFixture);
reviewTrip('P233', 'identify authors and initials of original comments and different reply authors', session => {
  assert.deepEqual(['42', '43', '7'].map(id => [comment(session, id).author, comment(session, id).initials]),
    [['Dara Voss', 'DV'], ['Miles Hart', 'MH'], ['Asha Reed', 'AR']]);
}, commentsFixture);
reviewTrip('P235', 'resolve reply threads by native comment paragraph relationships', session => {
  assert.deepEqual(['43', '44', '18'].map(id => comment(session, id).replyToCommentId), ['42', '42', '14']);
}, commentsFixture);
reviewTrip('P236', 'interpret multiple authored completion values and retain open comment state', session => {
  assert.deepEqual(['42', '14', '7'].map(id => Boolean(comment(session, id).resolved)), [false, true, true]);
}, commentsFixture);
