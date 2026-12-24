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
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import test from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { parseOoxmlXml, serializeOoxmlXml } from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js';
import { readOoxmlArchive } from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';
import { sheetAddress, sheetAxes, sheetColumn } from '../dist/tree/node_modules/@mokrew/document/dist/sheet-layout.js';
import { create as pptxFormat } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/format.js';
import { create as xlsxFormat } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/format.js';
import { createBlankPptx } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/blank.js';
import { createBlankXlsx } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/blank.js';
import { createSheetPrintLayout } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/ast/printLayout.js';
import { parseXlsxWorksheetModel } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/worksheetModel.js';

const sampleBytes = (name, blank) => process.env.MOKREW_TEST_FIXTURES
  ? readFile(resolve(process.env.MOKREW_TEST_FIXTURES, 'files', name))
  : blank();

test('worksheet offsets find the last address without allocating the full grid', () => {
  const { rows, columns } = sheetAxes({
    defaultRowHeight: 15, defaultColumnWidth: 8,
    rows: [{ row: 2, hidden: true }, { row: 3, height: 30 }],
    columns: [{ min: 2, max: 4, hidden: true }],
  });
  assert.equal(rows.offset(2), 20);
  assert.equal(rows.size(2), 0);
  assert.equal(rows.at(20), 3);
  assert.equal(rows.offset(4), 60);
  assert.equal(rows.at(rows.total - 1), 1_048_576);
  assert.equal(columns.at(columns.offset(2)), 5);
  assert.equal(columns.at(columns.total - 1), 16_384);
  assert.deepEqual(sheetAddress('$XFD$1048576'), { row: 1_048_576, column: 16_384 });
  assert.equal(sheetColumn(16_384), 'XFD');
  assert.equal(sheetAddress('XFE1'), undefined);
});

test('worksheet fractionally positioned rows round-trip at their exact boundaries', () => {
  const { rows } = sheetAxes({
    defaultRowHeight: 15,
    rows: [
      { row: 1, height: 32 }, { row: 2, height: 15 }, { row: 3, height: 23 }, { row: 4, height: 15 }, { row: 5, height: 15 },
      { row: 31, hidden: true }, { row: 32, hidden: true },
    ],
  });
  for (const index of [4, 25, 26, 27, 28, 29, 30, 500, 1_048_576]) {
    const start = rows.offset(index);
    assert.equal(rows.at(start), index, 'exact row boundary for row ' + index);
    assert.equal(rows.at(start - .001), index - 1, 'just before row ' + index);
  }
  assert.equal(rows.at(rows.offset(31)), 33);
  assert.equal(rows.at(rows.offset(31) - .001), 30);
});

test('worksheet print layout respects the print area, manual bands, labels and repeated visible headers', () => {
  const source = {
    name: 'Plan, Q',
    maxRow: 500,
    maxColumn: 40,
    fitToPage: false,
    area: "'Plan, Q'!$B$2:$D$12",
    titles: "'Plan, Q'!$1:$1,'Plan, Q'!$A:$A",
    layout: { defaultRowHeight: 15, defaultColumnWidth: 8,
      rows: [{ row: 4, hidden: true }], columns: [{ min: 3, max: 3, hidden: true }] },
    printSettings: {
      margins: { left: .2, right: .2, top: .2, bottom: .2, header: .1, footer: .1 },
      pageSetup: { paperWidth: { value: 4, unit: 'in' }, paperHeight: { value: 4, unit: 'in' },
        firstPageNumber: 7, useFirstPageNumber: true, scale: 100 },
      rowBreaks: { breaks: [{ manual: true, position: 5 }] },
      columnBreaks: { breaks: [{ manual: true, position: 3 }] },
      headerFooter: { oddHeader: { raw: '&C&A &P / &N' }, oddFooter: { raw: '&RAppendix' } },
      options: { headings: true, gridLines: true },
    },
  };
  const layout = createSheetPrintLayout(source);
  const indexes = entries => entries.map(item => item.index);
  assert.equal(layout.count, 4);
  const page1 = layout.page(1);
  assert.deepEqual(indexes(page1.rows), [1, 2, 3, 5]);
  assert.deepEqual(indexes(page1.columns), [1, 2]);
  assert.equal(page1.width, 384);
  assert.equal(page1.height, 384);
  assert.equal(page1.header, 'Plan, Q 7 / 4');
  assert.equal(page1.footer, 'Appendix');
  assert.equal(page1.gridLines, true);
  assert.equal(page1.headings, true);
  assert.deepEqual(indexes(layout.page(2).rows), [1, 6, 7, 8, 9, 10, 11, 12]);
  assert.deepEqual(indexes(layout.page(4).columns), [1, 4]);
  assert.equal(layout.page(99).index, 4);
  const across = createSheetPrintLayout({ ...source, printSettings: { ...source.printSettings,
    pageSetup: { ...source.printSettings.pageSetup, pageOrder: 'overThenDown' } } });
  assert.deepEqual(indexes(across.page(2).rows), [1, 2, 3, 5]);
  assert.deepEqual(indexes(across.page(2).columns), [1, 4]);
});

test('presentation can add and duplicate slides when relationship namespaces are declared locally', async () => {
  const entries = unzipSync(await sampleBytes('sample1.pptx', createBlankPptx));
  const part = 'ppt/presentation.xml';
  const xml = parseOoxmlXml(strFromU8(entries[part]));
  const root = xml.children.find(child => child.kind === 'element');
  const declaration = root.attributes.find(attribute => attribute.name.qualifiedName === 'xmlns:r');
  assert.ok(declaration, 'the source has a shared relationship namespace to relocate');
  root.attributes = root.attributes.filter(attribute => attribute !== declaration);
  function visit(node) {
    if (node.kind !== 'element') return;
    if (node.attributes.some(attribute => attribute.name.prefix === 'r')) node.attributes.push(declaration);
    for (const child of node.children) visit(child);
  }
  visit(root);
  entries[part] = strToU8(serializeOoxmlXml(xml));
  const engine = pptxFormat();
  const input = { id: 'slides', name: 'locally-bound.pptx', bytes: zipSync(entries), history: [], cursor: 0, cleanCursor: 0 };
  try {
    await engine.open(input);
    const { presentation: initial } = await engine.project(input.id, {});
    engine.apply(input.id, { kind: 'presentation.addSlide', name: 'Fresh slide' });
    engine.apply(input.id, { kind: 'presentation.duplicateSlide', slideId: initial.slides[0].id });
    const serialized = await engine.serialize(input.id, false);
    engine.close(input.id);
    await engine.open({ ...input, bytes: serialized });
    const { presentation: result } = await engine.project(input.id, {});
    assert.equal(result.slides.length, initial.slides.length + 2);
    assert.ok(result.slides.some(slide => slide.name === 'Fresh slide'));
  } finally {
    await engine.release();
  }
});

test('worksheet notes keep their anchors across standard and legacy VML namespaces', async () => {
  const namespace = 'urn:schemas-microsoft-com:office:excel';
  const legacyNamespace = 'http://schemas.microsoft.com/office/excel/2006/main';
  const input = { id: 'notes', name: 'notes.xlsx', bytes: await sampleBytes('sample1.xlsx', createBlankXlsx),
    history: [], cursor: 0, cleanCursor: 0 };
  const engine = xlsxFormat();
  const note = { kind: 'sheet.setComment', author: 'Reviewer', text: { kind: 'plain', text: 'Check the reading.' } };
  const project = async () => (await engine.project(input.id, {})).workbook.sheets[0];
  try {
    await engine.open(input);
    const { id: sheetId } = await project();
    engine.apply(input.id, { ...note, sheetId, cell: 'P4' });
    const entries = unzipSync(await engine.serialize(input.id, false));
    engine.close(input.id);
    const part = Object.keys(entries).find(name => name.endsWith('.vml'));
    assert.ok(part);
    const xml = strFromU8(entries[part]);
    assert.ok(xml.includes(namespace));
    const alternatePrefix = xml.replace('xmlns:x=', 'xmlns:note=').replace(/(<\/?)(x:)/gu, '$1note:');
    for (const uri of [namespace, legacyNamespace]) {
      entries[part] = strToU8(alternatePrefix.replace(namespace, uri).replace(/\sid="_x0000_s\d+"/u, ''));
      await engine.open({ ...input, bytes: zipSync(entries) });
      assert.equal((await project()).comments.find(item => item.ref === 'P4').anchor.from.row, 3);
      engine.apply(input.id, { ...note, sheetId, cell: 'P4', visible: true });
      engine.apply(input.id, { ...note, sheetId, cell: 'Q5' });
      engine.apply(input.id, { kind: 'sheet.insertRows', sheetId, beforeRow: 4, count: 1 });
      const preserved = await engine.serialize(input.id, false);
      engine.close(input.id);
      await engine.open({ ...input, bytes: preserved });
      const { comments } = await project();
      assert.equal(comments.find(item => item.ref === 'P5').visible, true);
      assert.equal(comments.find(item => item.ref === 'P5').anchor.from.row, 4);
      assert.equal(comments.find(item => item.ref === 'Q6').text, 'Check the reading.');
      engine.close(input.id);
    }
  } finally {
    await engine.release();
  }
});

test('an empty styled string cell does not block editing its worksheet', async () => {
  const entries = unzipSync(await sampleBytes('sample1.xlsx', createBlankXlsx));
  const part = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(entries[part]).replace(/<sheetData\s*\/>/u, '<sheetData></sheetData>');
  assert.match(xml, /<\/sheetData>/u);
  entries[part] = strToU8(xml.replace(/<dimension ref="[^"]+"/u, '<dimension ref="A1:E392"')
    .replace('</sheetData>', '<row r="392"><c r="A392" s="0" t="str"/></row></sheetData>'));
  const engine = xlsxFormat();
  const input = { id: 'empty', name: 'styled-blank.xlsx', bytes: zipSync(entries), history: [], cursor: 0, cleanCursor: 0 };
  try {
    await engine.open(input);
    const { workbook } = await engine.project(input.id, {});
    const sheet = workbook.sheets[0].id;
    const { rows } = await engine.project(input.id, { sheet, rowStart: 392, columnStart: 1, rowCount: 1, columnCount: 1 });
    assert.equal(rows[0].cells[0].value, '');
    engine.apply(input.id, { kind: 'sheet.setCell', sheet, cell: 'A1', value: 'New title' });
    const saved = unzipSync(await engine.serialize(input.id, false));
    assert.match(strFromU8(saved[part]), /<c r="A392" s="0" t="str"\s*\/>/u);
  } finally {
    await engine.release();
  }
});

test('threaded reviews accept authors without provider credentials and retain replies', async () => {
  const input = { id: 'review', name: 'review.xlsx', bytes: await sampleBytes('sample1.xlsx', createBlankXlsx),
    history: [], cursor: 0, cleanCursor: 0 };
  const engine = xlsxFormat();
  const comment = { kind: 'sheet.addThreadedComment', cell: 'P4', createdAt: '2026-12-01T00:00:00.000Z' };
  try {
    await engine.open(input);
    const { workbook } = await engine.project(input.id, {});
    const sheetId = workbook.sheets[0].id;
    engine.apply(input.id, { ...comment, sheetId, text: 'Review', author: { displayName: 'Author', userId: 'Author', providerId: 'None' } });
    const original = await engine.serialize(input.id, false);
    const parentId = parseXlsxWorksheetModel(readOoxmlArchive(original), sheetId).threadedComments[0].id;
    engine.close(input.id);
    const entries = unzipSync(original);
    for (const part of Object.keys(entries).filter(name => /\/(persons|threadedComments)\//u.test(name))) {
      entries[part] = strToU8(strFromU8(entries[part])
        .replace('xmlns=', 'xmlns:review=')
        .replace(/<(\/?)(personList|person|ThreadedComments|threadedComment|text)(?=[\s/>])/gu, '<$1review:$2')
        .replace(/ (?:userId|providerId)="[^"]+"/gu, ''));
    }
    await engine.open({ ...input, bytes: zipSync(entries) });
    engine.apply(input.id, { ...comment, sheetId, parentId, text: 'Reply', author: { displayName: 'Reviewer', userId: 'Reviewer', providerId: 'None' } });
    const { persons, reviewConversations } = parseXlsxWorksheetModel(readOoxmlArchive(await engine.serialize(input.id, false)), sheetId);
    assert.equal(persons.find(person => person.displayName === 'Author').userId, undefined);
    assert.deepEqual(reviewConversations[0].messages.map(message => [message.text, message.author.displayName]), [
      ['Review', 'Author'], ['Reply', 'Reviewer'],
    ]);
  } finally {
    await engine.release();
  }
});
