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
import { installed } from '../../document-check.mjs';
import { compile, engine, parse, sha } from './runtime.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef: ref, pdfDict: d, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { encodePdfTextStringHex } = await installed('document/dist/pdf/syntax/pdfTextString.js');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const typed = (kind, fields) => d({ Type: n(kind), ...fields });
const unicode = value => ({ kind: 'hex-bytes', data: Buffer.from(encodePdfTextStringHex(value), 'hex') });
const date = 'D:20261127103000Z';
export const dates = ['D:20260228091500Z', "D:20260301152736+01'00'"];
export const collection = model => model.resolve(model.catalog.entries.Collection).entries;
export const names = model => model.resolve(model.resolve(model.catalog.entries.Names).entries.EmbeddedFiles).entries.Names;

function cover(Title, subtitle, catalog, more = []) {
  const body = 'q .07 .18 .29 rg 0 242 456 115 re f 1 1 1 rg BT /F1 30 Tf 34 277 Td (' + Title +
    ') Tj ET .86 .95 .96 rg 29 112 398 90 re f .07 .18 .29 rg BT /F1 14 Tf 42 156 Td (' + subtitle +
    ') Tj ET .08 .48 .52 rg 29 53 398 29 re f Q';
  const values = [
    typed('Catalog', { Pages: ref(2), ...catalog }), typed('Pages', { Kids: [ref(5)], Count: 1 }),
    typed('Font', { Subtype: n('Type1'), BaseFont: n('Helvetica'), Encoding: n('WinAnsiEncoding') }),
    pdfStream(Buffer.from(body)),
    typed('Page', { Parent: ref(2), MediaBox: [0, 0, 456, 357], Resources: d({ Font: d({ F1: ref(3) }) }), Contents: ref(4) }),
    d({ Title, Producer: 'mokrew synthetic Arlington witness', CreationDate: date }), ...more,
  ];
  return createPdfFile(values.map((value, i) => ({ ref: ref(i + 1), value })), ref(1), ref(6), '2.0');
}

function folder(ID, Name, links, Desc) {
  return typed('Folder', { ID, Name, ...links, Desc, CreationDate: date, ModDate: date });
}

export function portfolio() {
  const survey = cover('Survey map', 'Station survey and tide observations.');
  const text = Buffer.from('Tide observations\n2026-11-27: midday reading 3.4 m.\n');
  const entries = [
    ['Survey.pdf', survey, 'application/pdf', 'Bathymetry', 'Chart: ', 'Harbor bathymetry chart'],
    ['Notes.txt', text, 'text/plain', 'Readings', 'Log: ', 'Hand-checked tide observations'],
  ];
  const objects = [], tree = [], expected = [];
  for (const [file, body, type, label, prefix, role] of entries) {
    const sequence = expected.length + 1, key = '<' + sequence + '>' + file;
    const i = objects.length + 7;
    expected.push({ key, file, type, label, prefix, role, sequence, sha256: sha(body) });
    objects.push(
      pdfStream(body, { Type: n('EmbeddedFile'), Subtype: n(type), Params: d({ Size: body.length, ModDate: date }) }),
      typed('CollectionItem', { Subject: typed('CollectionSubitem', { D: label, P: prefix }), Series: sequence }),
      typed('Filespec', { F: file, UF: file, Desc: role, EF: d({ F: ref(i), UF: ref(i) }), CI: ref(i + 1) }),
    );
    tree.push(unicode(key), ref(i + 2));
  }
  objects.push(
    folder(0, 'Harbor station', { Child: ref(14), Free: [3, 2147483647] }, 'Harbor field survey and readings'),
    folder(1, 'Survey', { Parent: ref(13), Next: ref(15) }, 'Survey charts'),
    folder(2, 'Readings', { Parent: ref(13) }, 'Collected field notes'),
    typed('Collection', {
      D: unicode(expected[0].key), View: n('D'), Folders: ref(13),
      Colors: typed('CollectionColors', { Background: [.92, .95, .96], CardBackground: [1, 1, 1],
        CardBorder: [.18, .39, .5], PrimaryText: [.07, .18, .29], SecondaryText: [.16, .35, .48] }),
      Split: typed('CollectionSplit', { Direction: n('V'), Position: 39 }),
      Sort: typed('CollectionSort', { S: [n('Series'), n('Subject')], A: [true, true] }),
      Schema: typed('CollectionSchema', {
        Name: typed('CollectionField', { Subtype: n('F'), N: 'File', O: 0 }),
        Subject: typed('CollectionField', { Subtype: n('S'), N: 'Subject', O: 1, E: true }),
        Series: typed('CollectionField', { Subtype: n('N'), N: 'Sequence', O: 2 }),
      }),
    }),
    d({ Names: tree }),
  );
  const bytes = cover('Harbor field portfolio', 'Open Survey.pdf and Notes.txt from the attachments.',
    { Names: d({ EmbeddedFiles: ref(17) }), Collection: ref(16), PageMode: n('UseAttachments') }, objects);
  return { bytes, expected };
}

export function withDates(input, indirect) {
  const ast = parse(input), { model } = ast;
  const current = collection(model);
  const Reviewed = typed('CollectionField', { Subtype: n('D'), N: 'Review date', O: 4, V: true, E: false });
  const Schema = d({ ...model.resolve(current.Schema).entries, Reviewed });
  const objects = [{ ref: model.catalog.entries.Collection, value: d({ ...current, Schema }) }];
  dates.forEach((D, i) => {
    const pointer = names(model)[2 * i + 1];
    const fields = model.resolve(pointer).entries;
    const item = typed('CollectionSubitem', { D, P: 'Reviewed ' });
    const CI = d({ ...model.resolve(fields.CI).entries, Reviewed: item });
    // FileSpecification.CI must be indirect. Keep the historical direct form as a negative case.
    if (indirect) objects.push({ ref: fields.CI, value: CI });
    else objects.push({ ref: pointer, value: d({ ...fields, CI }) });
  });
  return compile(mutate(ast, { objects }));
}
