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
import {execFileSync, spawnSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import test from 'node:test';
import {installed, packageFile} from '../document-check.mjs';
import {original} from './support/arlington-fixtures.mjs';
import {canvas, paintPage} from './support/raster.mjs';
import {dict, name, ref, open} from './support/standard-session.mjs';
import {engine, parse, out as proof, save, sha as hash} from './support/runtime.mjs';

const {createCanvas,loadImage} = canvas;
const {createPdfFile} = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {effectivePdfVersion} = await installed('document/dist/pdf/document/pdfVersion.js');
const {extractPdfAcroFormFields} = await engine('document/pdfAcroformStructure');
const {parsePdfXfdfFields, serializePdfXfdfFields} = await engine('document/pdfXfdf');
const {pdfHelveticaWinAnsiWidths} = await engine('font/pdfFontMetrics');
const {pdfPredefinedEncodingNames} = await engine('font/pdfStandardEncodingTables');
const qpdf=packageFile('sand.process/qpdf/bin/qpdf');
const stream = (data, entries = {}) => ({ kind: 'stream', dict: dict(entries), data: Buffer.from(data) });
const ink = '.12 .22 .30';
const paper = '.94 .96 .97';
const accent = '.10 .47 .43';
const textWidgetStyle = { Border: [0, 0, 1], MK: dict({ BG: [.94, .96, .97], BC: [.12, .22, .30] }) };
const da = '/Body 14 Tf ' + ink + ' rg';
const historicalValue = 'INTAKE 51';
const reopenedHistoricalValue = 'INTAKE 08';
const choiceValue = 'North quay';
const defaultStyle = 'font: 14pt Helvetica; color: #1f384d';
const richValue = '<body xmlns="http://www.w3.org/1999/xhtml" xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/" xfa:contentType="text/html" xfa:spec="3.3"><p>North quay</p></body>';
const pressValue = name('IgnoredCurrent');
const pressDefault = name('IgnoredDefault');
const text = (value, x, y, size = 14, rgb = ink) => `${rgb} rg BT /Body ${size} Tf ${x} ${y} Td (${value}) Tj ET`;
const block = (x, y, width, height, rgb) => `${rgb} rg ${x} ${y} ${width} ${height} re f`;
const fieldWidths = pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding);
const cases = [
  {
    file: 'pdf12-harbor-widget-children.pdf', version: '1.2', kind: 'historical', rows: ['AnnotWidget.Kids'],
    authorities: ['Adobe PDF Reference, November 27, 1996, §6.15.4 Table 6.48 and §6.15.5'],
    urls: ['https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.2.pdf#page=121'],
  },
  {
    file: 'pdf20-harbor-choice-and-pushbutton.pdf', version: '2.0', kind: 'modern',
    rows: ['FieldBtnPush.V', 'FieldBtnPush.DV', 'FieldChoice.DS', 'FieldChoice.RV'],
    authorities: ['ISO 32000-2:2020 §12.7.4.3 Table 228 and §12.7.5.4',
      'ISO 32000-2:2020 §12.7.5.2.1 Table 229 and approved erratum to §12.7.5.2.2',
      'Adobe PDF Reference 1.5 Table 8.62 and §8.6.2 Rich Text Strings'],
    urls: ['https://pdfa.org/resource/iso-32000-2/',
      'https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#H12.7.5.2.2',
      'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.5_v6.pdf#page=640'],
  },
];

function createFixture({ version, kind }, producer) {
  const objects = [];
  function add(value) {
    const reference = ref(objects.length + 1);
    objects.push({ ref: reference, value });
    return reference;
  }
  function set(reference, entries) {
    objects[reference.objectNumber - 1].value = dict(entries);
  }
  const catalog = add(null);
  const pages = add(null);
  const page = add(null);
  const fontDescriptor = add(dict({ Type: name('FontDescriptor'), FontName: name('Helvetica'), Flags: 32,
    FontBBox: [-166, -225, 1000, 931], ItalicAngle: 0, Ascent: 718, Descent: -207, CapHeight: 718, StemV: 88 }));
  const font = add(dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica'), Encoding: name('WinAnsiEncoding'),
    FontDescriptor: fontDescriptor, FirstChar: 32, LastChar: 255, Widths: fieldWidths }));
  const resources = dict({ Font: dict({ Body: font }) });
  const form = add(null);
  const title = kind === 'historical' ? 'Arrival station record' : 'Departure assignment';
  const fields = [];
  const annotations = [];
  const refs = {};
  const labels = [];
  function appearance(value, width, background, choice, textWidget) {
    return add(stream([
      'q', block(0, 0, width, 32, background), `${ink} RG 1 w .5 .5 ${width - 1} 31 re S`,
      ...(choice ? [`${ink} rg ${width - 23} 18 m ${width - 11} 18 l ${width - 17} 13 l h f`] : []),
      '/Tx BMC', 'q', text(value, textWidget ? 2 : 9, textWidget ? 16 : 10, 14, background === accent ? '1 1 1' : ink), 'Q', 'EMC', 'Q', '',
    ].join('\n'), { Type: name('XObject'), Subtype: name('Form'), FormType: 1,
      ...(version === '1.2' ? { Matrix: [1, 0, 0, 1, 0, 0] } : {}), BBox: [0, 0, width, 32], Resources: resources }));
  }
  function widget(target, y, caption, value, entries, width = 240, background = paper) {
    labels.push(text(caption, 40, y + 43));
    annotations.push(target);
    const textWidget = entries.FT?.value === 'Tx' || Boolean(entries.Parent);
    const normal = appearance(value, width, background, entries.FT?.value === 'Ch', textWidget);
    set(target, { Type: name('Annot'), Subtype: name('Widget'), Rect: [40, y, 40 + width, y + 32], F: 4,
      ...(version === '2.0' ? { P: page } : {}), ...(textWidget ? textWidgetStyle : {}), AP: dict({ N: normal }), ...entries });
  }
  if (kind === 'historical') {
    refs.start = add(null);
    refs.copy = add(null);
    fields.push(refs.start);
    widget(refs.start, 155, 'Control desk', historicalValue, {
      FT: name('Tx'), T: 'ArrivalCode', Kids: [refs.copy], V: historicalValue, DV: 'INTAKE 00', DA: da, DR: resources,
    });
    widget(refs.copy, 73, 'Dispatch copy', historicalValue, { Parent: refs.start });
  } else {
    refs.choice = add(null);
    refs.desk = add(null);
    refs.push = add(null);
    fields.push(refs.choice, refs.desk, refs.push);
    widget(refs.choice, 198, 'Departure berth', choiceValue, {
      FT: name('Ch'), Ff: (1 << 17) | (1 << 18), T: 'Berth', V: choiceValue, DV: 'South basin',
      Opt: [choiceValue, 'South basin', 'East pier'], DA: da, DS: defaultStyle, RV: richValue,
    });
    widget(refs.desk, 123, 'Desk assignment', 'Desk 14', { FT: name('Tx'), T: 'Desk', V: 'Desk 14', DV: 'Desk 08', DA: da });
    widget(refs.push, 48, 'Dispatch controls', 'Reset desk', {
      FT: name('Btn'), Ff: 1 << 16, T: 'ResetDesk', H: name('P'),
      MK: dict({ CA: 'Reset desk' }), V: pressValue, DV: pressDefault,
      A: dict({ S: name('ResetForm'), Fields: ['Desk'] }),
    }, 162, accent);
  }
  const poster = stream([
    block(0, 0, 520, 340, '1 1 1'), block(0, 278, 520, 62, ink), text(title, 40, 303, 22, '1 1 1'),
    ...labels, block(40, 26, 440, 1, paper), text('Harbor operations', 40, 12, 9), '',
  ].join('\n'));
  set(catalog, { Type: name('Catalog'), Pages: pages, AcroForm: form });
  set(pages, { Type: name('Pages'), Kids: [page], Count: 1 });
  set(page, { Type: name('Page'), Parent: pages, MediaBox: [0, 0, 520, 340], Resources: resources,
    Contents: add(poster), Annots: annotations });
  set(form, { Fields: fields, DR: resources, DA: da });
  const info = add(dict({ Title: title, Producer: producer }));
  return { bytes: createPdfFile(objects, catalog, info, version), refs };
}

function fieldMap(model) {
  return new Map(extractPdfAcroFormFields(model).map(field => [field.name, field]));
}

function checkQpdf(file, mergedWidget) {
  const result = spawnSync(qpdf, ['--check', file], { encoding: 'utf8' });
  if (result.error) throw result.error;
  if (result.status === 0) return null;
  const warning = `object ${mergedWidget?.objectNumber} 0 at offset`;
  const lines = result.stderr.trim().split('\n');
  // qpdf's modern form traversal looks for widgets beneath a field with Kids.
  assert.ok(mergedWidget && result.status === 3 && lines.length === 2 && lines[0].includes(warning)
    && lines[0].endsWith('this widget annotation is not reachable from /AcroForm in the document catalog')
    && lines[1] === 'qpdf: operation succeeded with warnings', result.stderr);
  return 'qpdf follows the children of the merged PDF 1.2 field and reports its own Widget as unreachable.';
}

function assertHistorical(model, refs, edited) {
  const parent = model.resolve(refs.start).entries;
  const child = model.resolve(refs.copy).entries;
  const value = edited ? reopenedHistoricalValue : historicalValue;
  assert.deepEqual(parent.Subtype, name('Widget'));
  assert.deepEqual(parent.Kids, [refs.copy]);
  assert.deepEqual(child.Parent, refs.start);
  for (const key of ['FT', 'T', 'V', 'DV']) assert.equal(child[key], undefined);
  assert.deepEqual(model.getPages()[0].dict.entries.Annots, [refs.start, refs.copy]);
  const fields = fieldMap(model);
  assert.equal(fields.size, 1);
  const field = fields.get('ArrivalCode');
  assert.deepEqual([field.terminal, field.value, field.defaultValue], [true, value, 'INTAKE 00']);
  assert.equal(field.widgets.length, 2);
  for (const widget of field.widgets) assert.equal(widget.pageNumber, 1);
  assert.notDeepEqual(parent.AP.entries.N, child.AP.entries.N);
  for (const widget of [parent, child]) {
    const appearance = model.resolve(widget.AP.entries.N);
    assert.ok(appearance.data.includes(`(${value}) Tj`));
    assert.equal(appearance.dict.entries.FormType, 1);
    assert.deepEqual(appearance.dict.entries.Matrix, [1, 0, 0, 1, 0, 0]);
  }
  return fields;
}

function assertModern(model, refs, edited) {
  const fields = fieldMap(model);
  const choice = fields.get('Berth');
  const button = fields.get('ResetDesk');
  const rawChoice = model.resolve(refs.choice).entries;
  const rawButton = model.resolve(refs.push).entries;
  assert.deepEqual([rawChoice.DS, rawChoice.RV, rawChoice.V], [defaultStyle, richValue, choiceValue]);
  assert.deepEqual([choice.type, choice.value, choice.defaultStyle, choice.richTextValue], ['Ch', choiceValue, defaultStyle, richValue]);
  assert.deepEqual(choice.flagNames, ['Combo', 'Edit']);
  assert.equal(choice.alternateName, edited ? 'Departure berth assignment' : undefined);
  assert.deepEqual([rawButton.V, rawButton.DV], [pressValue, pressDefault]);
  assert.deepEqual(button.flagNames, ['Pushbutton']);
  assert.equal(button.widgets[0].action?.type, 'ResetForm');
  assert.deepEqual(rawButton.A.entries.Fields, edited ? [refs.desk] : ['Desk']);
  assert.equal(fields.get('Desk').value, edited ? 'Desk 08' : 'Desk 14');
  const xfdf = parsePdfXfdfFields(Buffer.from(serializePdfXfdfFields([...fields.values()])));
  assert.deepEqual([...xfdf], [['Berth', [choiceValue]], ['Desk', [edited ? 'Desk 08' : 'Desk 14']]]);
  return fields;
}

async function render(bytes, source, renderer) {
  if (renderer === 'poppler') {
    const png = execFileSync('pdftoppm', ['-r', '72', '-singlefile', '-png', source]);
    const image = await loadImage(png);
    const canvas = createCanvas(image.width, image.height);
    canvas.getContext('2d').drawImage(image, 0, 0);
    return { canvas, png };
  }
  const {canvas} = await paintPage(source, parse(bytes), 1, 1);
  return {canvas, png: canvas.toBuffer('image/png')};
}

function crop(canvas, x, y, width = 130, height = 19) {
  assert.deepEqual([canvas.width, canvas.height], [520, 340]);
  return Buffer.from(canvas.getContext('2d').getImageData(x, 340 - y - height, width, height).data);
}

function verifyPixels(kind, source, reopened) {
  function compare(y, changes) {
    const before = crop(source, 41, y);
    const after = crop(reopened, 41, y);
    const colored = bytes => bytes.filter((value, index) => index % 4 === 0 && value < 100).length;
    assert.ok(colored(before) > 45 && colored(after) > 45, `Visible field content at ${y}`);
    if (changes) {
      const pixels = before.filter((value, index) => index % 4 === 0 && Math.abs(value - after[index]) > 55).length;
      assert.ok(pixels > 20, `Updated field content at ${y}`);
      const frame = canvas => crop(canvas, 170, y + 4, 10, 10);
      for (const chrome of [frame(source), frame(reopened)]) assert.ok(chrome[0] >= 235 && chrome[0] <= 245, `Field background at ${y}`);
    } else {
      assert.deepEqual(after, before, `Unchanged field appearance at ${y}`);
    }
  }
  if (kind === 'historical') {
    compare(160, true);
    compare(78, true);
  } else {
    compare(203, false);
    compare(128, true);
    compare(53, false);
    const whiteCaption = crop(reopened, 48, 54, 110, 17);
    assert.ok(whiteCaption.filter((value, index) => index % 4 === 0 && value > 215).length > 45, 'Visible pushbutton caption');
  }
}

test('merged widgets, choice field rich values and stateless pushbuttons survive edits and XFDF export', async () => {
  const results=[];
  for (const item of cases) {
    const bytes=original('arlington-v002-form-qualifiers',item.file);
    const model=parse(bytes).model;
    const producer=model.resolve(model.trailer.entries.Info).entries.Producer;
    assert.ok(typeof producer==='string' && producer.length);
    const {bytes: generated, refs}=createFixture(item,producer);
    assert.equal(hash(generated),hash(bytes));
    const source=join(proof,item.file);
    writeFileSync(source,bytes);
    const legacy = item.kind === 'historical';
    const check = legacy ? assertHistorical : assertModern;
    assert.equal(effectivePdfVersion(model), item.version);
    const fields = check(model, refs, false);
    const sourceQpdfWarning = checkQpdf(source, legacy ? refs.start : undefined);
    const session = open(source, bytes);
    if (legacy) {
      session.apply({ operation: 'setFormFieldValue', fieldName: 'ArrivalCode', value: reopenedHistoricalValue });
    } else {
      const button = fields.get('ResetDesk');
      assert.throws(() => session.apply({ operation: 'setFormFieldValue', fieldName: button.name, value: 'OtherValue' }), /persistent value/u);
      assert.throws(() => session.apply({ operation: 'updateFormField', fieldId: button.id, defaultValue: 'OtherDefault' }), /does not store a default value/u);
      session.apply({ operation: 'updateFormField', fieldId: fields.get('Berth').id, alternateName: 'Departure berth assignment' });
      const widgetId = button.widgets[0].id;
      session.apply({ operation: 'setFormAction', fieldId: button.id, widgetId, action: 'reset', fieldNames: ['Desk'] });
      session.apply({ operation: 'executeFormAction', fieldName: button.name, widgetId });
    }
    const rewritten = Buffer.from(session.serialize());
    assert.deepEqual(rewritten.subarray(0, bytes.length), bytes);
    const stem = item.file.replace(/\.pdf$/u, '');
    const reopened = join(proof, stem + '-native-reopened.pdf');
    writeFileSync(reopened, rewritten);
    const reopenedModel = parse(readFileSync(reopened)).model;
    assert.equal(effectivePdfVersion(reopenedModel), item.version);
    check(reopenedModel, refs, true);
    const reopenedQpdfWarning = checkQpdf(reopened, legacy ? refs.start : undefined);
    const rasters = [];
    for (const renderer of ['mokrew', 'poppler']) {
      const before = await render(bytes, source, renderer);
      const after = await render(rewritten, reopened, renderer);
      verifyPixels(item.kind, before.canvas, after.canvas);
      for (const [label, result] of [['source', before], ['reopened', after]]) {
        const output = join(proof, `${stem}-${renderer}-${label}.png`);
        writeFileSync(output, result.png);
        rasters.push({ renderer, label, path: output });
      }
    }
    const rawAndSnapshotChecks = legacy
      ? ['The same merged field and Widget retains /Kids. Its unnamed child retains /Parent and both remain in /Annots.',
        'Both original Widget appearances repaint after the shared field value is edited and the PDF is reopened.']
      : ['The choice keeps optional /DS and /RV after the same dictionary is rewritten. Its declared appearance and ordinary /V remain available.',
        'The rewritten pushbutton keeps raw /V and /DV, rejects editing them as form state, exports no XFDF field and resets only the selected desk field.'];
    results.push({ status: 'verified', version: item.version, pages: 1, rows: item.rows, source, sourceSha256: hash(bytes),
      reopened, reopenedSha256: hash(rewritten), authorities: item.authorities, authorityUrls: item.urls,
      renderers: ['mokrew PDF canvas', 'Poppler'], rawAndSnapshotChecks,
      qpdfWarnings: [...new Set([sourceQpdfWarning, reopenedQpdfWarning].filter(Boolean))], rasters });
  }
  save('roundtrip',results);
});
