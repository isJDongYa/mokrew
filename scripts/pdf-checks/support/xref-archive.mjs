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
import assert from 'node:assert/strict';
import { deflateSync, inflateSync } from 'node:zlib';
import { engine, parse } from './runtime.mjs';

const { parsePdfIndirectObjectAt } = await installed('document/dist/pdf/syntax/objectParser/pdfIndirectObjectParser.js');
const { PdfExternalXrefRequired } = await engine('document/pdfXref');
export const filename = 'offset-table.bin';
export const grant = bytes => ({ externalXrefFiles: new Map([[filename, bytes]]) });
const columns = 7;
const parameters = '<< /Predictor 12 /Columns 7 >>';

function encode(offsets) {
  let prior = Buffer.alloc(columns);
  const encoded = [];
  for (const [i, offset] of offsets.entries()) {
    const row = Buffer.alloc(columns);
    row[0] = i === 0 ? 0 : 1;
    row.writeUInt32BE(offset, 1);
    row.writeUInt16BE(i === 0 ? 65535 : 0, 5);
    encoded.push(2, ...row.map((v, j) => v - prior[j]));
    prior = row;
  }
  return deflateSync(Buffer.from(encoded));
}

// This historical xref layout and its invalid variants are authored as syntax fixtures.
export function archive(version, { file = '(' + filename + ')', filter = '/FlateDecode', catalog = '', inline = '' } = {}) {
  const paint = 'q .12 .29 .46 rg 0 0 220 100 re f .86 .93 .95 rg 22 41 176 16 re f Q';
  const values = [
    '<< /Type /Catalog /Pages 2 0 R ' + catalog + ' >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /Contents 4 0 R /MediaBox [0 0 220 100] /Resources <<>> >>',
    '<< /Length ' + paint.length + ' >>\nstream\n' + paint + '\nendstream',
  ];
  const offsets = [0];
  let body = '%PDF-' + version + '\n%\xe2\xe3\xcf\xd3\n';
  for (const [i, value] of values.entries()) {
    offsets.push(body.length);
    body += (i + 1) + ' 0 obj\n' + value + '\nendobj\n';
  }
  offsets.push(body.length);
  const end = Buffer.from('\nendstream\nendobj\nstartxref\n' + body.length + '\n%%EOF\n');
  function write(payload, options) {
    const header = body + '5 0 obj\n<< /Type /XRef /Size 6 /Root 1 0 R /W [1 4 2] /Length ' +
      payload.length + ' ' + options + ' >>\nstream\n';
    return Buffer.concat([Buffer.from(header, 'latin1'), payload, end]);
  }
  const external = write(Buffer.from(inline), '/F ' + file + ' /FFilter ' + filter + ' /FDecodeParms ' + parameters);
  const normalized = bytes => write(bytes, '/Filter /FlateDecode /DecodeParms ' + parameters);
  return { external, offsets, side: encode(offsets), normalized };
}

export function inspectSection(fields) {
  assert.equal(fields.F, filename);
  assert.equal(fields.FFilter.value, 'FlateDecode');
  assert.deepEqual(fields.FDecodeParms.entries, { Predictor: 12, Columns: columns });
}

export function inspectArchive(version, input, side, offsets) {
  const object = parsePdfIndirectObjectAt(input, offsets.at(-1)).value;
  assert.equal(object.data.length, 0);
  inspectSection(object.dict.entries);
  const expected = (columns + 1) * offsets.length;
  const rows = inflateSync(side, { maxOutputLength: expected });
  assert.equal(rows.length, expected);
  const current = Buffer.alloc(columns);
  for (const [i, offset] of offsets.entries()) {
    const row = i * (columns + 1);
    assert.equal(rows[row], 2);
    for (let j = 0; j < columns; ++j) current[j] += rows[row + 1 + j];
    assert.equal(current[0], i === 0 ? 0 : 1);
    assert.equal(current.readUInt32BE(1), offset);
    assert.equal(current.readUInt16BE(5), i === 0 ? 65535 : 0);
  }
  assert.throws(() => parse(input), PdfExternalXrefRequired);
  assert.throws(() => parse(input, { externalXrefFiles: new Map([['Offset-Table.bin', side]]) }), PdfExternalXrefRequired);
  const noRead = { externalXrefFiles: { get: () => assert.fail('Name and filter validation must precede lookup') } };
  for (const file of ['(../offset-table.bin)', '(/offset-table.bin)', '(file:offset-table.bin)',
    '(https://example.invalid/offset-table.bin)', '<< /FS /URL /F (offset-table.bin) >>', '4 0 R']) {
    assert.throws(() => parse(archive(version, { file }).external, noRead), /direct relative file name/u);
  }
  assert.throws(() => parse(archive(version, { filter: '/Crypt' }).external, noRead), /lossless file filters/u);
  assert.throws(() => parse(archive('2.0').external, noRead), /require a PDF 1\.5 to 1\.7 header/u);
  const upgraded = archive(version, { catalog: '/Version /2.0' });
  assert.throws(() => parse(upgraded.external, grant(upgraded.side)), /require an effective PDF version/u);
  const longer = deflateSync(Buffer.concat([rows, Buffer.alloc(columns + 1)]));
  assert.throws(() => parse(input, grant(longer)), /wrong decoded length/u);
  const ignored = archive(version, { inline: 'Ignored inline bytes' });
  assert.equal(parse(ignored.external, grant(side)).pages.length, 1);
}
