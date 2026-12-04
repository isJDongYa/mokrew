// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/tableCreation.mjs
import { ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';

const tableUri = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const defaultTableStyle = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';

export function createPptxTableGraphicFrame({ profile, shapeId, name, bounds, rows, columns, cells }) {
  const rowCount = positiveSafeInteger(rows, 'rows');
  const columnCount = positiveSafeInteger(columns, 'columns');
  if (bounds.width < columnCount) throw new RangeError('PPTX table width must provide at least one EMU per column');
  if (bounds.height < rowCount) throw new RangeError('PPTX table height must provide at least one EMU per row');
  const values = validateCells(cells, rowCount, columnCount);
  const widths = distribute(bounds.width, columnCount);
  const heights = distribute(bounds.height, rowCount);
  const p = profile.presentationml;
  const a = profile.drawingml;

  return ooxmlElement(ooxmlName('p', 'graphicFrame', p), [], [
    ooxmlElement(ooxmlName('p', 'nvGraphicFramePr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: shapeId },
        { name: ooxmlName('', 'name', ''), value: name },
      ]),
      ooxmlElement(ooxmlName('p', 'cNvGraphicFramePr', p)),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    ooxmlElement(ooxmlName('p', 'xfrm', p), [], [
      ooxmlElement(ooxmlName('a', 'off', a), [
        { name: ooxmlName('', 'x', ''), value: String(bounds.x) },
        { name: ooxmlName('', 'y', ''), value: String(bounds.y) },
      ]),
      ooxmlElement(ooxmlName('a', 'ext', a), [
        { name: ooxmlName('', 'cx', ''), value: String(bounds.width) },
        { name: ooxmlName('', 'cy', ''), value: String(bounds.height) },
      ]),
    ]),
    ooxmlElement(ooxmlName('a', 'graphic', a), [], [
      ooxmlElement(ooxmlName('a', 'graphicData', a), [
        { name: ooxmlName('', 'uri', ''), value: tableUri },
      ], [
        ooxmlElement(ooxmlName('a', 'tbl', a), [], [
          ooxmlElement(ooxmlName('a', 'tblPr', a), [
            { name: ooxmlName('', 'firstRow', ''), value: '1' },
            { name: ooxmlName('', 'bandRow', ''), value: '1' },
          ], [ooxmlElement(ooxmlName('a', 'tableStyleId', a), [], [{ kind: 'text', value: defaultTableStyle }])]),
          ooxmlElement(ooxmlName('a', 'tblGrid', a), [], widths.map((width) => (
            ooxmlElement(ooxmlName('a', 'gridCol', a), [
              { name: ooxmlName('', 'w', ''), value: String(width) },
            ])
          ))),
          ...heights.map((height, rowIndex) => ooxmlElement(ooxmlName('a', 'tr', a), [
            { name: ooxmlName('', 'h', ''), value: String(height) },
          ], values[rowIndex].map((value) => tableCell(value, profile)))),
        ]),
      ]),
    ]),
  ]);
}

function tableCell(value, profile) {
  const a = profile.drawingml;
  return ooxmlElement(ooxmlName('a', 'tc', a), [], [
    ooxmlElement(ooxmlName('a', 'txBody', a), [], [
      ooxmlElement(ooxmlName('a', 'bodyPr', a)),
      ooxmlElement(ooxmlName('a', 'lstStyle', a)),
      ooxmlElement(ooxmlName('a', 'p', a), [], [
        ...(value === '' ? [] : [ooxmlElement(ooxmlName('a', 'r', a), [], [textElement(value, profile)])]),
        ooxmlElement(ooxmlName('a', 'endParaRPr', a)),
      ]),
    ]),
    ooxmlElement(ooxmlName('a', 'tcPr', a)),
  ]);
}

function textElement(value, profile) {
  return ooxmlElement(ooxmlName('a', 't', profile.drawingml), value.startsWith(' ') || value.endsWith(' ')
    ? [{ name: ooxmlName('xml', 'space', 'http://www.w3.org/XML/1998/namespace'), value: 'preserve' }]
    : [], [{ kind: 'text', value }]);
}

function validateCells(value, rows, columns) {
  if (value === undefined) return Array.from({ length: rows }, () => Array(columns).fill(''));
  if (!Array.isArray(value) || value.length !== rows) {
    throw new TypeError(`PPTX table cells must contain exactly ${rows} rows`);
  }
  return value.map((row, rowIndex) => {
    if (!Array.isArray(row) || row.length !== columns) {
      throw new TypeError(`PPTX table cells row ${rowIndex} must contain exactly ${columns} columns`);
    }
    return row.map((cell, columnIndex) => {
      if (typeof cell !== 'string') throw new TypeError(`PPTX table cell ${rowIndex}:${columnIndex} must be a string`);
      return cell;
    });
  });
}

function distribute(total, count) {
  const base = Math.floor(total / count);
  const remainder = total - base * count;
  return Array.from({ length: count }, (_, index) => base + (index < remainder ? 1 : 0));
}

function positiveSafeInteger(value, name) {
  if (!Number.isSafeInteger(value) || value <= 0) throw new TypeError(`PPTX table ${name} must be a positive safe integer`);
  return value;
}
