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
import { runTrials } from './standard-field-run.mjs';

// Each row identifies an existing field and a registered source. Recreate the
// edited, omitted and deliberately invalid controls from its AST on every run.
const groups = {
  'attributes': [
    { priority: 'P1', targets: [
      ['PDF-S16-052', 'StructureAttributesDict', 'BaselineShift', 'F025'],
      ['PDF-S16-053', 'StructureAttributesDict', 'BlockAlign', 'F097'],
      ['PDF-S16-054', 'StructureAttributesDict', 'BorderColor', 'F097'],
      ['PDF-S16-056', 'StructureAttributesDict', 'BorderThickness', 'F097'],
      ['PDF-S16-059', 'StructureAttributesDict', 'Color', 'F025'],
      ['PDF-S16-067', 'StructureAttributesDict', 'EndIndent', 'F025'],
      ['PDF-S16-068', 'StructureAttributesDict', 'GlyphOrientationVertical', 'F097'],
      ['PDF-S16-071', 'StructureAttributesDict', 'InlineAlign', 'F147'],
      ['PDF-S16-072', 'StructureAttributesDict', 'LineHeight', 'F025'],
      ['PDF-S16-073', 'StructureAttributesDict', 'ListNumbering', 'F097'],
      ['PDF-S16-075', 'StructureAttributesDict', 'NoteType', 'F214'],
      ['PDF-S16-082', 'StructureAttributesDict', 'RubyAlign', 'F025'],
      ['PDF-S16-083', 'StructureAttributesDict', 'RubyPosition', 'F025'],
      ['PDF-S16-088', 'StructureAttributesDict', 'StartIndent', 'F025'],
      ['PDF-S16-091', 'StructureAttributesDict', 'TBorderStyle', 'F097'],
      ['PDF-S16-092', 'StructureAttributesDict', 'TPadding', 'F097'],
      ['PDF-S16-093', 'StructureAttributesDict', 'TextAlign', 'F222'],
      ['PDF-S16-094', 'StructureAttributesDict', 'TextDecorationColor', 'F025'],
      ['PDF-S16-095', 'StructureAttributesDict', 'TextDecorationThickness', 'F025'],
      ['PDF-S16-096', 'StructureAttributesDict', 'TextDecorationType', 'F025'],
      ['PDF-S16-097', 'StructureAttributesDict', 'TextIndent', 'F025'],
      ['PDF-S16-098', 'StructureAttributesDict', 'TextPosition', 'F025'],
      ['PDF-S16-099', 'StructureAttributesDict', 'Type', 'F128'],
      ['PDF-S16-101', 'StructureAttributesDict', 'WritingMode', 'F025'],
    ] },
    { priority: 'P1', signed: true, targets: [
      ['PDF-S16-058', 'StructureAttributesDict', 'ColSpan', 'F005'],
      ['PDF-S16-076', 'StructureAttributesDict', 'O', 'F005'],
      ['PDF-S16-081', 'StructureAttributesDict', 'RowSpan', 'F005'],
    ] },
  ],
  'member-use': [
    { priority: 'P1', targets: [
      ['PDF-S13-026', 'FilterCCITTFaxDecode', 'DamagedRowsBeforeError', 'F070'],
      ['PDF-S13-035', 'FilterFlateDecode', 'BitsPerComponent', 'F065'],
      ['PDF-S13-036', 'FilterFlateDecode', 'Colors', 'F065'],
      ['PDF-S13-037', 'FilterFlateDecode', 'Columns', 'F065'],
      ['PDF-S13-040', 'FilterLZWDecode', 'BitsPerComponent', 'F207'],
      ['PDF-S13-041', 'FilterLZWDecode', 'Colors', 'F207'],
      ['PDF-S13-042', 'FilterLZWDecode', 'Columns', 'F207'],
      ['PDF-S13-291', 'SoftMaskAlpha', 'BC', 'F184'],
      ['PDF-S14-829', 'BorderEffect', 'I', 'F043'],
      ['PDF-S14-831', 'BorderStyle', 'D', 'F003'],
      ['PDF-S14-849', 'MeasureRL', 'CYX', 'F239'],
      ['PDF-S17-376', 'Transition', 'B', 'F051'],
      ['PDF-S17-379', 'Transition', 'Dm', 'F098'],
      ['PDF-S17-380', 'Transition', 'M', 'F051'],
      ['PDF-S17-382', 'Transition', 'SS', 'F051'],
      ['PDF-S18-043', 'CollectionSplit', 'Position', 'F053'],
      ['PDF-S21-149', 'FloatingWindowParameters', 'TT', 'F109'],
      ['PDF-S21-151', 'FloatingWindowParameters', 'UC', 'F109'],
      ['PDF-S21-322', 'PaperMetaData', 'nCodeWordCol', 'F193'],
      ['PDF-S21-323', 'PaperMetaData', 'nCodeWordRow', 'F193'],
    ] },
    { priority: 'P2', targets: [
      ['PDF-S20-010', '3DAnimationStyle', 'PC', 'F059'],
      ['PDF-S20-012', '3DAnimationStyle', 'TM', 'F059'],
      ['PDF-S20-020', '3DCrossSection', 'IC', 'F029'],
      ['PDF-S20-129', '3DRenderMode', 'AC', 'F110'],
      ['PDF-S20-168', '3DView', 'O', 'F110'],
      ['PDF-S20-408', 'MediaPlayers', 'A', 'F109'],
      ['PDF-S20-434', 'Projection', 'F', 'F023'],
      ['PDF-S20-435', 'Projection', 'FOV', 'F047'],
      ['PDF-S20-437', 'Projection', 'OB', 'F023'],
      ['PDF-S20-438', 'Projection', 'OS', 'F023'],
      ['PDF-S20-439', 'Projection', 'PS', 'F047'],
      ['PDF-S20-465', 'RichMediaAnimation', 'PlayCount', 'F023'],
      ['PDF-S20-466', 'RichMediaAnimation', 'Speed', 'F023'],
    ] },
  ],
  'markup': [
    { priority: 'P0', targets: [
      ['PDF-S14-125', 'AnnotFreeText', 'Border', 'F075'],
      ['PDF-S14-128', 'AnnotFreeText', 'CL', 'F004'],
      ['PDF-S14-133', 'AnnotFreeText', 'ExData', 'F029'],
      ['PDF-S14-137', 'AnnotFreeText', 'LE', 'F004'],
      ['PDF-S14-147', 'AnnotFreeText', 'RT', 'F004'],
      ['PDF-S14-260', 'AnnotLink', 'Border', 'F003'],
      ['PDF-S14-451', 'AnnotRedact', 'ExData', 'F075'],
      ['PDF-S14-467', 'AnnotRedact', 'RT', 'F003'],
      ['PDF-S14-680', 'AnnotText', 'ExData', 'F075'],
      ['PDF-S14-693', 'AnnotText', 'RT', 'F003'],
      ['PDF-S14-782', 'AnnotWidget', 'Border', 'F074'],
    ] },
    { priority: 'P1', targets: [
      ['PDF-S14-036', 'AnnotCaret', 'ExData', 'F075'],
      ['PDF-S14-048', 'AnnotCaret', 'RT', 'F004'],
      ['PDF-S14-063', 'AnnotCircle', 'Border', 'F003'],
      ['PDF-S14-068', 'AnnotCircle', 'ExData', 'F075'],
      ['PDF-S14-081', 'AnnotCircle', 'RT', 'F003'],
      ['PDF-S14-098', 'AnnotFileAttachment', 'ExData', 'F075'],
      ['PDF-S14-111', 'AnnotFileAttachment', 'RT', 'F003'],
      ['PDF-S14-164', 'AnnotHighlight', 'ExData', 'F075'],
      ['PDF-S14-176', 'AnnotHighlight', 'RT', 'F004'],
      ['PDF-S14-189', 'AnnotInk', 'Border', 'F075'],
      ['PDF-S14-194', 'AnnotInk', 'ExData', 'F075'],
      ['PDF-S14-207', 'AnnotInk', 'RT', 'F003'],
      ['PDF-S14-220', 'AnnotLine', 'Border', 'F075'],
      ['PDF-S14-223', 'AnnotLine', 'CO', 'F003'],
      ['PDF-S14-224', 'AnnotLine', 'CP', 'F003'],
      ['PDF-S14-228', 'AnnotLine', 'ExData', 'F020'],
      ['PDF-S14-246', 'AnnotLine', 'RT', 'F003'],
      ['PDF-S14-308', 'AnnotPolyLine', 'Border', 'F075'],
      ['PDF-S14-313', 'AnnotPolyLine', 'ExData', 'F075'],
      ['PDF-S14-318', 'AnnotPolyLine', 'LE', 'F003'],
      ['PDF-S14-328', 'AnnotPolyLine', 'RT', 'F003'],
      ['PDF-S14-340', 'AnnotPolygon', 'BE', 'F198'],
      ['PDF-S14-343', 'AnnotPolygon', 'Border', 'F075'],
      ['PDF-S14-348', 'AnnotPolygon', 'ExData', 'F075'],
      ['PDF-S14-363', 'AnnotPolygon', 'RT', 'F003'],
      ['PDF-S14-433', 'AnnotProjection', 'RT', 'F131'],
      ['PDF-S14-558', 'AnnotSquare', 'Border', 'F003'],
      ['PDF-S14-563', 'AnnotSquare', 'ExData', 'F075'],
      ['PDF-S14-576', 'AnnotSquare', 'RT', 'F003'],
      ['PDF-S14-593', 'AnnotSquiggly', 'ExData', 'F075'],
      ['PDF-S14-605', 'AnnotSquiggly', 'RT', 'F004'],
      ['PDF-S14-622', 'AnnotStamp', 'ExData', 'F075'],
      ['PDF-S14-629', 'AnnotStamp', 'Name', 'F003'],
      ['PDF-S14-634', 'AnnotStamp', 'RT', 'F003'],
      ['PDF-S14-651', 'AnnotStrikeOut', 'ExData', 'F075'],
      ['PDF-S14-663', 'AnnotStrikeOut', 'RT', 'F004'],
      ['PDF-S14-735', 'AnnotUnderline', 'ExData', 'F075'],
      ['PDF-S14-747', 'AnnotUnderline', 'RT', 'F004'],
    ] },
    { priority: 'P2', targets: [
      ['PDF-S14-531', 'AnnotSound', 'ExData', 'F159'],
      ['PDF-S14-543', 'AnnotSound', 'RT', 'F104'],
    ] },
  ],
  'viewer': [
    { priority: 'P1', targets: [
      ['PDF-S17-387', 'ViewerPreferences', 'Duplex', 'F228'],
      ['PDF-S17-393', 'ViewerPreferences', 'NonFullScreenPageMode', 'F228'],
      ['PDF-S17-394', 'ViewerPreferences', 'NumCopies', 'F228'],
      ['PDF-S17-398', 'ViewerPreferences', 'PrintPageRange', 'F228'],
    ] },
  ],
};

export async function testedFields(name) {
  const results = [];
  for (const { priority, signed, targets: rows } of groups[name]) {
    const targets = rows.map(([id, schema, key, source]) => ({ id, schema, key, priority, preferred: [source] }));
    const files = [...new Set(rows.map(row => row[3]))];
    const entries = await runTrials(priority + (signed ? '-signed' : ''), files, {
      targets, priority, signedMode: signed, attributes: name === 'attributes',
    });
    assert.equal(entries.length, targets.length);
    for (const item of entries) assert.deepEqual(item.preferred, [item.file]);
    results.push(...entries);
  }
  assert.equal(new Set(results.map(item => item.id)).size, results.length);
  return results;
}
