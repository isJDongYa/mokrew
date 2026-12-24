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
import { test } from 'node:test';
import { xlsxPart, createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const { parseXlsxNumberFormat: parse, serializeXlsxNumberFormat: serialize, evaluateXlsxNumberFormat: evaluate,
  formatXlsxNumber: format, xlsxNumberFormatCode: builtin } = await xlsxPart('spreadsheet/numberFormat.js');
const { previewNumberFormatColor: color } = await xlsxPart('spreadsheet/cellPresentation.js');

function check(cases) {
  for (const [value, code, expected, options = {}] of cases) {
    const ast = parse(code);
    assert.equal(serialize(ast), code);
    for (const input of [code, ast]) {
      assert.equal(format(value, input, {locale:'en-US', ...options}), expected, JSON.stringify([value, code, options]));
    }
  }
}

const sections = '[Blue]#,##0.00;[Red](#,##0.00);"-";[Color17]"Ref; "@';
const thresholds = '[Blue][>=1000]0.0,"k";[Red][<0]0.00;"mid";"text: "@';

test('C-049 section selection uses tokens, including quoted syntax, escaped literals and hidden sections', () => {
  check([
    [1, sections, '1.00'], [-1, sections, '(1.00)'], [-0, sections, '-'], ['001', sections, 'Ref; 001'],
    [1, ';;;', ''], [-1, '0;;', ''], ['hidden', ';;;', ''], [0, '0;[Red](0)', '0'],
    [12, '"[Red] "0.0" [>2]"', '[Red] 12.0 [>2]'], [-2, '"[<0]"0;[Red](0)', '(2)'],
    [12, '0\\;0', '1;2'], [12, '"%"0"%"', '%12%'], ['A', '"@"@', '@A'], ['B', '0;"*"@', '*B'],
    [123, builtin(49), '123'], ['007', builtin(49), '007'], [2.5, '[Red]General', '2.5'],
    [1000, thresholds, '1.0k'], [999.99, thresholds, 'mid'], [0, thresholds, 'mid'],
    [-0.5, thresholds, '-0.50'], ['a', thresholds, 'text: a'],
  ]);
  assert.equal(evaluate(2, '"[Red]"0').color, undefined);
  for (const [value, sectionIndex, expected] of [[1,0,'#0000FF'], [-2,1,'#FF0000'], [0,2,undefined], ['A',3,'#9999FF']]) {
    const display = evaluate(value, sections);
    assert.equal(display.sectionIndex, sectionIndex);
    assert.equal(color(display.color), expected);
  }
  assert.equal(color(evaluate(4,'[Color 3]0').color), '#FF0000');
  assert.equal(color('color56'), '#333333');
  assert.equal(color('Color57'), undefined);
  for (const code of ['0;0;0;@;@','[Red][Blue]0','[>0][<2]0','0"','0[','0\\']) assert.throws(() => parse(code));
});

test('C-049 decimal placeholders, regional separators, scale and percent keep the stored precision', () => {
  check([
    [1.005,'0.00','1.01'], [-2.675, '0.00', '-2.68'], [0.5,'#.##','.5'], [0,'#',''],
    [12.4,'??0.0??',' 12.4  '], [0.54,'0.00%','54.00%'], [0.003,'0.0%%','30.0%%'],
    [123456789,'000-00-0000','123-45-6789'], [1234.5,'#,##0.00','1,234.50'],
    [1234567,'#,##0.0,"k"','1,234.6k'], [1234567,'0.00,,"M"','1.23M'],
    [1234.5,'[$€]#,##0.00','€1,234.50'], [1234.5,'[$€-407]#,##0.00','€1,234.50'], [1234.5,'[$€-407]#,##0.00','€1.234,50',{locale:'de-DE'}],
    [1234.5,'#,##0.00" €"','1\u202f234,50 €',{locale:'fr-FR'}],
    [1234567.5,'#,##0.00','12,34,567.50',{locale:'hi-IN'}],
    [0.23,'0.0%','23,0%',{locale:'de-DE'}], [1.23,'General','1,23',{locale:'de-DE'}],
    [7,'0'.repeat(35),'7'.padStart(35,'0')], [0.5,'0.'+'0'.repeat(104),'0.5'+'0'.repeat(103)],
  ]);
});

test('C-049 mixed, fixed and improper fractions, scientific and engineering exponent boundaries', () => {
  check([
    [2.25,builtin(12),'2 1/4'], [0.5,'# ?/8','4/8'], [2.875,'?/8','23/8'], [2.25,'?/?','9/4'],
    [1.999,'# ?/?','2'], [-0.25,'# ?/?','-1/4'], [1.9999,'# ?/16','2'],
    [0.45,'# ?/100" kg"','45/100 kg'], [22/7,'??????/??????','    22/7     '],
    [123456,builtin(11),'1.23E+05'], [12345,builtin(48),'12.3E+3'], [0.00012,builtin(48),'120.0E-6'],
    [999.999,builtin(48),'1.0E+3'], [0,builtin(11),'0.00E+00'], [1200,'0.##e-00" V"','1.2e03 V'],
    [-0.00123,'0.00E-00','-1.23E-03'], [12,'0.0E+0','1,2E+1',{locale:'de-DE'}],
  ]);
});

test('C-049 nearest bounded fraction agrees with independent enumeration', () => {
  for (const [code,maximum] of [['?/?',9],['??/??',99],['???/???',999]]) {
    const ast = parse(code);
    for (let i=0; i<=2000; i++) {
      const value = i/1597;
      const [n,d] = format(value,ast).split('/').map(Number);
      assert.ok(Number.isInteger(n) && Number.isInteger(d) && d>0 && d<=maximum);
      let best = Infinity;
      for (let j=1; j<=maximum; j++) best = Math.min(best, Math.abs(value-Math.round(value*j)/j));
      assert.ok(Math.abs(value-n/d)<=best+1e-14, [code,value,n,d].join(' '));
    }
  }
});

test('C-049 1900 and 1904 systems, minute context, subsecond carry, signed elapsed totals', () => {
  check([
    [60,'yyyy-mm-dd','1900-02-29'], [0,'yyyy-mm-dd','1904-01-01',{dateSystem:'1904'}],
    [59 + 86399.9997 / 86400, 'yyyy-mm-dd hh:mm:ss.000','1900-02-29 00:00:00.000'],
    [0.75,'h"时"mm"分"','18时00分'], [0.5,'h:mm AM/PM','12:00 PM'], [0,'h:mm A/P','12:00 A'],
    [45355.75,'[$-407]dddd, d. mmmm yyyy h:mm','Montag, 4. März 2024 18:00'],
    [1.5+0.125/86400,'[h]:mm:ss.000','36:00:00.125'], [-0.25,'[h]:mm','-6:00'],
    [1.5,'[m]:ss','2160:00'], [1.5,'[s].00','129600.00'], [59.9999/86400,'[mm]:ss.00','01:00.00'],
    [0.125,'[hh]"h "mm"m"','03h 00m'], [1+61.25/86400,'[s].00','86461,25',{locale:'de-DE'}],
    [61.25/86400,builtin(47),'0101.3'], [61.25/86400,'mm:ss.00" [h]"','01:01.25 [h]'],
  ]);
});

const sheetId = 'workbook:sheet:1';
const file = 'numbers.xlsx';
const agent = (s,scope,cell) => s.readWorkbookView({view:'xlsx-agent-ast', selector:{scope, sheetId, cell}}).xlsx;
const style = (range,numberFormat) => ({kind:'sheet.setRangeStyle',sheetId,range,style:{numberFormat}});
const decimal = new Intl.NumberFormat(undefined,{numberingSystem:'latn'}).formatToParts(1.5).find(t=>t.type==='decimal').value;
const regional = text => text.replace('.', decimal);
const grouped = new Intl.NumberFormat(undefined,{numberingSystem:'latn',useGrouping:'always',minimumFractionDigits:2,maximumFractionDigits:2});
const rows = [
  [1234.567, sections, grouped.format(1234.567),'#0000FF'],
  [-1234.567, sections, '('+grouped.format(1234.567)+')','#FF0000'],
  [0, sections, '-'], ['001', sections,'Ref; 001','#9999FF'],
  [60, 'yyyy-mm-dd','1900-02-29'], [1.5+0.125/86400, '[h]:mm:ss.000',regional('36:00:00.125')],
  [0.0365,'0.00%',regional('3.65%')], [2.875,'?/8','23/8'], [12345,builtin(48),regional('12.3E+3')],
  [1000,thresholds,regional('1.0k'),'#0000FF'], [1,thresholds,'mid'], [-1,thresholds,regional('-1.00'),'#FF0000'],
  ['ab',thresholds,'text: ab'], [1.9999,builtin(12),'2'], [1,';;;',''],
];

function verify(s,preview) {
  const before = s.ast();
  const cells = list => new Map(list.flatMap(r => r.cells.map(c => [c.ref,c])));
  const grid = preview && cells(s.readWorkbookView({view:'grid',sheet:sheetId,rowStart:1,rowCount:rows.length,columnStart:1,columnCount:1}).rows);
  const paper = preview && cells(s.readWorkbookView({view:'print',sheet:sheetId,page:1}).cells);
  for (const [index,[value,code,expected,ink]] of rows.entries()) {
    const cell = 'A'+(index+1);
    const read = agent(s,'cell',cell).cell;
    assert.deepEqual([read.value,read.formattedValue,agent(s,'details',cell).numberFormat], [value,expected,code], cell+' AST');
    if (!preview) continue;
    const sample = s.readWorkbookView({view:'number-format',sheet:sheetId,cell,code});
    assert.equal(sample.text,expected,cell+' sample');
    for (const surface of [grid,paper]) {
      const item = surface.get(cell);
      assert.equal(item.value,expected,cell+' rendered text');
      assert.equal(item.style.numberFormat,code,cell+' code');
      assert.equal(item.formulaBarValue,String(value),cell+' edit value');
      if (ink) assert.deepEqual([sample.color,item.style.color],[ink,ink],cell+' foreground');
    }
  }
  const csv = s.exportDelimited({sheetId,range:'A1:A'+rows.length,formatted:true}).bytes.toString();
  const raw = s.exportDelimited({sheetId,range:'A1:A'+rows.length,formatted:false}).bytes.toString();
  assert.equal(raw,rows.map(([value])=>'"'+value+'"\r\n').join(''));
  // The exporter guards leading minus signs against formula injection.
  assert.equal(csv,rows.map(([, ,text])=>'"'+(text.startsWith('-') ? "'" : '')+text+'"\r\n').join(''));
  assert.equal(s.ast(),before);
}

for (const preview of [true,false]) test('C-049 raw value, format, grid, print, Agent and CSV before save and both reopen modes, preview='+preview, () => {
  const s = blank(file,{preview});
  try {
    const edits = rows.flatMap(([value,code],i) => {
      const cell = 'A'+(i+1);
      return [{kind:'sheet.setCell',sheet:sheetId,cell,value},style(cell,code)];
    });
    s.apply({kind:'document.batch',commands:edits});
    verify(s,preview);
    if (preview) {
      const sample = s.readWorkbookView({view:'number-format',sheet:sheetId,cell:'A1',code:'#,##0.00',locale:'de-DE'});
      assert.equal(sample.text,'1.234,57');
    }
    s.apply({kind:'sheet.setCell',sheet:sheetId,cell:'A12',value:2000});
    assert.equal(agent(s,'cell','A12').cell.formattedValue,regional('2.0k'));
    if (preview) {
      const grid = s.readWorkbookView({view:'grid',sheet:sheetId,rowStart:12,rowCount:1,columnStart:1,columnCount:1});
      assert.equal(grid.rows[0].cells[0].style.color,'#0000FF');
    }
    assert.ok(s.undo());
    s.apply(style('A1','0.0%'));
    assert.equal(agent(s,'cell','A1').cell.value,rows[0][0]);
    assert.equal(agent(s,'cell','A1').cell.formattedValue,regional('123456.7%'));
    assert.ok(s.undo());
    verify(s,preview);
    for (const mode of ['incremental','full']) {
      const copy = open(file,s.compile({mode}).bytes,{preview});
      try { verify(copy,preview); } finally { copy.close(); }
    }
  } finally { s.close(); }
});
