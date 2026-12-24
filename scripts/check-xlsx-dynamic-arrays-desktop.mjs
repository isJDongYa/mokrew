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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'xlsx-69-native-dynamic-lab-arrays.xlsx';
export const xlsxDynamicArraysFixtures = [name];
const cell = ref => `.worksheet-grid td[data-cell="${ref}"]`;
const formula = '.worksheet-formula-input';
const address = '.worksheet-formula > input:first-child';

export async function checkXlsxDynamicArrays({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until,
  gridValue, project, host, tree, ui, hit, pressEnter, valueOf, resize, shot, passed, savedChecklistSamples }) {
  const directory = join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
  const { createXlsxDocumentSession } = await import(pathToFileURL(join(directory,'session.js')).href);
  const { calculateXlsxModel } = await import(pathToFileURL(join(directory,'spreadsheet/formulaCalculation.js')).href);
  const { parseXlsxFormula, serializeXlsxFormula, xlsxStoredFormulaText } = await import(pathToFileURL(join(directory,'spreadsheet/formulaLanguage.js')).href);
  const path = join(project,name);
  const original = readFileSync(path);
  const open = bytes => createXlsxDocumentSession(path,bytes);
  const initial = open(original);
  const ast = initial.ast();
  const sheet = ast.workbook.sheets[1].id;
  const from = (session,ref) => session.ast().worksheets.get(sheet).cells.find(item => item.reference === ref);
  assert.deepEqual(ast.parseDiagnostics,[]);
  assert.equal(from(initial,'E2').formula.kind,'dynamicArray');
  assert.equal(from(initial,'E2').formula.range.reference,'E2:F3');
  assert.equal(from(initial,'F3').formulaMembership.masterCell,'E2');
  assert.deepEqual(from(initial,'E2').formula.dynamicMetadata,{ partPath:'xl/metadata.xml', cellMetadataIndex:1,
    metadataTypeIndex:1, futureMetadataIndex:0, sourceUri:"{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}", collapsed:false });
  const intersection = parseXlsxFormula('@B3:B6');
  assert.equal(intersection.operator,'@');
  assert.equal(intersection.operand.kind,'range');
  assert.equal(serializeXlsxFormula(intersection),'@B3:B6');
  const spill = parseXlsxFormula('SUM(E2#)').arguments[0];
  assert.equal(spill.kind,'spill');
  assert.equal(serializeXlsxFormula(spill),'E2#');
  assert.equal(xlsxStoredFormulaText(' sUm( E2# ) '),' sUm( _xlfn.ANCHORARRAY(E2) ) ');
  assert.equal(xlsxStoredFormulaText('IFERROR(@E2#,0)'), 'IFERROR(_xlfn.SINGLE(_xlfn.ANCHORARRAY(E2)),0)');
  assert.equal(xlsxStoredFormulaText('Harbor[@Reading]&"#@"'), 'Harbor[[#This Row],[Reading]]&"#@"');
  assert.equal(xlsxStoredFormulaText('SUM(_xlfn.ANCHORARRAY(E2))'), 'SUM(_xlfn.ANCHORARRAY(E2))');
  assert.equal(parseXlsxFormula(from(initial,'I2').formula.text).namespace,'_xlfn._xlws.');
  assert.equal(parseXlsxFormula(from(initial,'L2').formula.text).namespace,'_xlfn._xlws.');
  assert.equal(parseXlsxFormula(from(initial,'O2').formula.text).namespace,'_xlfn.');
  const calc = calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{preserveUnavailable:true});
  const number = (ref,expected) => assert.deepEqual(calc.value(sheet,ref),{kind:'number',value:expected},ref);
  for (const [ref,value] of Object.entries({ G2:70,G3:70,G4:13,G5:33,J2:27,J3:33,J4:18,M2:13,M3:18,M4:27,M5:33 })) number(ref,value);
  assert.deepEqual(calc.value(sheet,'I6'),{kind:'error',code:'#CALC!'});
  assert.deepEqual(calc.value(sheet,'I7'),{kind:'text',value:'No readings'});
  assert.deepEqual(calc.value(sheet,'E10'),{kind:'error',code:'#SPILL!'});
  assert.deepEqual(calc.value(sheet,'G10'),{kind:'error',code:'#REF!'});
  assert.deepEqual(calc.spillBlockers.get(sheet+'!E10'),['E11']);
  assert.throws(() => initial.apply({kind:'sheet.setCell',sheet,cell:'F3',value:'An unauthorized entry'}),/spill range.*E2/u);
  assert.throws(() => initial.apply({kind:'sheet.moveRange',sourceSheetId:sheet,destinationSheetId:sheet,
    range:'F3',destinationCell:'P3'}),/动态数组的溢出区域/u);
  assert.equal(initial.state().revision,0);

  await resize(1740,970);
  await openOffice(name,cell('A2'));
  await gridValue('Array lab','A1','Basin sampling lab');
  const select = async ref => {
    await pressEnter(address,ref);
    await until(() => evaluate('Boolean(' + ui(cell(ref) + '.worksheet-active-cell') + ')'), 'actual grid selected ' + ref);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  };
  const shown = async (ref,value) => { await select(ref); await gridValue('Array lab',ref,value); };
  await shown('F3','25');
  await hit('navigate from array result to its source', '.worksheet-formula button[aria-label="定位溢出源"]:not([hidden])');
  await until(() => evaluate('Boolean(' + ui(cell('E2') + '.worksheet-active-cell') + ')'), 'positioned at E2 formula');
  assert.equal(await evaluate(ui(formula) + '?.value'),'=SEQUENCE(D2,2,10,5)');
  assert.equal(from(initial,'E2').formula.text,'_xlfn.SEQUENCE(D2,2,10,5)');
  await shown('G4','13');
  await shown('G5','33');
  await shown('I6','#CALC!');
  await shown('I7','No readings');
  await shown('M2','13');
  await shown('M5','33');
  await shown('O2','Cedar');
  await shown('O3','Alder');
  await shown('O4','Birch');
  // The worksheet applies a second density scale. Inspect the 2px
  // blocker at a zoom where it remains distinguishable from a 1px edge.
  const zoom='.document-reading-controls:not([hidden]) .zoom-controls:not([hidden]) input[data-zoom]';
  await valueOf(zoom,'125%');
  await until(()=>evaluate("getComputedStyle("+ui('.worksheet-grid')+").zoom === '1.25'"),'zoom for spill outline');
  await shown('E10','#SPILL!');
  await hit('show grid cell that blocks the authored spill', '.worksheet-formula button[aria-label="查看占用溢出区的单元格"]:not([hidden])');
  await until(() => evaluate('Boolean(' + ui(cell('E11') + '[data-spill-blocker]') + ')'), 'E11 is visibly marked as blocking the fill');
  const outline=await evaluate(`(() => {
    const td=${ui(cell('E11'))},style=getComputedStyle(td);
    const control=document.createElement('span');
    control.style.cssText='position:fixed;visibility:hidden;pointer-events:none;outline:2px solid';
    control.style.zoom=String(td.currentCSSZoom);
    document.body.append(control);
    try {
      const expected=getComputedStyle(control).outlineWidth;
      control.style.outlineWidth='1px';
      return [expected,getComputedStyle(control).outlineWidth,style.outlineWidth,style.outlineStyle,
        style.outlineColor,style.getPropertyValue('--sheet-error-ink').trim()];
    } finally {control.remove()}
  })()`);
  assert.notEqual(outline[0],outline[1]);
  assert.deepEqual(outline.slice(2),[outline[0],'solid','rgb(156, 53, 43)','#9c352b']);
  await shot('xlsx-69-real-spill-blocker');
  await valueOf(zoom,'100%');
  await until(()=>evaluate("getComputedStyle("+ui('.worksheet-grid')+").zoom === '1'"),'restore reader zoom');

  await hit('edit dynamic arrays using the normal formula bar', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'the native editing surface is ready');
  const mutate = async (ref,value) => {
    await select(ref);
    const id = await activeDocument();
    const revision = (await host.runtime.dispatch('document.status',{id})).revision;
    await pressEnter(formula,value);
    await until(async () => (await host.runtime.dispatch('document.status',{id})).revision > revision, 'native edit at ' + ref);
    // The revision can advance while the old grid is still committing. Enter moves down on these sheets.
    const next = ref.replace(/\d+$/u,row=>String(Number(row)+1));
    await until(() => evaluate('Boolean(' + ui('.worksheet-grid[data-entry-mode="ready"] td.worksheet-active-cell[data-cell="'+next+'"]') + ')'),
      'the committed grid moved from '+ref+' to '+next);
  };
  await mutate('D2','3');
  await shown('F4','35');
  assert.equal(await evaluate(ui(formula) + '?.readOnly'),true);
  await shown('G2','135');
  await shown('G3','135');
  await shot('xlsx-69-expanded-native-sequence');
  await mutate('D2','1');
  await shown('F4','');
  await shown('G2','25');
  await mutate('E11','');
  await shown('E10','50');
  await shown('E12','70');
  await shown('G10','180');
  await mutate('G12','=sUm(E10#)');
  await shown('G12','180');
  await mutate('G6','=@B3:B6');
  await shown('G6','18');
  await mutate('D14','=SEQUENCE(2,1,7,3)');
  await shown('D15','10');
  await mutate('D14','=TRANSPOSE(A3:B4)');
  await shown('D15','27');
  await shown('E15','13');
  await mutate('D14','=TRANSPOSE(B3:B4)');
  await shown('D14','27');
  await shown('E14','13');
  await shown('D15','');
  await shown('E15','');
  await mutate('D14','Completed');
  await shown('D14','Completed');
  await shown('E14','');
  await shown('D15','');
  await mutate('C4','1');
  await shown('I3','Alder');
  await shown('J5','18');
  await saveDocument();

  const written = readFileSync(path);
  const saved = open(written);
  assert.deepEqual(saved.ast().parseDiagnostics,[]);
  assert.equal(from(saved,'E2').formula.range.reference,'E2:F2');
  assert.equal(from(saved,'I2').formula.range.reference,'I2:J5');
  assert.equal(from(saved,'E10').formula.range.reference,'E10:E12');
  assert.equal(from(saved,'E12').content.value,70);
  assert.equal(from(saved,'E12').formulaMembership.masterCell,'E10');
  assert.equal(from(saved,'F4')?.content,undefined);
  assert.equal(from(saved,'D15')?.content,undefined);
  assert.equal(from(saved,'O2').formula.text,'_xlfn.UNIQUE(A3:A6)');
  assert.equal(from(saved,'G12').formula.text,'sUm(_xlfn.ANCHORARRAY(E10))');
  assert.equal(from(saved,'G6').formula.text,'_xlfn.SINGLE(B3:B6)');
  assert.equal(from(saved,'I6').content.code,'#CALC!');
  const content = unzipSync(written);
  assert.match(Buffer.from(content['xl/metadata.xml']).toString(),/xda:dynamicArrayProperties fDynamic="1"/u);
  assert.match(Buffer.from(content['xl/worksheets/sheet2.xml']).toString(),/r="I2"[^>]*cm="1"[^>]*><x:f t="array" ref="I2:J5">_xlfn\._xlws\.FILTER/u);
  assert.deepEqual(content['xl/worksheets/sheet1.xml'],unzipSync(original)['xl/worksheets/sheet1.xml']);
  // Reopening restores the last viewport. A1 may be outside the virtualized window.
  await reopenSavedOffice(name,'.worksheet-grid td[data-cell]');
  await shown('A1','Basin sampling lab');
  await shown('G10','180');
  await shown('G12','180');
  await shown('G6','18');
  await shown('I3','Alder');
  await shown('J5','18');
  await shown('O4','Birch');
  await shot('xlsx-69-reopened-dynamic-arrays');
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-69-native-dynamic-arrays-reopened.xlsx'));
  passed('XLSX-P199','XLSX-P200','XLSX-P201','XLSX-P202','XLSX-P203','XLSX-E168','XLSX-E169',
    'XLSX-V389','XLSX-V390','XLSX-V391','XLSX-V392');
}
