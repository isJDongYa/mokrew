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
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';

export const formCheckboxFixture='xlsx-107-native-form-controls.xlsx';
export const checkboxLabel='Approve intake survey';
export const returnCell="'Survey return'!$B$4";
const sheetPart='xl/worksheets/sheet1.xml';
const returnPart='xl/worksheets/sheet2.xml';
const drawingPart='xl/drawings/drawing1.xml';
const properties='xl/ctrlProps/ctrlProp.xml';

export function assertNativeCheckboxPackage(original,save) {
  const before=unzipSync(original), after=unzipSync(save);
  const legacy=Object.keys(before).find(part=>part.endsWith('.vml'));
  const note=Object.keys(before).find(part=>/^xl\/comments\//u.test(part));
  assert.ok(legacy && note);
  assert.deepEqual(after[note],before[note]);
  const source=strFromU8(before[legacy]), vml=strFromU8(after[legacy]);
  const preserved=source.match(/<v:shape\b(?=[^>]*_x0000_s1025)[\s\S]*?<\/v:shape>/u)?.[0];
  assert.ok(preserved && vml.includes(preserved));
  assert.match(vml,/<v:shape\b[^>]*id="_x0000_s1026"[^>]*>[\s\S]*?Approve intake survey[\s\S]*?<x:ClientData ObjectType="Checkbox">/u);
  assert.match(vml,/<x:Checked>1<\/x:Checked>/u);
  assert.match(vml,/<x:FmlaLink>'Survey return'!\$B\$4<\/x:FmlaLink>/u);
  assert.match(strFromU8(after[properties]),/<formControlPr\b(?=[^>]*\sobjectType="CheckBox")(?=[^>]*\schecked="Checked")(?=[^>]*\sfmlaLink="'Survey return'!\$B\$4")/u);
  const drawing=strFromU8(after[drawingPart]);
  assert.match(drawing,/<xdr:cNvPr id="1026" name="Approve intake survey"/u);
  assert.match(drawing,/<a14:compatExt spid="_x0000_s1026"/u);
  const sheet=strFromU8(after[sheetPart]);
  assert.match(sheet,/<(?:\w+:)?control\b[^>]*shapeId="1026"[^>]*r:id="rIdFormControl"[^>]*>/u);
  assert.match(sheet,/<(?:\w+:)?controlPr\b[^>]*linkedCell="'Survey return'!\$B\$4"/u);
  const relations=strFromU8(after['xl/worksheets/_rels/sheet1.xml.rels']);
  assert.match(relations,/Id="rIdFormControl"[^>]*\/ctrlProp"[^>]*Target="\.\.\/ctrlProps\/ctrlProp\.xml"/u);
  const linked=strFromU8(after[returnPart]);
  assert.match(linked,/<(?:\w+:)?c\b(?=[^>]*r="B4")(?=[^>]*t="b")[^>]*>\s*<(?:\w+:)?v>1<\/(?:\w+:)?v>/u);
  assert.match(linked,/IF\(B4,"Accepted","Pending"\)/u);
}
if (process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href) {
  const fixture=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx',formCheckboxFixture);
  const output=resolve(process.argv[3]??'dist/test-results/xlsx-form-controls');
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const original=readFileSync(fixture), session=open(fixture,original);
  const view=book=>book.readWorkbookView({view:'workbench'}).workbook.sheets;
  const [first,second]=view(session);
  assert.equal(first.drawings.length,0);
  const edit=(kind,payload)=>session.apply({kind:'sheet.'+kind,sheetId:first.id,...payload});
  const inserted=edit('addFormCheckbox',{cell:'B4',name:checkboxLabel});
  assert.equal(inserted.structuralChanges[0].property,'drawings');
  const drawing=view(session)[0].drawings[0], controlId=drawing.control.id;
  assert.equal(drawing.control.checked,false);
  for (const linkedCell of ["'Survey return'!C4","'[External.xlsx]Sheet'!B4",'B4:C4']) {
    assert.throws(()=>edit('setFormControlLink',{controlId,linkedCell}),/return.value|overwrite a formula/u);
  }
  const binding=edit('setFormControlLink',{controlId,linkedCell:"'Survey return'!B4"});
  assert.equal(binding.structuralChanges[0].property,'linkedCell');
  const grid=book=>book.readWorkbookView({view:'grid',sheet:second.id,rowStart:4,columnStart:2,rowCount:1,columnCount:2}).rows[0].cells;
  assert.equal(grid(session)[0].value,'FALSE');
  const checked=edit('setFormCheckboxState',{controlId,checked:true});
  assert.equal(checked.structuralChanges[0].property,'checked');
  assert.equal(grid(session)[0].value,'TRUE');
  const saved=session.save();
  assertNativeCheckboxPackage(original,saved);
  const reopened=open(fixture,saved), current=view(reopened)[0].drawings[0];

  test('XLSX-E238 creates a genuine worksheet Form Control with a shared DrawingML and legacy VML id',()=>{
    assert.equal(current.name,checkboxLabel);
    assert.equal(current.kind,'control');
    assert.equal(current.control.kind,'checkbox');
    assert.equal(current.control.id,controlId);
    assert.deepEqual(current.anchor.from,{row:4,column:2,rowOffset:0,columnOffset:0});
    assert.deepEqual(current.anchor.to,{row:5,column:4,rowOffset:0,columnOffset:0});
  });
  test('XLSX-E239 binds and toggles a native local return cell and preserves the dependent formula and note',()=>{
    assert.equal(current.control.linkedCell,returnCell);
    assert.equal(current.control.checked,true);
    assert.deepEqual(grid(reopened).map(item=>[item.ref,item.value]),[['B4','TRUE'],['C4','Accepted']]);
    assert.deepEqual(view(reopened)[0].review,first.review);
    edit('setFormCheckboxState',{controlId,checked:false});
    assert.equal(grid(session)[0].value,'FALSE');
  });
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,formCheckboxFixture),saved);
}
