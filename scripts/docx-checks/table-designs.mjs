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
const checkFiles = documentCheck('docx', 'table-designs');
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {unzipSync} from 'fflate';
const { tablePatterns,tableTemplates } = await installed('docx-shared/dist/table-designs.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const file='docx-01-operations-handbook.docx';
const src=readFileSync(join(checkFiles.fixtures,file));
const check=options=>{
  const s=open(file,src);
  const first=s.ast().word.blocks[0];
  s.apply({kind:'word.insertTable',afterParagraphId:first.id,...options});
  const bytes=s.save();
  const schema=validateOoxmlSchema(new Map(Object.entries(unzipSync(bytes))),
    [{path:'word/document.xml',contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'}],'transitional');
  assert.deepEqual(schema.issues,[]);
  const reopened=open(file,bytes);
  const table=reopened.ast().word.blocks[1];
  assert.equal(table.type,'table');
  assert.equal(table.rows.length,options.rows);
  assert.ok(table.rows.every(row=>row.cells.length===options.columns));
  s.close();reopened.close();
  return table;
};
for(const pattern of tablePatterns)test('insert table format '+pattern,()=>{
  const t=check({rows:3,columns:4,design:{accent:'#5087B7',pattern}});
  assert.ok(t.rows.every(r=>r.cells.every(c=>/^#[0-9A-F]{6}$/i.test(c.shading.fill))));
});
for(const {id,cells} of tableTemplates)test('content table '+id,()=>{
  const t=check({rows:cells.length,columns:cells[0].length,contentTemplate:id});
  assert.deepEqual(t.rows.map(r=>r.cells.map(c=>c.blocks[0].text)),cells);
});
test('invalid table template and sizing fail atomically',()=>{
  const s=open(file,src),base=s.ast();
  for(const option of [{contentTemplate:'schedule'},{contentTemplate:'absent'},{design:{pattern:'bands',accent:'#bad'}},
    {design:{pattern:'missing',accent:'#123456'}}]){
    assert.throws(()=>s.apply({kind:'word.insertTable',rows:2,columns:2,...option}),/模板|图案/);
    assert.equal(s.ast(),base);
  }
  s.close();
});
