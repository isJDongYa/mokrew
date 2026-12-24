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
import { test } from 'node:test';
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'extension-elements');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import { strict as assert } from 'node:assert';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixtures = checkFiles.fixtures;
const {readOoxmlArchive}=await installed('document/dist/opc/opc/package.js');
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const thread='http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const mce='http://schemas.openxmlformats.org/markup-compatibility/2006';
const checks=[
  {filename:'xlsx-93-native-range-rules.xlsx',queries:[['xl/worksheets/sheet1.xml',x14,['dataValidation','conditionalFormatting','dataBar']]]},
  {filename:'xlsx-56-notes-and-threaded-review.xlsx',queries:[['xl/persons/person1.xml',thread,['personList','person']],
    ['xl/threadedComments/threadedComment1.xml',thread,['ThreadedComments','threadedComment']]]},
  {filename:'xlsx-112-native-relative-owners.xlsx',queries:[['xl/worksheets/sheet3.xml',x14,['sparkline','sparklineGroups']]]},
  {filename:'xlsx-110-transitional-element-catalog.xlsx',queries:[['xl/worksheets/sheet1.xml',mce,['AlternateContent','Choice','Fallback']]]},
];
test('V003 authored extension elements survive AST edits and reopen', () => withDocumentWorkspace(checkFiles.output, 'Normative source checks', async (root, dispatch) => {
  for(const {filename,queries} of checks) {
    const path=join(root,filename);
    copyFileSync(join(fixtures,filename),path);
    const open=async()=>(await dispatch('document.open',{path})).id;
    const id=await open();
    const source=async(id,part,namespace,name)=>{
      const result=await dispatch('document.preview',{id,view:'workbook-compatibility',mode:'nodes',part,query:`name={${namespace}}${name}`});
      assert.ok(result.content.total>0,filename+' has '+name);
      for(const item of result.content.rows){
        assert.equal(item.qualifiedName,`{${namespace}}${name}`);
        assert.equal(item.source.id,`xlsx:xml:${part}#${item.source.start}-${item.source.end}`);
        assert.ok(item.element.path && item.source.start>=0 && item.source.end>item.source.start);
      }
      return result.content.rows.map(({value,element})=>[value,element.path]);
    };
    const original=readOoxmlArchive(readFileSync(path));
    const authored=[];
    for(const [part,namespace,names] of queries) for(const name of names) authored.push([part,namespace,name,await source(id,part,namespace,name)]);
    await dispatch('document.mode',{id,edit:true});
    await dispatch('document.command',{id,command:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'M20',value:'Source inspection revision'}});
    await dispatch('document.save',{id});
    await dispatch('document.discard',{id});
    const archived=readOoxmlArchive(readFileSync(path));
    const reopened=await open();
    for(const [part,namespace,name,previous] of authored){
      assert.deepEqual(await source(reopened,part,namespace,name),previous);
      if(part!=='xl/worksheets/sheet1.xml') assert.deepEqual(archived.get(part),original.get(part));
      console.log(`${filename}: ${part} {${namespace}}${name} ${previous.length} source occurrences restored`);
    }
    await dispatch('document.discard',{id:reopened});
  }
}));
