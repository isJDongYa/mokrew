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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {unzipSync} from 'fflate';
import {select,open,missing} from '../docx-session-command.mjs';
import {files,cases,expected,catalog,fixture} from '../docx-legacy-field-copy.mjs';
const { readWordLinkedField } = await installed('growth.document.docx/dist/engine/docxRuntime/wordLinkedFields.js');

const command={kind:'word.refreshFields',locale:'en-US',report:true};
const rows=word=>word.fields.map(f=>[f.instruction,f.result]);
select('legacy-field-copy','D072','language-and-path',(s,w)=>{
  assert.deepEqual(rows(w),expected(false));
  assert.deepEqual(cases.slice(-2).map(([instruction])=>readWordLinkedField(instruction).source),
    ['E:\\Route notes\\record.docx','E:\\Route notes\\plan.png']);
  const changes=s.apply(command);
  const details=changes.diagnostics.map(n=>n.reason);
  assert.deepEqual(details,cases.map(([, ,value])=>value?'field-updated':'field-unsupported-or-unresolved'));
  assert.ok(s.undo());
  return {archive:true,command,invalid:[{...command,fieldIds:[missing]}],
    async read({w,ui,query}){
      const values=rows(w);
      assert.deepEqual(rows(ui),values);
      const fields=(await query('fields',{limit:50})).items;
      const items=await Promise.all(fields.map(async({id})=>(await query('fields',{id})).field));
      assert.deepEqual(items.map(f=>[f.instruction,f.result]),values);
      return values;
    },
    verify(a,b){
      assert.deepEqual(a.value,expected(false));
      assert.deepEqual(b.value,expected(true));
      return {before:a.value,after:b.value,details};
    },
    full(ast,values){assert.deepEqual(rows(ast.word),values)},
    async inspect(saved,original,full){
      const left=unzipSync(original),right=unzipSync(saved);
      if(!full)assert.deepEqual(right[catalog],left[catalog]);
      const cold=open(files[0],saved);
      try{
        assert.deepEqual(rows(cold.ast().word),expected(true));
        const schema=await cold.validateSchema();
        const prior=open(files[0],original);
        const old=await prior.validateSchema();
        prior.close();
        const summary=report=>report.issues.map(i=>[i.part,i.category,i.xpath]);
        assert.deepEqual(summary(schema),summary(old));
        assert.ok(schema.issues.every(i=>i.part!=='word/document.xml' && i.part!==catalog));
        return {retained:summary(schema)};
      }finally{cold.close()}
    },
  };
},fixture);
