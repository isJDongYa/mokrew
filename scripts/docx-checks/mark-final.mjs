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
const checkFiles = documentCheck('docx', 'mark-final');
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const mark={kind:'word.setCustomProperty',name:'_MarkAsFinal',valueType:'bool',value:true};
const clear={kind:mark.kind,name:mark.name,remove:true};
const insert={kind:'word.editTextSelection',paragraphId:'word:para:E0000000',startOffset:0,endOffset:0,text:'Updated '};
const marker=s=>s.ast().container.properties.custom.find(p=>p.name===mark.name)?.value;
const blocked={code:'docx-marked-final'};
for (const file of ['docx-01-operations-handbook.docx','docx-25-relief-valve-review.docx']){
  const data=readFileSync(join(checkFiles.fixtures,file));
  test(file+' requires an explicit decision to resume editing after a final mark',()=>{
    const s=open(file,data);
    try{
      assert.throws(()=>s.apply({kind:'document.batch',commands:[mark,insert]}),e=>e.commandIndex===1 && e.cause?.code===blocked.code);
      assert.equal(s.state().dirty,false);assert.deepEqual(s.serialize(),data);
      s.apply(mark);
      const before=s.ast();
      assert.equal(marker(s),true);
      assert.throws(()=>s.plan(insert),blocked);
      assert.throws(()=>s.apply(insert),blocked);
      assert.throws(()=>s.apply({...mark,name:'Other',value:false}),blocked);
      assert.equal(s.ast(),before);
      s.undo();assert.equal(marker(s),undefined);
      s.redo();assert.equal(marker(s),true);
      const output=s.serializeForSave();s.acceptSaved(s.outputReceipt(output));
      assert.ok(!s.state().dirty);
      const a=unzipSync(data),b=unzipSync(output);
      for (const name of Object.keys(a).filter(f=>f.startsWith('word/')))assert.deepEqual(b[name],a[name],name);
      const copy=open(file,output);
      try{
        const values=copy.read({scope:'package',id:'docProps/custom.xml'}).word.part.propertyValues;
        assert.equal(values.issueCount,0);assert.equal(values.items.at(-1).text,'true');
        assert.throws(()=>copy.apply(insert),blocked);
        assert.equal(copy.state().dirty,false);
        copy.apply(clear);assert.equal(marker(copy),undefined);
        copy.undo();assert.throws(()=>copy.apply(insert),blocked);
        copy.redo();copy.apply(insert);
        assert.ok(copy.read({scope:'paragraph',id:insert.paragraphId}).word.text.startsWith(insert.text));
        assert.equal(marker(copy),undefined);
      }finally{copy.close()}
    }finally{s.close()}
  });
}
