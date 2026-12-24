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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {select,xmlPart} from './docx-session-command.mjs';
import {legacyExitFixture,remote} from './docx-exit-fixture.mjs';
const main='word/document.xml',rels='word/_rels/document.xml.rels';
function checkRelationships(bytes,before,mode) {
  const normalized=b=>mode==='full'?xmlPart(b,rels).replace(/^<\?xml[^>]*>/u,''):xmlPart(b,rels);
  assert.equal(normalized(bytes),normalized(before));
}
const prepare=flag=>input=>{
  const zip=unzipSync(input);zip[main]=strToU8(legacyExitFixture(strFromU8(zip[main]),zip,flag));return zipSync(zip);
};
const link=p=>p.runs.map(r=>[r.text,r.href,r.linkTip,r.linkHistory]);
const readModel=w=>({values:w.fields.filter(f=>f.sourcePartPath===main).slice(0,6).map(f=>f.result),
  links:w.blocks.slice(5,8).map(link),form:w.fields[0].legacyForm});
const common={archive:true,
  async read({w,ui,query}){
    const info=readModel(w);assert.deepEqual(info,readModel(ui));
    const rows=(await query('fields')).items;
    assert.deepEqual(rows.slice(0,6).map(f=>f.result),info.values);
    assert.equal(rows[5].href,'#Reading');assert.equal(rows[5].linkTip,'Go to entry');
    const {legacyForm:form}=(await query('fields',{id:w.fields[0].id})).field;
    assert.deepEqual(form,info.form);
    assert.equal(form.entryMacro,'OnEntry');assert.equal(form.exitMacro,'OnExit');
    for(const [i,p] of w.blocks.slice(5,8).entries())assert.deepEqual(link(await query('paragraph',{id:p.id})),info.links[i]);
    return info;
  },
  full(ast,expected){assert.deepEqual(readModel(ast.word),expected)}
};
for (const mode of ['yes','no','absent'])select('form'+mode,'D008','exit-'+mode,(_s,w)=>{
  const command={kind:'word.fillLegacyFormField',fieldId:w.fields[0].id,value:'12'};
  return {...common,command,invalid:[{...command,value:'9999'},{...command,value:'abc'}],
    verify(a,b){
      assert.equal(a.value.form.calcOnExit,mode==='absent'?undefined:mode==='yes');
      assert.deepEqual(a.value.values,['3','13','3','held','locked','Entry']);
      assert.deepEqual(a.value.links,[[['Entry','#Reading','Go to entry',undefined]],
        [['External',remote,'Open register',true]],[['Internal','#Reading','View field',false]]]);
      assert.deepEqual(b.value,{...a.value,values:mode==='yes'?['12','22','12','56','locked','Entry']:['12','13','3','held','locked','Entry']});
      return b.value;
    },
    inspect(bytes,before,mode){
      const xml=xmlPart(bytes,main);
      checkRelationships(bytes,before,mode);
      assert.match(xml,/w:entryMacro w:val="OnEntry"/u);assert.match(xml,/w:exitMacro w:val="OnExit"/u);
      return {kept:true};
    }};
},prepare(mode));
select('linkHistory','D008','history',(_s,w)=>{
  const paragraphId=w.blocks[7].id;
  const edit=(history,href='#Reading')=>({kind:'word.setParagraph',paragraphId,
    runs:[{text:'Updated',href,linkTip:'Changed display',linkHistory:history}]});
  return {...common,command:edit(true),invalid:[edit('bad'),edit(true,'data:,blocked')],
    verify(a,b){
      assert.deepEqual(b.value,{...a.value,links:[...a.value.links.slice(0,2),[['Updated','#Reading','Changed display',true]]]});
      return b.value;
    },
    inspect(bytes,before,mode){
      const xml=xmlPart(bytes,main);
      checkRelationships(bytes,before,mode);
      assert.match(xml,/<w:hyperlink[^>]*w:anchor="Reading"[^>]*w:history="1"/u);
      return {history:true};
    }};
},prepare('yes'));
