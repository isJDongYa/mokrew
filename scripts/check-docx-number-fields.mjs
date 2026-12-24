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
// Numbering entered via an insertion point is a formatted numeric field.
// List continuation and paragraph numbering are independent.
import assert from 'node:assert/strict';
import {select,setup,xmlPart} from './docx-session-command.mjs';
const formats=['Arabic','ALPHABETIC','alphabetic','ROMAN','roman','ZODIAC1','ZODIAC2',
  'CHINESENUM2','CHINESENUM3','CHINESENUM4','GB1','GB2','GB3','GB4',''];
const target=['4','D','d','IV','iv','丁','卯','肆','四','肆元整','⒋','⑷','④','㈣','4'];
const instructions=formats.map(name=>'= 4'+(name?' \\* '+name:'')+' \\* MERGEFORMAT');
const refresh={kind:'word.refreshFields',report:true};
select('numbers','D008','formats',(s,w)=>{
  const ids=w.blocks.filter(b=>b.type==='paragraph'&&b.text.length>3).slice(0,instructions.length).map(b=>b.id);
  assert.equal(ids.length,15);
  for(const [i,paragraphId] of ids.entries()){
    setup(s,{kind:'word.insertField',paragraphId,offset:2,representation:'complex',instruction:instructions[i],result:'stale'});
  }
  const model=w=>{
    const rows=w.fields.filter(f=>ids.includes(f.paragraphId)&&f.instruction.trim().startsWith('= 4'));
    assert.equal(rows.length,15);
    return {values:rows.map(f=>f.result),instructions:rows.map(f=>f.instruction.trim()),
      listed:w.blocks.map(b=>[b.styleId,b.listMarker?.text,b.numbering]),modes:rows.map(f=>f.representation)};
  };
  const fieldIds=s.ast().word.fields.filter(f=>f.instruction.trim().startsWith('= 4')).map(f=>f.id);
  return {archive:true,command:{...refresh,fieldIds},invalid:[{...refresh,fieldIds:['missing']}],
    async read({w,ui,query}){
      const current=model(w);assert.deepEqual(current,model(ui));
      const info=(await query('fields',{limit:100})).items.filter(f=>f.instruction.trim().startsWith('= 4'));
      assert.deepEqual(info.map(f=>f.instruction.trim()),instructions);assert.deepEqual(info.map(f=>f.result),current.values);
      return current;
    },
    verify(a,b){
      assert.deepEqual(a.value.values,instructions.map(()=>'stale'));
      assert.deepEqual(b.value,{...a.value,values:target});
      assert.ok(b.value.modes.every(mode=>mode==='complex'));return b.value;
    },
    full(ast,expected){assert.deepEqual(model(ast.word),expected)},
    inspect(bytes){
      const xml=xmlPart(bytes,'word/document.xml');assert.ok(!xml.includes('stale'));
      return {instructions,values:target};
    }};
});
