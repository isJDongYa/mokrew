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
import {select,setup,xmlPart} from './docx-session-command.mjs';
import {fixture,groups,main,values,verify} from './docx-intrinsic-fields.mjs';

const refresh={kind:'word.refreshFields',report:true,locale:'en-US'};
const invalid=[{...refresh,fieldIds:['absent']}];
const read=async({w,ui,query})=>{
  const rows=values(w);
  assert.deepEqual(values(ui),rows);
  const fields=(await query('fields',{limit:100})).items;
  assert.deepEqual(fields.map(f=>f.intrinsic),rows.map(v=>v.display));
  for (const [i,f] of fields.entries()) {
    const {field}=await query('fields',{id:f.id});
    assert.equal(field.hasCachedResult,rows[i].mode==='simple'||rows[i].boundaries.includes('separate'));
    assert.equal(field.result,rows[i].cache);assert.deepEqual(field.intrinsic,rows[i].display);
  }
  return rows;
};
function full(ast,rows){assert.deepEqual(values(ast.word),rows)}
for (const group of groups) {
  const {id,expected,moved,name}=group;
  for(const repr of ['simple','complex']){
    select('intrinsic','D082',id+'-'+repr,()=>({
      archive:true,command:refresh,read,invalid,full,
      verify(a,b){
        verify(a.value,expected,false);verify(b.value,expected,true);
        assert.deepEqual(a.w.blocks.map(p=>p.text.slice(3)),b.w.blocks.map((p,i)=>p.text.slice(b.value[i].cache.length)));
        return {old:a.value,next:b.value};
      },
      inspect(after){
        const xml=xmlPart(after,main);
        assert.ok(!xml.includes('>OLD<'));
        assert.equal((xml.match(/w:fldCharType="separate"/gu)??[]).length,0);
        return {clean:true,cache:repr==='simple'};
      },
    }),bytes=>fixture(bytes,[group],repr));
  }
  if (moved) select('intrinsic','D082',id+'-move',(s,w)=>{
    setup(s,refresh);
    const to=w.blocks.at(-1).id,paragraphIds=[w.blocks[2].id];
    const command={kind:'word.moveParagraphs',paragraphIds,targetParagraphId:to,position:'after'};
    return {archive:true,command,read,full,invalid:[{...command,targetParagraphId:paragraphIds[0]}],
      verify(a,b){
        verify(a.value,expected,true);verify(b.value,moved,true);
        assert.deepEqual(b.w.blocks.map(p=>p.text),[0,1,3,4,2].map(i=>a.w.blocks[i].text));
        return {old:a.value,next:b.value};
      }};
  },bytes=>fixture(bytes,[group],'complex'));
  if (name==='AUTONUM') select('intrinsic','D082',id+'-insert',(s,w)=>{
    setup(s,refresh);
    const anchor=w.blocks[1].id;
    const command={kind:'document.batch',commands:[
      {kind:'word.insertParagraph',afterParagraphId:anchor,paragraphId:'word:para:F10DB011',text:' Extra!'},
      {kind:'word.insertField',paragraphId:'word:para:F10DB011',offset:0,instruction:'AUTONUM',result:'stale',representation:'complex'}]};
    return {archive:true,command,read,full,invalid,
      verify(a,b){
        verify(a.value,expected,true);verify(b.value,['1.','1.','2.','3:','1.','1.','II.','1.'],true);
        assert.equal(b.w.blocks[2].text,' Extra!');assert.match(b.w.blocks[3].text,/3!$/u);
        return {old:a.value,next:b.value};
      }};
  },bytes=>fixture(bytes,[group],'complex'));
}
