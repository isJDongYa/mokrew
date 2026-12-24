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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {select,setup,xmlPart} from './docx-session-command.mjs';
const { wordRunningHeading } = await installed('docx-shared/dist/pagination.js');
import {fixture,title,main,header,results,expected} from './docx-running-reference.mjs';
const refresh={kind:'word.refreshFields',locale:'en-US',report:true};
for(const mode of ['complex','simple'])select('running','D033',mode,s=>{
  setup(s,refresh);
  const edit={kind:'word.setParagraph',paragraphId:title,runs:[{text:'Birch'}]};
  return {archive:true,command:{kind:'document.batch',commands:[edit,refresh]},invalid:[{...refresh,fieldIds:['absent']}],
    async read({w,ui,query}){
      const fields=(await query('fields',{limit:100})).items;

      const story=fields.filter(f=>f.sourcePartPath===header).sort((a,b)=>a.sourceStartOrder-b.sourceStartOrder);
      assert.deepEqual(story.map(f=>f.id),ui.sections[0].headers[0].blocks[0].runs.flatMap(r=>r.fieldId?[r.fieldId]:[]));
      const body=fields.filter(f=>f.sourcePartPath===main);
      assert.deepEqual(body.map(f=>f.result),results(w));assert.deepEqual(results(ui),results(w));
      assert.deepEqual(story.map(f=>f.result),['OLD','OLD','LOCK','OLD']);
      const headings=w.blocks.flatMap((b,i)=>b.styleId==='Heading1'?[{page:i<4?2:4,styleId:b.styleId,text:b.text}]:[]);
      const computed=[1,2,3,4,5].map(page=>story.map(field=>field.locked?field.result:
        wordRunningHeading(field.instruction,page,w.styles,headings)??field.result).join('|'));
      return {results:results(w),computed,headings};
    },
    verify(a,b){
      assert.deepEqual(a.value.computed,expected());assert.deepEqual(b.value.computed,expected('Birch'));
      assert.deepEqual(a.value.results,['Arrow','Bridge','Bridge','Delta']);
      assert.deepEqual(b.value.results,['Arrow','Birch','Birch','Delta']);
      return {before:a.value,after:b.value};
    },
    full(ast,next){assert.deepEqual(results(ast.word),next.results)},
    inspect(a,b){assert.equal(xmlPart(a,header),xmlPart(b,header));return {frozen:header}},
  };
},bytes=>fixture(bytes,mode));
