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
import {select,xmlPart} from './docx-session-command.mjs';
import {id,fixture,styles,main,values,token,missing} from './docx-ligature-cases.mjs';
for (const enabled of [true,false])select('ligature','D140',enabled?'enabled':'default',()=>{
  const goals=styles.slice().reverse();
  const edit=(n,ligatures)=>({kind:'word.setRunFormat',paragraphId:id(n),startOffset:0,endOffset:token.length,format:{ligatures}});
  return {archive:true,command:{kind:'document.batch',commands:goals.map((name,n)=>edit(n,name))},invalid:[edit(0,'futureCombination')],
    async read({w,ui,query}){
      const rows=w.blocks.slice(0,18).map(values);
      assert.deepEqual(rows,ui.blocks.slice(0,18).map(values));
      for(let n=0;n<rows.length;n++)assert.deepEqual(values(await query('paragraph',{id:id(n)})),rows[n]);
      return rows;
    },
    verify(a,b){
      for (const [state,list] of [[a,styles],[b,goals]]) {
        assert.deepEqual(state.value,[...list,'standard','futureCombination'].map((value,i)=>[[token,value,enabled,i===16?missing:'Baskerville']]));
      }
      return {before:a.value,after:b.value};
    },
    full(ast,rows){assert.deepEqual(ast.word.blocks.slice(0,18).map(values),rows)},
    inspect(saved){const xml=xmlPart(saved,main);assert.ok(xml.includes('w14:val="futureCombination"'));return {preserved:true}},
  };
},bytes=>fixture(bytes,{enabled}));
