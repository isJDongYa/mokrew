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
import {select} from './docx-session-command.mjs';
import {fixture,inspect,ownerState,targets,owner,landing,checkTargets} from './docx-command-list-fixture.mjs';

select('drawing-lists','D035','rebind',()=>{
  const move=drawingId=>({kind:'word.moveImageAnchor',drawingId,paragraphId:landing,offset:0});
  return {archive:true,command:move('2'),invalid:targets.map((_,i)=>move(String(8100+i))),inspect,
    async read({w,ui,query}){
      const model=ownerState(w);assert.deepEqual(ownerState(ui),model);
      const {item}=await query('drawings',{id:'2'});
      assert.equal(item.paragraphId,model.paragraph);
      assert.deepEqual(checkTargets(item.retainedCommands),model.targets);
      assert.deepEqual(item.operations,['word.setImageProperties','word.replaceImage']);
      for(const [i] of targets.entries()){
        await assert.rejects(query('drawings',{id:String(8100+i)}),/失效|不唯一/u);
      }
      return model;
    },
    verify(a,b){
      assert.equal(a.value.paragraph,owner);assert.equal(b.value.paragraph,landing);
      assert.deepEqual(a.value.targets,b.value.targets);
      return b.value;
    },
    full(ast,result){assert.deepEqual(ownerState(ast.word),result)},
  };
},fixture);
