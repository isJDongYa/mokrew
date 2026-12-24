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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {select,open,clean,source} from '../docx-session-command.mjs';
import {part,book,inkCopy,recognition,drawing,state,command,checkInk} from '../docx-ink-recognition.mjs';

select('ink-recognition','D109','context',()=>{
  const op=command(recognition);
  return {
    command:op,archive:true,parts:[part],
    invalid:[{...op,drawingId:'1'},{...op,traceId:'sluice'},command(null),
      command({...recognition,interpretationId:'missing'}),command({...recognition,properties:[]}),command({...recognition,alternatives:['gauge']})],
    async read({w,ui,query}){
      const {item}=await query('drawings',{id:'70'});
      assert.ok(item.operations.includes('word.updateInk'));
      const current=clean(state(drawing(w).ink));
      assert.deepEqual(clean(state(drawing(ui).ink)),current);
      assert.deepEqual(clean(state(item.ink)),current);
      return current;
    },
    verify({value:a},{value:b}){
      assert.deepEqual(a.recognitions,[recognition]);assert.deepEqual(b,{...a,recognitions:[]});
      return {recognition,contexts:b.contexts,brushes:b.brushes,traces:b.traces.map(t=>({id:t.id,points:t.points}))};
    },
    inspect:checkInk,
  };
},inkCopy);

test('Recognition requires a unique EMMA interpretation under an InkML trace group',()=>{
  const bytes=readFileSync(join(source,book[0]));
  for(const modify of [
    s=>s.replace('http://www.w3.org/2003/04/emma','urn:foreign'),
    s=>s.replace('http://schemas.microsoft.com/ink/2010/main','http://www.w3.org/2003/InkML'),
    s=>s.replace('id="'+recognition.interpretationId+'"',''),
    s=>s.replace('e:mode="ink"','e:mode="speech"'),
    s=>s.replace('0.31','0.99'),
    s=>s.replace('disjunction-type="recognition"',''),
    s=>s.replace('</e:emma>','<e:group id="neighbour"/></e:emma>'),
    s=>s.replace('</e:literal>','<foreign/></e:literal>'),
    s=>s.replace('type="inkDrawing"','type="paragraph"'),
    s=>s.replace('0BA47F','0BA47'),
    s=>s.replace(/<e:interpretation .*?<\/e:interpretation>/u,'$&$&'),
    s=>s.replace('<annotationXML>','<annotationXML><nested>').replace('</annotationXML>','</nested></annotationXML>'),
  ]){
    const s=open(book[0],inkCopy(bytes,modify));
    try{
      const ast=s.ast();assert.equal(drawing(ast.word).ink.recognitions,undefined);
      assert.throws(()=>s.apply(command(recognition)));
      assert.equal(s.ast(),ast);assert.equal(s.state().format,'docx');
    }finally{s.close()}
  }
});

test('Recognition directly under annotationXML retains the adjacent interpretation data',()=>{
  const bytes=inkCopy(readFileSync(join(source,book[0])),s=>s,true);
  const s=open(book[0],bytes);
  const direct={...recognition,alternatives:[]};
  try{
    const before=state(drawing(s.ast().word).ink);
    assert.deepEqual(before.recognitions,[direct]);
    s.apply(command(direct));
    assert.deepEqual(state(drawing(s.ast().word).ink),{...before,recognitions:[]});
    checkInk(s.save(),bytes);assert.equal(s.state().format,'docx');
  }finally{s.close()}
});
