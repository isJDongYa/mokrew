import assert from 'node:assert/strict';
import {select,setup,xmlPart} from './docx-session-command.mjs';
import {square,line,rotate,resize,part,withLine,geometry,shapes,verify} from './docx-vml-resize.mjs';
select('vml-size','D126','center',s=>{
  setup(s,rotate);
  return {archive:true,command:resize,invalid:[{...resize,width:-1},{...resize,drawingId:'missing-neighbor'}],
    async read({w,ui,query}){
      const value=[];
      for(const id of [square,line])value.push(geometry((await query('drawings',{id})).item));
      assert.deepEqual(shapes(w),value);assert.deepEqual(shapes(ui),value);
      return value;
    },
    verify(a,b){
      verify(a.value,false);verify(b.value,true);
      return {initial:a.value,resized:b.value};
    },
    full(ast,value){assert.deepEqual(shapes(ast.word),value)},
    inspect(after,before){
      const segment=bytes=>xmlPart(bytes,part).match(/<v:line\b[^>]+>[\s\S]*?<\/v:line>/u)?.[0];
      const neighbor=segment(before);assert.ok(neighbor);
      assert.equal(segment(after),neighbor);
      return {neighbor};
    },
  };
},withLine);
