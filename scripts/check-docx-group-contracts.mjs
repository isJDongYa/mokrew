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
import {clean,select,setup,xmlPart} from './docx-session-command.mjs';
import {mixedAxes,rotatedTree} from './docx-group-contract-cases.mjs';

const key='group-actions';
const item=n=>({id:n.modelId,kind:n.kind,x:n.x,y:n.y,width:n.width,height:n.height,rotation:n.rotation,
  flipH:n.flipH,flipV:n.flipV,padding:n.padding,geometry:n.geometry,crop:n.crop,children:n.items?.map(item)});
const view=n=>clean({id:n.drawingId,kind:n.drawingKind,width:n.width,height:n.height,
  x:n.anchor?.horizontal,y:n.anchor?.vertical,rotation:n.rotation,flipH:n.flipH,flipV:n.flipV,
  crop:n.crop,group:n.group?.items?.map(item),geometry:n.geometry});
const images=w=>w.blocks.flatMap(b=>b.runs??[]).flatMap(r=>r.image?[r.image]:[]);
const read=async({w,ui,query})=>{
  const result=images(w).map(view);
  assert.deepEqual(images(ui).map(view),result);
  const drawings=(await query('drawings',{limit:30})).items;
  const byAgent=[];
  for(const row of drawings)byAgent.push(view((await query('drawings',{id:row.id})).item));
  assert.deepEqual(byAgent,result);
  return result;
};
const ids=['970','971','972'],group={kind:'word.groupShapes',drawingIds:ids};
select(key,'D145','mixed-frames',()=>({read,command:group,archive:true,
  invalid:[{...group,drawingIds:['970','970']},{...group,drawingIds:['971','missing']}],
  verify(a,b){
    const [merged]=b.value;
    assert.equal(b.value.length,1);
    assert.deepEqual([merged.x.offset,merged.y.offset,merged.width,merged.height],[84,225,436,120]);
    const children=merged.group[0].children;
    assert.deepEqual(children.map(p=>p.id),ids);
    for(const [i,p] of a.value.entries()){
      const c=children[i];
      assert.equal(merged.x.offset+c.x/12700,p.x.offset+(p.x.relativeFrom==='page'?0:90));
      assert.equal(merged.y.offset+c.y/12700,p.y.offset+(p.y.relativeFrom==='page'?0:72));
      assert.deepEqual([c.width/12700,c.height/12700,c.rotation],[p.width,p.height,p.rotation??0]);
    }
    assert.deepEqual(children[2].crop,a.value[2].crop);
    return merged;
  },
}),mixedAxes);
select(key,'D145','mixed-release',s=>{
  setup(s,group);const drawingId=images(s.ast().word)[0].drawingId;
  const command={kind:'word.ungroupShapes',drawingId};
  return {read,command,archive:true,invalid:[{...command,drawingId:ids[0]}],
    verify(a,b){
      const result=b.value.map(p=>[p.id,p.x.offset,p.y.offset,p.width,p.height,p.rotation??0]);
      assert.deepEqual(result,[['970',84,245,125,58,0],['971',252,285,116,60,15],['972',420,225,100,60,0]]);
      assert.deepEqual(b.value[2].crop,a.value[0].group[0].children[2].crop);
      return result;
    }};
},mixedAxes);

const fallback=bytes=>xmlPart(bytes,'word/document.xml').match(/<mc:Fallback>.*?<\/mc:Fallback>/su)[0];
const nested={kind:'word.transformGroupMembers',drawingId:'75',parentIds:['102'],drawingIds:['103'],operation:'clockwise'};
select(key,'D116','nested',()=>({read,archive:true,command:nested,
  invalid:[{...nested,parentIds:[]},{...nested,parentIds:['104']},{...nested,drawingIds:['101']},
    {...nested,drawingIds:['103','103']},{...nested,drawingIds:['103','101'],operation:'right'}],
  verify(a,b){
    const want=clean(a.value),p=want[0].group[0].children[1];
    assert.equal(p.rotation,90);assert.equal(p.flipH,true);
    assert.equal(p.children[0].rotation,0);p.children[0].rotation=90;
    assert.deepEqual(b.value,want);
    return p;
  },
  inspect(bytes,prior){assert.equal(fallback(bytes),fallback(prior));return {fallback:'unchanged'}},
}));

const move={...nested,operation:'move',deltaX:11,deltaY:-20};
select(key,'D116','nested-movement',()=>({read,archive:true,command:move,
  invalid:[{...move,deltaX:'11'},{...move,deltaY:.25},{...move,deltaY:undefined},{...move,deltaX:Number.MAX_SAFE_INTEGER},
    {...move,parentIds:[]},{...move,parentIds:['104']},{...move,drawingIds:['103','103']}],
  verify(a,b){
    const expected=clean(a.value),target=expected[0].group[0].children[1].children[0];
    target.x+=move.deltaX;target.y+=move.deltaY;
    assert.deepEqual(b.value,expected);
    return target;
  },
  inspect(bytes,prior){assert.equal(fallback(bytes),fallback(prior));return {fallback:'unchanged'}},
}));

select(key,'D116','rotate-reflect',()=>({read,archive:true,command:{kind:'word.ungroupShapes',drawingId:'75'},
  invalid:[{kind:'word.ungroupShapes',drawingId:'102'}],
  verify(a,b){
    const before=a.value[0],outer=before.group[0],inner=outer.padding;
    assert.deepEqual([outer.rotation,outer.flipH],[90,true]);assert.equal(b.value.length,2);
    const checks=[];
    for(const [i,p] of outer.children.entries()){
      const dx=((p.x+p.width/2-inner.x)/inner.width-.5)*before.width;
      const dy=((p.y+p.height/2-inner.y)/inner.height-.5)*before.height;
      const expected=[before.x.offset+before.width/2-dy,before.y.offset+before.height/2-dx];
      const out=b.value[i];const center=[out.x.offset+out.width/2,out.y.offset+out.height/2];
      assert.equal(out.id,p.id);
      for(let i=0;i<2;i++)assert.ok(Math.abs(center[i]-expected[i])<=1/12700,JSON.stringify({center,expected}));
      assert.equal(out.width,p.width/inner.width*before.width);assert.equal(out.height,p.height/inner.height*before.height);
      const angle=out.group?.[0].rotation??out.rotation,flip=out.group?.[0].flipH??out.flipH;
      assert.equal(angle??0,90-p.rotation);assert.equal(!!flip,!p.flipH);
      if(p.children)assert.deepEqual(out.group[0].children,p.children);
      checks.push({center,expected,angle,flip});
    }
    return checks;
  },
  inspect(bytes,prior){assert.equal(fallback(bytes),fallback(prior));return {fallback:'unchanged'}},
}),rotatedTree);
