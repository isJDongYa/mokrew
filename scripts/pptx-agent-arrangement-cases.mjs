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

// Resolve all four page-space corners independently of the editor transforms.
function world(shape, parent) {
  const locate = (item,u,v) => {
    const { x,y,width:w,height:h }=item.bounds;
    const angle=(item.rotation ?? 0)*Math.PI/180;
    const dx=(u-.5)*w*(item.flipHorizontal ? -1 : 1);
    const dy=(v-.5)*h*(item.flipVertical ? -1 : 1);
    return [x+w/2+Math.cos(angle)*dx-Math.sin(angle)*dy, y+h/2+Math.sin(angle)*dx+Math.cos(angle)*dy];
  };
  return [[0,0],[1,0],[0,1],[1,1]].map(([u,v])=>{
    const [x,y]=locate(shape,u,v);
    if (!parent) return [x,y];
    const child=parent.childBounds;
    return locate(parent,(x-child.x)/child.width,(y-child.y)/child.height);
  });
}
function bounds(shape) {
  const corners=world(shape);
  const x=corners.map(p=>p[0]), y=corners.map(p=>p[1]);
  return {left:Math.min(...x),top:Math.min(...y),right:Math.max(...x),bottom:Math.max(...y)};
}
function close(actual,expected) {
  assert.ok(Math.abs(actual-expected)<=1,actual+' != '+expected+' within 1 EMU');
}

export function registerPptxAgentArrangementCases({scenario,cmd,batch,prepare,fromOriginal}) {
  const slideId='256', ids=['3','4','5'];
  const shape=async (ctx,shapeId,slideId='256')=>(await ctx.read({scope:'shape',slideId,shapeId})).shape;
  const select=ctx=>ctx.d.ast().presentation.slides[0].elements;
  const source=(ctx,n,index=0)=>fromOriginal(n,deck=>deck.slides[index].elements)(ctx.original);
  const item=(list,id)=>list.find(node=>node.id===id);
  const fixture=prepare('04',batch(...ids.map((shapeId,i)=>cmd('setShapeTransform',{slideId,shapeId,rotation:[17,90,40][i],
    bounds:{x:[420000,1840000,5900000][i],y:800000+280000*i,width:900000+i*10000,height:400000}}))));
  for (const [key,kind,fields] of [
    ['PC-104-slide','alignShapes',{relativeTo:'slide',alignment:'top'}],
    ['PC-104-selection','alignShapes',{relativeTo:'selection',alignment:'middle'}],
    ['PC-106','distributeShapes',{direction:'horizontal'}],
    ['PC-117','rotateShapes',{deltaDegrees:90}],
  ]) {
    scenario(key,'04',cmd(kind,{slideId,shapeIds:ids,...fields}),async ctx=>{
      const items=await Promise.all(ids.map(id=>shape(ctx,id)));
      const initial=source(ctx,'04');
      const originals=ids.map(id=>item(initial,id));
      const current=items.map(bounds), previous=originals.map(bounds);
      assert.deepEqual(select(ctx).map(e=>e.id),initial.map(e=>e.id));
      for (const [i,node] of items.entries()) {
        const old=originals[i];
        assert.equal(node.text,old.text);
        assert.equal(node.bounds.width,old.bounds.width);
        assert.equal(node.bounds.height,old.bounds.height);
        assert.equal(node.rotation,old.rotation+(ctx.changed&&key==='PC-117'?90:0));
        if(!ctx.changed) assert.deepEqual(node.bounds,old.bounds);
      }
      if (ctx.changed) {
        if (key==='PC-104-slide') current.forEach(b=>close(b.top,0));
        if (key==='PC-104-selection') {
          const center=(Math.min(...previous.map(b=>b.top))+Math.max(...previous.map(b=>b.bottom)))/2;
          current.forEach(b=>close((b.top+b.bottom)/2,center));
        }
        if (key==='PC-106') {
          close(current[0].left,previous[0].left);
          close(current[2].right,previous[2].right);
          close(current[1].left-current[0].right,current[2].left-current[1].right);
        }
        if (key==='PC-117') {
          const x=(420000+5900000+920000)/2, y=(800000+1360000+400000)/2;
          items.forEach(({bounds:b},i)=>{
            const prior=originals[i].bounds;
            close(b.x+b.width/2,x-(prior.y+prior.height/2-y));
            close(b.y+b.height/2,y+(prior.x+prior.width/2-x));
          });
        }
      }
      const lock=cmd('setShapeLocks',{slideId,shapeId:'4',locks:{noMove:true}});
      if (!ctx.changed) await ctx.reject(batch(lock,ctx.command),/noMove|locked/u);
      return items.map(n=>[n.bounds,n.rotation]);
    },fixture);
  }

  const arrange=(name,fields)=>cmd(name,{slideId:'257',...fields});
  for (const anchor of ['top','middle','bottom']) {
    const target={slideId:'257',shapeId:'4'};
    const selector={scope:'layout',...target,detail:true};
    const fixture=prepare('18',batch(
      arrange('setShapeTransform',{shapeId:'7',bounds:{x:2525000,y:2487000,width:5945000,height:2192000}}),
      arrange('setShapeTransform',{shapeId:'4',rotation:31,flipVertical:anchor==='bottom',
        bounds:{x:3450000,y:3060000,width:1890000,height:160000}}),
      arrange('setTextBoxProperties',{shapeId:'4',properties:{overflow:'shape-autofit',anchor}})));
    scenario('PL-13-'+anchor,'18',async (_bytes,call)=>{
      const result=await call('preview',{view:'pptx-agent-ast',selector});
      const command=result.content.pptx.boxes.items[0].resize;
      assert.equal(command?.kind,'presentation.setShapeTransform');
      return command;
    },async ctx=>{
      const group=item(source(ctx,'18',1),'7');
      const original=item(group.children,'4');
      const liveGroup=item(ctx.d.ast().presentation.slides[1].elements,'7');
      assert.deepEqual(liveGroup.bounds,group.bounds);
      assert.deepEqual(liveGroup.childBounds,group.childBounds);
      assert.equal(liveGroup.rotation,20);
      const member=await shape(ctx,'4','257');
      assert.deepEqual(member.groupPath,['7']);
      assert.equal(member.rotation,31);
      assert.deepEqual(member.bounds,ctx.changed?ctx.command.bounds:original.bounds);
      const current=(await ctx.read(selector)).boxes.items[0];
      assert.equal(current.anchor,anchor);
      assert.equal(current.expansion.amount,ctx.changed?0:ctx.command.bounds.height-original.bounds.height);
      assert.ok(ctx.command.bounds.height>original.bounds.height);
      assert.deepEqual(current.resize,ctx.changed?undefined:ctx.command);
      const anchored=points=>points[0].map((x,i)=>
        (anchor==='top'?x+points[1][i]:anchor==='bottom'?points[2][i]+points[3][i]:x+points[3][i])/2);
      const before=anchored(world(original,group));
      const after=anchored(world(member,liveGroup));
      for(let i=0;i<2;i++)close(before[i],after[i]);
      const next=await shape(ctx,'5','257');
      assert.deepEqual(next.bounds,item(group.children,'5').bounds);
      for(const node of [member,next]) {
        const points=world(node,liveGroup);
        const [x,y]=points[0].map((n,i)=>Math.round((n+points[3][i])/2));
        const region={x,y,width:1,height:1};
        const {hits}=await ctx.read({scope:'region',page:2,region,snapshot:ctx.snapshot});
        const matches=hits.items.filter(n=>['4','5'].includes(n.shapeId));
        assert.deepEqual(matches.map(n=>n.shapeId),[node.shapeId]);
      }
      return [member.bounds,current.expansion.amount,after,next.bounds];
    },fixture);
  }

  const scale = (width,height) => arrange('scaleShapes',{shapeIds:['2','7'],bounds:{x:1371600,y:2438400,width,height}});
  const baseHeight=2413000+2571750-1219200;
  scenario('PC-118','18',scale(20383500,baseHeight*2),async ctx=>{
    const baseline=source(ctx,'18',1);
    const group=item(baseline,'7');
    const live=ctx.d.ast().presentation.slides[1].elements;
    const updated=item(live,'7');
    assert.deepEqual(updated.childBounds,group.childBounds);
    const factor=ctx.changed?2:1;
    const summary=[];
    for(const id of ['2','4','5']){
      const old=id==='2'?item(baseline,id):item(group.children,id);
      const current=await shape(ctx,id,'257');
      assert.equal(current.text,old.text);
      assert.deepEqual(current.groupPath,id==='2'?[]:['7']);
      const before=world(old,id==='2'?undefined:group);
      const after=world(current,id==='2'?undefined:updated);
      for(const [i,point] of before.entries())point.forEach((x,j)=>close(after[i][j],x*factor));
      summary.push([id,current.bounds,current.text]);
    }
    assert.ok(item(live,'2').locks.noChangeAspect);
    await ctx.reject(scale(20383500,baseHeight),/aspect|locked/u);
    return summary;
  },prepare('18',arrange('setShapeLocks',{shapeId:'2',locks:{noChangeAspect:true}})));
  const step=arrange('nudgeShapes',{shapeIds:['2','4','5'],dx:27,dy:-19});
  const shift=arrange('translateShapes',{shapeIds:['2','4'],deltaX:234567,deltaY:9876});
  const lockSibling=prepare('18',arrange('setShapeLocks',{shapeId:'5',locks:{noMove:true}}));
  const ungroup=arrange('ungroupShape',{shapeId:'7'});
  const link=prepare('18',arrange('setShapeAction',{shapeId:'4',action:{kind:'slide',targetSlideId:'256'}}));
  const update=arrange('setShapeTransform',{shapeId:'4',rotation:35,flipVertical:true,
    bounds:{x:3018400,y:2540300,width:2100000,height:953550}});
  for(const [key,edit,prepareFile] of [['PC-113',step,lockSibling],['PC-134',update,link],['PC-135',shift,lockSibling],['PC-136',ungroup,link]]) {
    scenario(key,'18',edit,async ctx=>{
      const prior=source(ctx,'18',1), original=item(prior,'7');
      const current=ctx.d.ast().presentation.slides[1].elements;
      const split=ctx.changed && key==='PC-136';
      const group=item(current,'7');
      const ids=prior.map(n=>n.id).flatMap(id=>split&&id==='7'?['4','5']:[id]);
      assert.deepEqual(ids,current.map(n=>n.id));
      const result=[];
      for(const id of ['2','4','5']) {
        const member=id!=='2';
        const old=item(member?original.children:prior,id);
        const live=await shape(ctx,id,'257');
        assert.deepEqual(live.groupPath,member&&!split ? ['7'] : []);
        assert.deepEqual(live.clickAction,old.clickAction);
        const actual=world(live,member?group:undefined);
        if(ctx.changed && key==='PC-134' && id==='4') {
          assert.deepEqual(live.bounds,edit.bounds);
          assert.equal(live.rotation,35);
          assert.equal(live.flipVertical,true);
          assert.deepEqual(actual,world({...old,...edit},original));
        } else {
          const start=world(old,member?original:undefined);
          const moved=ctx.changed && id!=='5' && ['PC-113','PC-135'].includes(key);
          for (const [i,[x,y]] of actual.entries()) {
            close(x,start[i][0]+(moved?(edit.dx??edit.deltaX):0));
            close(y,start[i][1]+(moved?(edit.dy??edit.deltaY):0));
          }
        }
        result.push([id,live.bounds,live.rotation,live.groupPath]);
      }
      if (key==='PC-135') {
        await ctx.reject({...shift,shapeIds:['2','4','5']},/locked/u);
        await ctx.reject({...shift,shapeIds:['7','4']},/overlap/u);
        await ctx.reject({...shift,shapeIds:['4','999']},/missing/u);
      }
      if (key==='PC-113') await ctx.reject({...step,dy:.5},/integral/u);
      return result;
    },prepareFile);
  }

  const pair=['4','5'];
  const unlockGroup=prepare('19',batch(...pair.map(shapeId=>cmd('setShapeLocks',{slideId,shapeId,locks:{noGrp:false}}))));
  scenario('PC-111','19',cmd('groupShapes',{slideId,shapeIds:['5','4'],name:'Transfer'}),async ctx=>{
    const old=source(ctx,'19'), current=select(ctx), group=current.find(n=>n.name==='Transfer');
    const order=nodes=>nodes.flatMap(n=>n.children?.map(c=>c.id)??[n.id]);
    assert.deepEqual(order(current),order(old));
    if(ctx.changed) assert.deepEqual(group.children.map(c=>c.id),pair);
    for (const id of pair) {
      const target=await shape(ctx,id);
      assert.deepEqual(target.groupPath,ctx.changed?[group.id]:[]);
      assert.deepEqual(world(target,group),world(item(old,id)));
    }
    const connection=await shape(ctx,'8');
    assert.deepEqual(connection.startConnection,{shapeId:'4',index:1});
    assert.deepEqual(connection.endConnection,{shapeId:'5',index:3});
    const timing=(await ctx.read({scope:'timing',slideId})).animations.items;
    assert.ok(timing.some(row=>row.triggerShapeId==='4'&&row.targetShapeId==='5'));
    return [group?.id,current.map(n=>n.id),timing.map(e=>e.id)];
  },unlockGroup);

  for(const [label,position] of [['up',4],['down',2],['top',6]]) {
    scenario('PC-116-'+label,'18',cmd('reorderShape',{slideId,shapeId:'4',position}),async ctx=>{
      const old=source(ctx,'18').map(o=>o.id), now=select(ctx).map(o=>o.id);
      if(ctx.changed) {old.splice(old.indexOf('4'),1);old.splice(position,0,'4')}
      assert.deepEqual(now,old);
      const member=await shape(ctx,'4');
      assert.equal(member.position,now.indexOf('4'));
      return now;
    });
  }
  const mixed=prepare('18',batch(cmd('setShapeHidden',{slideId,shapeId:'4',hidden:true}),
    cmd('setShapeLocks',{slideId,shapeId:'6',locks:{noSelect:true}})));
  scenario('PC-137','18',cmd('setShapesHidden',{slideId,shapeIds:pair,hidden:true}),async ctx=>{
    for(const shapeId of ['4','5','6']) {
      assert.equal(!!(await shape(ctx,shapeId)).hidden,shapeId==='4'||ctx.changed&&shapeId==='5');
    }
    await ctx.reject({...ctx.command,shapeIds:['4','5','6'],hidden:false},/noSelect/u);
    return (await shape(ctx,'5')).hidden;
  },mixed);
}
