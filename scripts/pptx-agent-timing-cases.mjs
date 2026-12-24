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
import { unzipSync,zipSync } from 'fflate';

export function registerPptxAgentTimingCases({scenario,cmd,batch,prepare,fromOriginal}) {
  const slideId = '256';

  for(const animation of [true,false]) {
    const purpose=animation?'animation':'format';
    const destination={slideId:'257',shapeId:'4'};
    const command=async(_,call)=>{
      const {content}=await call('preview',{view:'shape-clipboard',slideId:'256',shapeIds:['4'],native:true,purpose});
      assert.ok(content.token);
      if(animation)assert.equal(content.hasTiming,true);
      return cmd(animation?'paintShapeAnimation':'paintShapeFormat',{...destination,clipboardToken:content.token});
    };
    scenario(animation?'PC-003':'PC-114','20',command,async ctx=>{
      const [origin,dest]=fromOriginal('20',deck=>deck.slides)(ctx.original);
      const shape=slide=>slide.elements.find(draw=>draw.id==='4');
      const a=shape(origin),b=shape(dest);
      const target=(await ctx.read({scope:'shape',...destination,detail:true})).shape;
      const timing=async slideId=>(await ctx.read({scope:'timing',slideId,detail:true})).animations.items;
      const same=(original,copy)=>assert.deepEqual(JSON.parse(JSON.stringify(original)),copy);
      assert.equal(target.name,b.name);
      assert.equal(target.text,b.text);
      assert.equal(target.clickAction.target,origin.partPath);
      same(b.bounds,target.bounds);
      const paint=ctx.changed&&!animation?a:b;
      assert.equal(target.fill.color,paint.fill.color);
      assert.equal(target.line.color,paint.line.color);
      const list=await timing('257');
      same(origin.animations,await timing('256'));
      same(dest.animations.filter(effect=>effect.targetShapeId!=='4'),list.filter(effect=>effect.targetShapeId!=='4'));
      const effect=list.find(e=>e.targetShapeId==='4');
      const source=(ctx.changed&&animation?origin:dest).animations.find(e=>e.targetShapeId==='4');
      for(const key of ['preset','presetClass','delayMs','durationMs','trigger'])assert.equal(effect[key],source[key]);
      if(ctx.phase==='reopen')await ctx.reject(ctx.command,/失效/u);
      return [target.fill.color,target.line.color,target.text,target.clickAction.target,list];
    },prepare('20',cmd('setShapeAction',{...destination,action:{kind:'slide',targetSlideId:'256'}})));
  }

  const add = (shapeId,preset,trigger,extra) => cmd('addAnimation',{
    slideId,shapeId,preset,trigger,delayMs:200,durationMs:700,repeatTimes:2,...extra,
  });
  const initial = prepare('58',batch(
    add('5','fade','onClick'),add('4','appear','withPrevious'),
    add('6','fade-out','afterPrevious'),add('7','blinds','onClick')));
  const at = (index,kind,options) => fromOriginal('58',deck =>
    cmd(kind,{slideId,animationId:deck.slides[0].animations[index].id,...options}));
  for (const [key,edit,order] of [
    ['PC-001',add('2','fade','onClick',{position:3}),['5','4','6','2','7']],
    ['PC-002',at(3,'moveAnimation',{position:0}),['7','5','4','6']],
    ['PC-005',at(1,'updateAnimation',{delayMs:350,durationMs:800}),['5','4','6','7']],
  ]) scenario(key,'58',edit,async ctx => {
    const native = ctx.d.ast().presentation.slides[0];
    const previous = fromOriginal('58',deck => deck.slides[0].animations)(ctx.original);
    const data = await ctx.read({scope:'timing',slideId,detail:true});
    const effects = data.animations.items;
    const sequence = data.schedule.items;
    const ids = new Set(native.timingNodeIds);
    assert.equal(ids.size,native.timingNodeIds.length);
    assert.deepEqual(effects.map(a => a.targetShapeId),ctx.changed ? order : ['5','4','6','7']);
    assert.deepEqual(sequence.map(row => row.animationId),effects.map(a => a.id));
    for (const effect of effects) {
      const prior = previous.find(a => a.targetShapeId === effect.targetShapeId);
      assert.ok(ids.has(effect.id));
      assert.ok(ids.has(effect.behaviorTimeNodeId));
      if (prior) {
        for (const field of ['id','preset','behaviorTimeNodeId','trigger','repeatTimes']) {
          assert.equal(effect[field],prior[field],field);
        }
      } else {
        assert.equal(effect.targetShapeId,'2');
        assert.equal(effect.trigger,'onClick');
        assert.equal(effect.preset,'fade');
      }
      const modified = ctx.changed && key === 'PC-005' && effect.targetShapeId === '4';
      assert.equal(effect.delayMs,modified ? 350 : 200);
      assert.equal(effect.durationMs,modified ? 800 : 700);
      assert.equal(effect.repeatTimes,2);
    }
    const scheduled = id => sequence.find(row => row.shapeId === id);
    const first = scheduled('5'), parallel = scheduled('4'), tail = scheduled('6');
    assert.equal(first.branch,ctx.changed && key === 'PC-002' ? 'click:2' : 'click:1');
    assert.equal(first.branch,parallel.branch);
    assert.equal(first.branch,tail.branch);
    assert.equal(parallel.start,first.start + parallel.delay);
    assert.equal(tail.start,parallel.end + tail.delay);
    assert.notEqual(first.branch,scheduled('7').branch);
    if (ctx.changed && key === 'PC-001') assert.equal(scheduled('2').branch,'click:2');
    await ctx.reject(cmd('moveAnimation',{slideId,animationId:first.animationId,position:99}),/out of range/u);
    return effects.map(e => [e.id,e.behaviorTimeNodeId,e.targetShapeId,e.trigger,e.delayMs,e.durationMs,e.repeatTimes]);
  },initial);

  const jump = cmd('setShapeAction',{slideId,shapeId:'2',action:{kind:'slide',targetSlideId:'257'}});
  const group = cmd('groupShapes',{slideId,shapeIds:['4','5'],name:'Interactive pair'});
  scenario('PL-03','19',cmd('duplicateSlide',{slideId,position:1,name:'Interactive copy'}),async ctx => {
    const pages = ctx.d.ast().presentation.slides;
    const target = pages.find(slide => slide.id === '257');
    const inspect = async page => {
      const read = async shapeId => (await ctx.read({scope:'shape',slideId:page.id,shapeId})).shape;
      const pair = page.elements.find(item => item.name === 'Interactive pair');
      assert.deepEqual(pair.children.map(shape => shape.id),['4','5']);
      for (const id of ['4','5']) assert.equal((await read(id)).parentShapeId,pair.id);
      const line = await read('8');
      assert.equal(line.startConnection.shapeId,'4');
      assert.equal(line.endConnection.shapeId,'5');
      const cues = (await ctx.read({scope:'timing',slideId:page.id})).animations.items;
      assert.deepEqual(cues.map(item => item.targetShapeId),['6','5']);
      const cue = cues[1];
      assert.equal(cue.triggerShapeId,'4');
      assert.equal(cue.targetShapeId,'5');
      assert.equal((await read('2')).clickAction.target,target.partPath);
      return [(await read('4')).nodeId,(await read('5')).nodeId,line.nodeId];
    };
    const first = await inspect(pages[0]);
    if (!ctx.changed) return [first];
    const copied = await inspect(pages[1]);
    assert.equal(pages[1].name,'Interactive copy');
    assert.equal(new Set([...first,...copied]).size,6);
    if (ctx.saved) {
      const check = await ctx.d.validateSchema({part:pages[1].partPath});
      assert.equal(check.invalidParts,0,JSON.stringify(check.issues));
    }
    return [first,copied,target.id];
  },prepare('19',batch(...['4','5'].map(shapeId => cmd('setShapeLocks',{slideId,shapeId,locks:{noGrp:false}})),group,jump)));

  const slidePart = 'ppt/slides/slide1.xml';
  const effect = {type:'wipe',direction:'d',speed:'med',advanceOnClick:false};
  const changeTiming = cmd('setSlideTransition',{slideId,transition:{...effect,advanceAfterMs:2200}});
  const native = '<p:transition spd="med" advClick="0" advTm="1000"><p:wipe dir="d"/></p:transition>';
  const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const alternatives = {
    direct:native,
    choice:'<mc:AlternateContent xmlns:mc="'+mc+'"><mc:Choice Requires="p">'+native+'</mc:Choice>'
      + '<mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>',
    process:'<ux:box xmlns:mc="'+mc+'" xmlns:ux="urn:mokrew:timing-test" mc:Ignorable="ux" mc:ProcessContent="ux:box">'
      + native + '</ux:box>',
  };
  for (const [variant,markup] of Object.entries(alternatives)) {
    scenario('PL-17-'+variant,'55',changeTiming,async ctx => {
      const {transition,nodes} = await ctx.read({scope:'timing',slideId,detail:true,limit:100});
      const delay = ctx.changed ? 2200 : 1000;
      assert.deepEqual(transition,{...effect,advanceAfterMs:delay});
      const find = name => nodes.items.filter(node => node.name.localName === name);
      assert.equal(find('transition').length,1);
      assert.equal(find('wipe').length,1);
      assert.equal(find('fade').length,0);
      assert.equal(find('transition')[0].attributes.find(attr => attr.name.localName === 'advTm').value,String(delay));
      assert.deepEqual(ctx.d.ast().presentation.slides[0].timingNodeIds,['1','2','3']);
      if (ctx.saved) {
        const check = await ctx.d.validateSchema({part:slidePart});
        assert.equal(check.invalidParts,0,JSON.stringify(check.issues));
      }
      return transition;
    },bytes => {
      const parts = unzipSync(bytes);
      parts[slidePart] = Buffer.from(Buffer.from(parts[slidePart]).toString().replace(/<p:transition .*?<\/p:transition>/u,markup));
      return Buffer.from(zipSync(parts));
    });
  }

  const triple = prepare('58',batch(add('5','fade','onClick'),add('4','appear','withPrevious'),add('6','fade-out','afterPrevious')));
  scenario('PL-22','58',at(1,'removeAnimation'),async ctx => {
    const {animations,schedule} = await ctx.read({scope:'timing',slideId,detail:true});
    const deck = ctx.d.ast().presentation;
    const [first,middle,last] = fromOriginal('58',deck => deck.slides[0].animations)(ctx.original);
    const effects = ctx.changed ? [first,last] : [first,middle,last];
    assert.deepEqual(animations.items.map(item => item.id),effects.map(item => item.id));
    assert.deepEqual(schedule.items.map(item => item.branch),effects.map(() => 'click:1'));
    assert.equal(schedule.items.at(-1).start,schedule.items.at(-2).end+last.delayMs);
    assert.equal(deck.slides[0].timingNodeIds.includes(middle.id),!ctx.changed);
    assert.equal(deck.slides[0].timingNodeIds.includes(middle.behaviorTimeNodeId),!ctx.changed);
    if (ctx.saved) {
      const report = await ctx.d.validateSchema({part:slidePart});
      assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
      const source = Buffer.from(unzipSync(ctx.saved)[slidePart]).toString();
      for (const id of [middle.id,middle.behaviorTimeNodeId]) assert.ok(!source.includes('<p:tn val="'+id+'"'));
    }
    return schedule.items.map(row => [row.animationId,row.branch,row.start,row.end]);
  },triple);

  const source = 'ppt/slides/slide5.xml';
  const value = row => row.attributes.find(item => item.name.localName === 'val')?.value;
  scenario('PC-004','48',cmd('removeAnimation',{slideId:'305',animationId:'17'}),async ctx => {
    const selector = {scope:'timing',slideId:'305',detail:true,limit:100};
    const live = await ctx.read(selector);
    const rows = [...live.nodes.items];
    let cursor = live.nodes.nextOffset;
    while (cursor !== undefined) {
      const page = (await ctx.read({...selector,offset:cursor,snapshot:ctx.snapshot})).nodes;
      rows.push(...page.items);
      cursor = page.nextOffset;
    }
    const effects = live.animations.items;
    assert.deepEqual(effects.map(a => a.id),ctx.changed ? ['19','21'] : ['17','19','21']);
    const declared = ctx.d.ast().presentation.slides[4].timingNodeIds;
    assert.equal(declared.includes('17'),!ctx.changed);
    assert.equal(declared.includes('18'),!ctx.changed);
    const refs = rows.filter(row => row.name.localName === 'tn').map(value);
    const codes = refs.map(value => String(Number(value)));
    assert.equal(codes.includes('17'),!ctx.changed);
    assert.equal(codes.includes('18'),!ctx.changed);
    assert.ok(codes.every(id => declared.includes(id)));
    assert.equal(codes.filter(id => id === '14').length,3);
    assert.equal(effects.find(a => a.id === '19').delayMs,450);
    if (ctx.saved) {
      const xml = Buffer.from(unzipSync(ctx.saved)[source]).toString();
      assert.doesNotMatch(xml,/<p:tn val="0*1[78]"/u);
      assert.match(xml,/<p:cond delay="450"\s*\/>/u);
      assert.match(xml,/<p:cond evt="onEnd" delay="390"><p:tn val="14"\s*\/>/u);
      const report = await ctx.d.validateSchema({part:source});
      assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
    }
    return [effects.map(a => [a.id,a.preset,a.targetShapeId,a.delayMs]),refs];
  },bytes => {
    const parts = unzipSync(bytes);
    const before = Buffer.from(parts[source]).toString();
    const after = before.replace(/(<p:cTn id="19"[^>]*>)/u,
      '$1<p:stCondLst><p:cond evt="onEnd" delay="450"><p:tn val="17"/></p:cond></p:stCondLst>'
      + '<p:endCondLst><p:cond evt="onEnd" delay="80"><p:tn val="018"/></p:cond>'
      + '<p:cond evt="onEnd" delay="390"><p:tn val="14"/></p:cond></p:endCondLst>')
      .replace(/(<p:cTn id="21"[^>]*>)/u,'$1<p:endSync evt="end"><p:tn val="17"/></p:endSync>');
    assert.ok(after.includes('val="018"'));
    parts[source] = Buffer.from(after);
    return Buffer.from(zipSync(parts));
  });
}
