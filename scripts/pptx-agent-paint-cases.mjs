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
import { unzipSync } from 'fflate';
import { crc32 } from 'node:zlib';

export function registerPptxAgentPaintCases({scenario,cmd,batch,prepare,fromOriginal}) {
  const slideId='256', shapeId='6';
  const target={slideId,shapeId};
  const inspect=async (ctx,id)=> (await ctx.read({scope:'shape',slideId,shapeId:id,detail:true})).shape;
  const slide=ctx=>ctx.d.ast().presentation.slides[0];
  const image=(kind,fields)=>cmd(kind,{...target,...fields});
  const pen=(bytes,n)=>cmd('addInk',{slideId,shapeId:String(n),
    bounds:{x:2400000,y:1200000,width:1900000,height:720000},color:n===101?'#D54D28':'#315B70',
    width:n===101?3:8,...(n===101?{}:{highlighter:true,transparency:40}),
    points:[{x:.1,y:.3,pressure:.27},{x:.35,y:.8,pressure:.89},{x:.9,y:.15,pressure:.4}],
    previewBase64:Buffer.from(unzipSync(bytes)['ppt/media/oldInk.png']).toString('base64'),
  });
  const strokes=bytes=>batch(pen(bytes,101),pen(bytes,102));
  const checkInk=async(ctx,ids)=>{
    const before=unzipSync(ctx.original);
    const order=slide(ctx).elements.filter(e=>e.type==='ink').map(e=>e.id);
    assert.deepEqual(order,ids);
    const legacy=(await inspect(ctx,'70')).ink;
    assert.deepEqual(legacy.traces.items.map(item=>item.pointCount),[4,3,2]);
    assert.deepEqual(legacy.brushes.items.map(b=>b.color),['#256383','#a34732']);
    const result=[];
    for(const id of ids.slice(1)) {
      const {ink}=await inspect(ctx,id);
      const brush=ink.brushes.items[0], trace=ink.traces.items[0];
      assert.equal(brush.color,id==='101'?'#D54D28':'#315B70');
      assert.equal(trace.pointCount,3);
      assert.deepEqual(trace.points.map(p=>p.pressure),id==='101'?[27,89,40]:[undefined,undefined,undefined]);
      if(id==='102') assert.equal(Number(brush.properties.items.find(p=>p.name==='transparency').value),40);
      result.push([id,brush.color,trace.points]);
    }
    if(ctx.saved) {
      const written=unzipSync(ctx.saved);
      for(const part of ['ppt/ink/oldInk.xml','ppt/media/oldInk.png']) assert.deepEqual(written[part],before[part]);
      const xml=Buffer.from(written['ppt/slides/slide1.xml']).toString();
      assert.equal(xml.match(/<p:contentPart\b/gu)?.length,ids.length);
    }
    return [order,...result];
  };
  scenario('PC-101','68',strokes,async ctx=>{
    await ctx.reject({...pen(ctx.original,109),highlighter:true,transparency:105},/percentage/u);
    return checkInk(ctx,ctx.changed?['70','101','102']:['70']);
  });
  scenario('PC-110','68',cmd('eraseInk',{slideId,shapeId:'101'}),async ctx=>{
    const list=await checkInk(ctx,ctx.changed?['70','102']:['70','101','102']);
    if(ctx.saved) {
      const before=unzipSync(ctx.original),after=unzipSync(ctx.saved);
      for(const path of ['ppt/ink/mokrew-ink-256-102.xml','ppt/media/mokrew-ink-256-102.png']) {
        assert.ok(before[path]);assert.deepEqual(after[path],before[path]);
      }
    }
    return list;
  },bytes=>prepare('68',strokes(bytes))(bytes));

  const transparency=image('setImageTransparency',{transparency:37.125});
  const key=image('setImageTransparentColor',{color:'#ff00ff',sourceOpacity:50.196});
  const luminance=batch(image('setImageLuminance',{brightness:20}),image('setImageLuminance',{contrast:30}));
  const picture=async ctx=>{
    const [drawing,other]=await Promise.all([inspect(ctx,'6'),inspect(ctx,'8')]);
    const before=fromOriginal('24',deck=>deck.slides[0].elements.find(item=>item.id==='8'))(ctx.original);
    assert.equal(drawing.resourceId,other.resourceId);
    assert.deepEqual(other.pictureEffects?.items,before.pictureEffects);
    assert.deepEqual(await ctx.render({resource:drawing.resourceId}),Buffer.from(unzipSync(ctx.original)[drawing.resourceId]));
    if(ctx.saved) {
      const after=unzipSync(ctx.saved);
      assert.deepEqual(after[drawing.resourceId],unzipSync(ctx.original)[drawing.resourceId]);
      assert.equal((await ctx.d.validateSchema({part:slide(ctx).partPath})).invalidParts,0);
    }
    return drawing;
  };
  for (const [id,operation,prepareWith] of [
    ['PC-091',luminance,batch(key,transparency)],['PC-092',transparency,batch(key,...luminance.commands)],
    ['PC-093',key,batch(transparency,...luminance.commands)]]) {
    scenario(id,'24',operation,async ctx=>{
      const obj=await picture(ctx);
      const fx=obj.pictureEffects?.items??[];
      const kinds=['clrChange','alphaModFix','lum'];
      const newKind={'PC-091':'lum','PC-092':'alphaModFix','PC-093':'clrChange'}[id];
      const expected=kinds.filter(k=>k!==newKind);
      if(ctx.changed) {if (id==='PC-093') expected.unshift(newKind);else expected.push(newKind)}
      assert.deepEqual(fx.map(v=>v.kind),expected);
      const get=kind=>fx.find(v=>v.kind===kind);
      if(get('lum')) assert.deepEqual(get('lum'),{kind:'lum',brightness:20,contrast:30});
      if(get('alphaModFix')) assert.equal(obj.transparency,37.125);
      if(get('clrChange')) {
        assert.equal(get('clrChange').from.color,'#FF00FF');
        assert.equal(get('clrChange').from.transparency,49.804);
        assert.equal(get('clrChange').to.transparency,100);
        assert.equal(get('clrChange').useAlpha,true);
      }
      await ctx.reject({...transparency,transparency:100.01},/between 0 and 100/u);
      return [obj.resourceId,fx];
    },prepare('24',prepareWith));
  }

  const tile={scaleX:12.125,scaleY:25.5,offsetX:-73152,offsetY:14971,alignment:'br',flip:'xy'};
  const mode=(fillMode,values)=>image('setImageFillMode',{fillMode,tile:values});
  for(const branch of ['tile','offset','stretch']) {
    const position=branch==='offset'?{...tile,offsetY:33300}:tile;
    const command=branch==='offset'?mode('tile',{offsetY:33300}):branch==='stretch'?mode('stretch'):mode('tile',tile);
    scenario('PC-090-'+branch,'24',command,async ctx=>{
      const selected=await picture(ctx);
      const tiled=ctx.changed?branch!=='stretch':branch!=='tile';
      const expected=tiled?(ctx.changed?position:tile):undefined;
      assert.equal(selected.fillMode,tiled?'tile':'stretch');
      assert.deepEqual(selected.tile,expected);
      assert.deepEqual(selected.crop,fromOriginal('24',d=>d.slides[0].elements.find(e=>e.id===shapeId).crop)(ctx.original));
      assert.equal((await inspect(ctx,'8')).fillMode,'stretch');
      await ctx.reject(mode('tile',{scaleX:0}),/positive/u);
      await ctx.reject(mode('tile',{offsetY:2147483648}),/Coordinate32/u);
      await ctx.reject(mode('stretch',{scaleX:25}),/stretch/u);
      if(ctx.saved) {
        const xml=Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
        if(tiled) assert.ok(xml.includes('sx="12125" sy="25500" tx="-73152" ty="'+expected.offsetY+'" algn="br" flip="xy"'));
        else assert.ok(!xml.includes('<a:tile'));
      }
      return [selected.fillMode,selected.tile,selected.crop];
    },branch==='tile'?undefined:prepare('24',mode('tile',tile)));
  }

  const crop={left:99.999,right:0,top:-1.75,bottom:3};
  scenario('PC-089','24',image('setImageCrop',{crop}),async ctx=>{
    const obj=await picture(ctx);
    const original=fromOriginal('24',deck=>deck.slides[0].elements.find(e=>e.id==='6'))(ctx.original);
    assert.deepEqual(obj.bounds,original.bounds);
    assert.deepEqual(obj.crop,ctx.changed?crop:original.crop);
    for(const left of [100,101,-2147483.649]) await ctx.reject(image('setImageCrop',{crop:{...crop,left}}),/crop/u);
    await ctx.reject(image('setImageCrop',{crop:{...crop,right:.001}}),/visible/u);
    return [obj.bounds,obj.crop,obj.resourceId];
  });

  for(const picture of [false,true]) {
    const kind=picture?'setPictureEffect':'setShapeEffect';
    const fixture=picture?'35':'73';
    const set=(effect,settings)=>cmd(kind,{slideId,shapeId:'4',effect,settings});
    const shadow=set('outerShdw',{radius:8,distance:17,direction:75,opacity:81,color:'#172B41'});
    const glow=set('glow',{radius:6,opacity:72,color:'#0F4A7D'});
    const soft=set('softEdge',{radius:4});
    const reflection=set('reflection',{radius:2,distance:8,opacity:79,extent:40});
    const check=async ctx=>{
      const current=await inspect(ctx,'4');
      const source=fromOriginal(fixture,deck=>deck.slides[0].elements.find(e=>e.id==='4'))(ctx.original);
      const effects=current.effects.items;
      const expected=picture?(ctx.changed?['glow','innerShdw','outerShdw','reflection','softEdge']:['innerShdw'])
        :(ctx.changed?['glow','outerShdw','reflection','softEdge']:['outerShdw','reflection','softEdge']);
      assert.deepEqual(effects.map(item=>item.type),expected);
      const unchanged=fx=>fx.filter(row=>row.type!=='glow');
      if(picture) {
        assert.deepEqual(effects.filter(f=>f.type==='innerShdw'),source.effects);
        assert.equal(current.resourceId,source.resourceId);
        assert.deepEqual(await ctx.render({resource:source.resourceId}),Buffer.from(unzipSync(ctx.original)[source.resourceId]));
        assert.equal((await inspect(ctx,'5')).resourceId,source.resourceId);
        assert.deepEqual((await inspect(ctx,'5')).effects.items,[]);
      } else assert.deepEqual(unchanged(effects),source.effects);
      if(ctx.changed) {
        assert.equal(effects[0].color,'#0F4A7D');
        assert.equal(effects[0].radius,6);
        assert.equal(effects[0].transparency,28);
      }
      await ctx.reject(set('glow',{...glow.settings,radius:-1}),/radius/u);
      return [current.bounds,effects];
    };
    scenario(picture?'PC-121':'PC-126',fixture,picture?batch(soft,reflection,shadow,glow):glow,
      check,picture?undefined:prepare(fixture,batch(soft,reflection,shadow)));
  }

  const png=bytes=>Buffer.from(unzipSync(bytes)['ppt/media/image.png']);
  // The same raster, with a valid 6000 px/m pHYs chunk rather than default DPI.
  const tagged=bytes=>{
    const source=png(bytes),phys=Buffer.alloc(21);
    assert.equal(source.indexOf('pHYs'),-1);
    phys.writeUInt32BE(9);phys.write('pHYs',4);
    phys.writeUInt32BE(6000,8);phys.writeUInt32BE(6000,12);phys[16]=1;
    phys.writeUInt32BE(crc32(phys.subarray(4,17)),17);
    return Buffer.concat([source.subarray(0,33),phys,source.subarray(33)]);
  };
  const add=(id,bytes,owner=slideId)=>cmd('addImage',{slideId:owner,shapeId:id,name:'Review '+id,mimeType:'image/png',
    bounds:{x:900000+(+id-101)*2400000,y:1000000,width:1900000,height:810000},dataBase64:tagged(bytes).toString('base64')});
  const cropA={left:4,right:11,top:2,bottom:6}, cropB={left:9,right:0,top:0,bottom:0};
  const addPair=bytes=>batch(add('101',bytes),add('102',bytes),add('103',bytes,'257'),
    image('setImageCrop',{shapeId:'101',crop:cropA}),image('setImageCrop',{shapeId:'102',crop:cropB}));
  const verifyPair=async(ctx,split)=>{
    const get=async(shapeId,slideId='256')=>(await ctx.read({scope:'shape',slideId,shapeId})).shape;
    const [a,b,c]=await Promise.all([get('101'),get('102'),get('103','257')]);
    assert.equal(new Set([a.relationshipId,b.relationshipId]).size,2);
    assert.equal(a.resourceId===b.resourceId,!split);
    assert.equal(b.resourceId,c.resourceId);
    assert.deepEqual(a.crop,cropA);
    assert.deepEqual(b.crop,cropB);
    assert.ok(!c.crop||Object.values(c.crop).every(value=>value===0));
    assert.deepEqual(await ctx.render({resource:a.resourceId}),split?png(ctx.original):tagged(ctx.original));
    assert.deepEqual(await ctx.render({resource:b.resourceId}),tagged(ctx.original));
    if(ctx.saved) {
      const parts=unzipSync(ctx.saved);
      const copies=Object.keys(parts).filter(k=>k.startsWith('ppt/media/') && tagged(ctx.original).equals(Buffer.from(parts[k])));
      assert.deepEqual(copies,[b.resourceId]);
      for(const page of ctx.d.ast().presentation.slides.slice(0,2)) {
        const check=await ctx.d.validateSchema({part:page.partPath});
        assert.equal(check.invalidParts,0,JSON.stringify(check.issues));
      }
    }
    return [a,b,c].map(v=>[v.resourceId,v.relationshipId,v.crop]);
  };
  scenario('PC-080-insert','24',addPair,async ctx=>{
    if(!ctx.changed) {
      assert.equal(slide(ctx).elements.find(e=>e.id==='101'),undefined);
      return [];
    }
    return verifyPair(ctx,false);
  });
  scenario('PC-080-replace','24',bytes=>image('replaceImage',{shapeId:'101',mimeType:'image/png',dataBase64:png(bytes).toString('base64')}),
    async ctx=>verifyPair(ctx,ctx.changed),bytes=>prepare('24',addPair(bytes))(bytes));

  for(const taggedSize of [false,true]) {
    const id=taggedSize?'101':'6';
    const degrees=37;
    const setup=bytes=>prepare('24',batch(...(taggedSize?[add(id,bytes)]:[]),
      image('setShapeLocks',{shapeId:id,locks:{noChangeAspect:false}}),
      image('setImageCrop',{shapeId:id,crop:cropA}),
      image('setShapeTransform',{shapeId:id,transformProperty:'rotation',value:degrees})))(bytes);
    scenario('PC-087-'+(taggedSize?'phys':'default'),'24',image('restoreImageSize',{shapeId:id}),async ctx=>{
      const item=await inspect(ctx,id);
      const source=fromOriginal('24',d=>d.slides[0].elements.find(e=>e.id===id))(ctx.original);
      const dpi=taggedSize?6000*.0254:96;
      const natural={width:Math.round(480*914400/dpi),height:Math.round(240*914400/dpi)};
      assert.deepEqual(item.naturalSize,natural);
      assert.equal(item.rotation,degrees);
      assert.deepEqual(item.crop,cropA);
      for(const [coord,size] of [['x','width'],['y','height']]) {
        const a=source.bounds,b=item.bounds;
        assert.equal(b[size],ctx.changed?natural[size]:a[size]);
        assert.ok(Math.abs(a[coord]+a[size]/2-b[coord]-b[size]/2)<=.5);
      }
      assert.deepEqual(await ctx.render({resource:item.resourceId}),taggedSize?tagged(ctx.original):png(ctx.original));
      return [dpi,item.naturalSize,item.bounds,item.rotation,item.crop];
    },setup);
  }
}
