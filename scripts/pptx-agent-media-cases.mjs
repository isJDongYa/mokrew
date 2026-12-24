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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export function registerPptxAgentMediaCases({scenario,cmd,batch,prepare,fixtures,fromOriginal,readOfficeFileAttachment}) {
  const target = {slideId:'256',shapeId:'90'};
  const on = (kind,fields) => cmd(kind,{...target,...fields});
  const resource = (name,mimeType) => ({name,mimeType,dataBase64:readFileSync(join(fixtures,name)).toString('base64')});
  const clip = resource('pptx-55-replacement-local.webm','video/webm');
  const image = resource('pptx-55-replacement-poster.png','image/png');
  const cue = resource('pptx-53-harbor-cue.wav','audio/wav');
  const captions = resource('pptx-55-harbor-english.vtt','text/vtt');
  const track = {language:'en-US',label:'Harbor English',dataBase64:captions.dataBase64};
  const poster = on('setMediaPoster',{poster:image});
  const localized = on('addMediaCaption',track);
  const trim = {startMs:250,endMs:150};
  const playback = {autoplay:true,loop:true,startDelayMs:220,playAcrossSlides:2};
  const timing = async ctx => ctx.read({scope:'timing',...target,detail:true});
  const media = async (ctx,where=target) => (await ctx.read({scope:'shape',...where})).shape.media;
  const check = (ctx,path,asset) => {
    const actual = ctx.d.readPreviewResource(path);
    const wanted = asset ? Buffer.from(asset.dataBase64,'base64') : Buffer.from(unzipSync(ctx.original)[path]);
    assert.deepEqual(Buffer.from(actual.bytes),wanted);
    if (ctx.saved) assert.deepEqual(Buffer.from(unzipSync(ctx.saved)[path]),wanted);
  };
  const timeTargets = async (ctx,slideId,shapeId) => {
    const selection = {scope:'timing',slideId,detail:true,limit:100};
    const query = await ctx.read(selection);
    const rows = [...query.nodes.items];
    let offset = query.nodes.nextOffset;
    while (offset !== undefined) {
      const page = await ctx.read({...selection,offset,snapshot:ctx.snapshot});
      rows.push(...page.nodes.items);
      offset = page.nodes.nextOffset;
    }
    const expected = ctx.d.ast().presentation.slides.find(slide => slide.id === slideId).timingNodeIds;
    const attr = (node,key) => node.attributes.find(a => a.name.localName === key)?.value;
    const times = rows.filter(row => row.name.localName === 'cTn');
    assert.deepEqual(times.map(row => attr(row,'id')),expected);
    assert.equal(new Set(expected).size,expected.length);
    if (slideId === target.slideId) {
      assert.deepEqual(expected,['1','2','3']);
      assert.equal(attr(times[1],'repeatCount'),ctx.changed ? 'indefinite' : undefined);
      assert.equal(attr(times[2],'repeatCount'),undefined);
      const conditions = rows.filter(row => row.name.localName === 'cond');
      assert.deepEqual(conditions.map(row => attr(row,'delay')),ctx.changed ? ['220'] : []);
    } else {
      assert.ok(rows.some(row => row.name.localName === (shapeId === '92' ? 'video' : 'audio')));
    }
    return rows.filter(row => row.name.localName === 'spTgt'
      && row.attributes.some(attr => attr.name.localName === 'spid' && attr.value === shapeId)).length;
  };

  scenario('PC-078','51',bytes => cmd('addAttachment',{slideId:'256',shapeId:'81',
    fileName:'水压附件.pptx',base64:bytes.toString('base64'),
    previewBase64:Buffer.from(unzipSync(bytes)['ppt/media/ole-archive.png']).toString('base64'),
    bounds:{x:900000,y:4850000,width:7900000,height:1410000}}),async ctx => {
    const select = () => ctx.read({scope:'shape',slideId:'256',shapeId:'81'});
    if (!ctx.changed) {
      await assert.rejects(select);
      await ctx.reject({...ctx.command,fileName:'../invalid.pptx'},/filename/u);
      return null;
    }
    const {embeddedObject} = (await select()).shape;
    assert.notEqual(embeddedObject.relationshipId,embeddedObject.fallback.relationshipId);
    const preview = Buffer.from(ctx.command.previewBase64,'base64');
    const asset = embeddedObject.fallback.resourceId;
    assert.deepEqual(await ctx.render({resource:asset}),preview);
    if (ctx.saved) {
      const parts = unzipSync(ctx.saved);
      const rels = Buffer.from(parts['ppt/slides/_rels/slide1.xml.rels']).toString();
      for (const id of [embeddedObject.relationshipId,embeddedObject.fallback.relationshipId]) assert.ok(rels.includes('Id="'+id+'"'));
      const attachment = readOfficeFileAttachment(Buffer.from(parts[embeddedObject.sourcePartPath]));
      assert.equal(attachment.name,ctx.command.fileName);
      assert.deepEqual(Buffer.from(attachment.bytes),ctx.original);
      assert.deepEqual(Buffer.from(parts[asset]),preview);
    }
    return [embeddedObject.sourcePartPath,asset,embeddedObject.relationshipId,embeddedObject.fallback.relationshipId];
  });

  scenario('PC-096','55',poster,async ctx => {
    const original = await media(ctx);
    const copy = await media(ctx,{slideId:ctx.d.ast().presentation.slides[1].id,shapeId:'90'});
    assert.equal(original.resourceId,copy.resourceId);
    assert.equal(copy.posterResourceId,'ppt/media/inspection-original.png');
    assert.equal(original.posterResourceId !== copy.posterResourceId,ctx.changed);
    assert.deepEqual(original.playback,copy.playback);
    check(ctx,original.resourceId);
    check(ctx,copy.posterResourceId);
    check(ctx,original.posterResourceId,ctx.changed ? image : undefined);
    return [original.resourceId,original.posterResourceId,copy.posterResourceId];
  },prepare('55',cmd('duplicateSlide',{slideId:'256',position:1,name:'Same media'})));

  for (const video of [false,true]) {
    const where = {slideId:'257',shapeId:video ? '92' : '93'};
    const asset = video ? clip : cue;
    const insert = cmd(video ? 'addVideo' : 'addAudio',{...where,...asset,
      bounds:{x:1500000,y:2400000,width:4000000,height:2250000}});
    scenario(video ? 'PC-082' : 'PC-079','55',batch(insert,cmd('setMediaPoster',{...where,poster:image})),async ctx => {
      if (!ctx.changed) {
        await assert.rejects(() => media(ctx,where));
        return false;
      }
      const item = await media(ctx,where);
      assert.equal(item.source,'embedded');
      assert.equal(item.mimeType,asset.mimeType);
      assert.equal(item.poster,'embedded');
      assert.notEqual(item.posterRelationshipId,item.sourceRelationshipId);
      check(ctx,item.resourceId,asset);
      check(ctx,item.posterResourceId,image);
      const hits = await timeTargets(ctx,where.slideId,where.shapeId);
      assert.equal(hits,1);
      return [item.resourceId,item.posterResourceId,item.mimeType,hits];
    });
  }

  scenario('PC-081','55',localized,async ctx => {
    const item = await media(ctx);
    const list = item.captions.items;
    assert.equal(list.length,ctx.changed ? 2 : 1);
    assert.equal(list[0].language,'zh-CN');
    assert.equal(item.resourceId,'ppt/media/inspection-original.mp4');
    check(ctx,list[0].resourceId);
    if (ctx.changed) {
      assert.equal(list[1].label,track.label);
      assert.equal(list[1].language,track.language);
      check(ctx,list[1].resourceId,captions);
      assert.match(Buffer.from(captions.dataBase64,'base64').toString(),/\d{2}:\d{2}\.\d{3} --> /u);
    }
    await ctx.reject({...localized,dataBase64:Buffer.from('Invalid').toString('base64')},/WebVTT/u);
    return list;
  });

  for(const move of [true,false]) {
    const captionsOf=deck=>deck.slides[0].elements.find(e=>e.id==='90').mediaCaptions;
    const change=fromOriginal('55',deck=>{
      const [zh,en]=captionsOf(deck);
      return move ? on('moveMediaCaption',{captionId:en.id,position:0}) : on('deleteMediaCaption',{captionId:zh.id});
    });
    scenario(move?'PC-186':'PC-187','55',change,async ctx=>{
      const original=fromOriginal('55',captionsOf)(ctx.original);
      const [zh,en]=original;
      const item=await media(ctx);
      const current=item.captions.items;
      const expected=!ctx.changed?original:move?[en,zh]:[en];
      assert.deepEqual(current,JSON.parse(JSON.stringify(expected)));
      check(ctx,item.resourceId);
      for(const caption of current) check(ctx,caption.resourceId);
      await ctx.reject(on('moveMediaCaption',{captionId:en.id,position:current.length}),/out of range/u);
      await ctx.reject(on('deleteMediaCaption',{captionId:'not-in-this-show'}),/not found/u);
      return current.map(c=>[c.id,c.language,c.resourceId]);
    },prepare('55',localized));
  }

  const ranges=[['mp4','90',3200,{startMs:580,endMs:2120}],
    ['webm','90',2800,{startMs:2510,endMs:190},on('replaceVideo',clip)],['wav','91',150,{startMs:40,endMs:15}]];
  if (process.env.MOKREW_PPTX_TRIM_SAMPLES) {
    for(const [format,mimeType] of [['mp3','audio/mpeg'],['oga','audio/ogg'],['ogg','audio/ogg'],['m4a','audio/mp4']]) {
      const name='trim.'+format;
      const dataBase64=readFileSync(join(process.env.MOKREW_PPTX_TRIM_SAMPLES,name)).toString('base64');
      ranges.push([format,'91',1400,{startMs:650,endMs:749},on('replaceAudio',{shapeId:'91',name,mimeType,dataBase64})]);
    }
  }
  for(const [format,id,duration,range,replacement] of ranges) {
    const apply=trim=>on('setMediaTrim',{shapeId:id,trim});
    scenario('PC-097-'+format,'55',apply(range),async ctx=>{
      const source=fromOriginal('55',d=>d.slides[0].elements.find(e=>e.id===id))(ctx.original);
      const item=await media(ctx,{...target,shapeId:id});
      assert.deepEqual(item.trim,ctx.changed?range:source.mediaTrim);
      assert.equal(item.resourceId,source.resourceId);
      check(ctx,item.resourceId);
      for(const [startMs,endMs] of [[duration,0],[0,duration+1],[duration-10,10],[duration-30,80],[-1,30],[25,-5]]) {
        await ctx.reject(apply({startMs,endMs}),/trim/u);
      }
      if(format==='wav') {
        const truncated=on('replaceAudio',{shapeId:id,name:'truncated.mp3',mimeType:'audio/mpeg',
          dataBase64:Buffer.from('ID3\x04\0\0\0\0\0\0\xff\xfb','latin1').toString('base64')});
        await ctx.reject(batch(truncated,apply({startMs:1,endMs:1})),/trim.*duration/u);
        assert.equal((await media(ctx,{...target,shapeId:id})).resourceId,source.resourceId);
      }
      return [duration,item.trim,item.resourceId];
    },replacement?prepare('55',replacement):undefined);
  }

  scenario('PC-086','55',on('replaceVideo',clip),async ctx => {
    const item = await media(ctx);
    assert.equal(item.mimeType,ctx.changed ? 'video/webm' : 'video/mp4');
    assert.equal(item.posterResourceId,'ppt/media/inspection-original.png');
    assert.deepEqual(item.captions.items.map(row => row.language),['zh-CN','en-US']);
    assert.deepEqual(item.trim,trim);
    for (const [key,value] of Object.entries(playback)) assert.equal(item.playback[key],value);
    check(ctx,item.resourceId,ctx.changed ? clip : undefined);
    check(ctx,item.posterResourceId);
    for (const caption of item.captions.items) check(ctx,caption.resourceId);
    return [item.resourceId,item.posterResourceId,item.playback,item.captions.items,item.trim];
  },prepare('55',batch(on('setMediaTrim',{trim}),on('setMediaPlayback',{playback}),localized)));

  scenario('PC-095','55',on('setMediaPlayback',{playback}),async ctx => {
    const item = await media(ctx);
    const hits = await timeTargets(ctx,target.slideId,target.shapeId);
    assert.equal(hits,1);
    assert.equal(item.playback.volume,48);
    assert.equal(item.playback.muted,true);
    assert.equal(item.playback.playAcrossSlides,ctx.changed ? 2 : 1);
    assert.equal(item.playback.loop,ctx.changed);
    assert.equal(item.playback.repeatCountIndefinite,ctx.changed ? true : undefined);
    assert.equal(!!item.playback.autoplay,ctx.changed);
    if (ctx.changed) assert.equal(item.playback.startDelayMs,220);
    return [hits,item.playback];
  });

  const first = {name:'Start',timeMs:800}, second = {name:'Second',timeMs:1500};
  const bookmarks = (...rows) => on('setMediaBookmarks',{bookmarks:rows});
  const trigger = on('addAnimation',{shapeId:'2',preset:'fade',trigger:'mediaBookmark',
    mediaShapeId:'90',bookmarkName:'Start'});
  const withTrigger = prepare('55',batch(bookmarks(first),trigger));
  scenario('PC-094','55',bookmarks(first,second),async ctx => {
    const item = await media(ctx);
    const cue = (await timing(ctx)).animations.items[0];
    assert.deepEqual(cue.mediaBookmarkTrigger,{mediaShapeId:'90',bookmarkName:'Start'});
    assert.equal(cue.targetShapeId,'2');
    const wanted = ctx.changed ? [first,second] : [first];
    assert.deepEqual(item.bookmarks.items.map(({name,timeMs}) => ({name,timeMs})),wanted);
    await ctx.reject(bookmarks(second),/still referenced/u);
    await ctx.reject(bookmarks({...first,name:'Changed'}),/still referenced/u);
    return [item.bookmarks.items,cue.id,cue.mediaBookmarkTrigger];
  },withTrigger);

  const audio = {slideId:'256',shapeId:'91'};
  const pcm = Buffer.from(cue.dataBase64,'base64');
  const bytesPerMs = pcm.readUInt32LE(28)/1000;
  const startOfSamples = pcm.indexOf('data') + 8;
  const durationMs = data => data.readUInt32LE(startOfSamples-4)/bytesPerMs;
  assert.equal(durationMs(pcm),150);
  const short = Buffer.from(pcm.subarray(0,startOfSamples + 100*bytesPerMs));
  short.writeUInt32LE(short.byteLength-8,4);
  short.writeUInt32LE(short.byteLength-startOfSamples,startOfSamples-4);
  const shorter = {...cue,dataBase64:short.toString('base64')};
  const audioTrim = {startMs:10,endMs:8};
  const point = {name:'Toll',timeMs:65};
  const linked = {mediaShapeId:audio.shapeId,bookmarkName:point.name};
  const linkedAudio = prepare('55',batch(
    cmd('setMediaTrim',{...audio,trim:audioTrim}),
    cmd('setMediaBookmarks',{...audio,bookmarks:[point]}),
    cmd('addAnimation',{...audio,shapeId:'2',preset:'fade',trigger:'mediaBookmark',...linked})));
  scenario('PC-084','55',cmd('replaceAudio',{...audio,...shorter}),async ctx => {
    const item = await media(ctx,audio);
    const time = await timing(ctx);
    const actual = Buffer.from(ctx.d.readPreviewResource(item.resourceId).bytes);
    const duration = durationMs(actual);
    assert.equal(duration,ctx.changed ? 100 : 150);
    assert.deepEqual(item.trim,audioTrim);
    assert.deepEqual(item.bookmarks.items.map(({name,timeMs}) => ({name,timeMs})),[point]);
    assert.ok(point.timeMs >= item.trim.startMs && point.timeMs < duration-item.trim.endMs);
    assert.equal(item.playback.volume,35);
    assert.equal(time.animations.total,1);
    assert.deepEqual(time.animations.items[0].mediaBookmarkTrigger,linked);
    assert.equal(time.animations.items[0].targetShapeId,'2');
    check(ctx,item.resourceId,ctx.changed ? shorter : cue);
    return [duration,item.trim,item.bookmarks.items,time.animations.items[0].id,linked];
  },linkedAudio);

  scenario('PC-095-bookmark','55',cmd('setMediaPlayback',{...audio,playback}),async ctx => {
    const item = await media(ctx,audio);
    const time = await timing(ctx);
    assert.deepEqual(item.trim,audioTrim);
    assert.equal(item.playback.volume,35);
    assert.equal(item.playback.loop,ctx.changed);
    assert.equal(time.animations.total,1);
    assert.deepEqual(time.animations.items[0].mediaBookmarkTrigger,linked);
    assert.equal(time.animations.items[0].targetShapeId,'2');
    if (ctx.saved) {
      const parts = unzipSync(ctx.saved);
      const xml = Buffer.from(parts['ppt/slides/slide1.xml']).toString();
      const matches = pattern => (xml.match(pattern) ?? []).length;
      assert.equal(matches(/<p:timing\b/gu),2);
      assert.equal(matches(/<p:audio\b/gu),2);
      assert.equal(matches(/repeatCount="indefinite"/gu),2);
      assert.equal(matches(/<p:cond delay="220"/gu),2);
      assert.equal(matches(/:bmkTgt\b/gu),1);
      assert.equal((await ctx.d.validateSchema({part:'ppt/slides/slide1.xml'})).invalidParts,0);
    }
    return [item.playback,time.animations.items[0].id,linked];
  },linkedAudio);

  const note = 'Inspect the cue before handover';
  const comment = 'Check the cue against the clip';
  const annotated = prepare('55',batch(
    cmd('setNotesText',{slideId:'256',paragraphs:[{runs:[{text:note}]}]}),
    cmd('addComment',{slideId:'256',text:comment,authorName:'Mira Quay',authorInitials:'MQ',
      createdAt:'2026-03-18T10:30:00.000Z',x:210,y:140})));
  scenario('PC-141','55',cmd('duplicateSlide',{slideId:'256',position:1,name:'Review copy'}),async ctx => {
    const pages = ctx.d.ast().presentation.slides;
    const [source,copy] = pages;
    const inspect = async page => {
      const slideId = page.id;
      const notes = (await ctx.read({scope:'notes',slideId})).notes;
      const comments = (await ctx.read({scope:'comments',slideId})).comments.items;
      const animation = (await ctx.read({scope:'timing',slideId,detail:true})).animations.items;
      assert.deepEqual(notes.lines.items.map(row => row.text),[note]);
      assert.deepEqual(comments.map(row => row.text),[comment]);
      assert.equal(animation.length,1);
      assert.deepEqual(animation[0].mediaBookmarkTrigger,linked);
      assert.equal(animation[0].targetShapeId,'2');
      const items = [];
      for (const shapeId of ['90','91']) {
        const item = await media(ctx,{slideId,shapeId});
        check(ctx,item.resourceId);
        if (item.posterResourceId) check(ctx,item.posterResourceId);
        for (const caption of item.captions.items) check(ctx,caption.resourceId);
        items.push([item.resourceId,item.posterResourceId,item.captions.items.map(row => row.resourceId),item.playback]);
      }
      return [items,animation[0].id,comments[0].authorId,notes.lines.items[0].text];
    };
    const base = await inspect(source);
    assert.equal(pages.length,ctx.changed ? 5 : 4);
    if (ctx.changed) {
      assert.equal(copy.name,'Review copy');
      assert.notEqual(copy.id,source.id);
      assert.notEqual(copy.comments[0].meta.nodeId,source.comments[0].meta.nodeId);
      assert.deepEqual(await inspect(copy),base);
      if (ctx.saved) {
        const parts = unzipSync(ctx.saved);
        for (const part of [page => page.partPath,page => page.comments[0].partPath,page => page.notes.partPath]) {
          assert.notEqual(part(source),part(copy));
          assert.ok(parts[part(source)] && parts[part(copy)]);
        }
      }
    }
    return [pages.map(page => page.id),base];
  },bytes => annotated(linkedAudio(bytes)));

  const createDonor = prepare('40',batch(
    cmd('setSlideMasterPalette',{masterPartPath:'ppt/slideMasters/slideMaster1.xml',colors:{accent1:'#B12922',accent2:'#266228'}}),
    cmd('addLayoutPlaceholder',{layoutPartPath:'ppt/slideLayouts/slideLayout6.xml',type:'chart',
      bounds:{x:1651000,y:2159000,width:4699000,height:1905000}}),
    cmd('addAudio',{slideId:'256',shapeId:'900',...cue,bounds:{x:250000,y:125000,width:440000,height:440000}}),
    cmd('duplicateSlide',{slideId:'256',position:1,name:'Follow-up'})));
  for (const theme of ['source','destination']) {
    scenario('PC-143-'+theme,'40',bytes => {
      const first = createDonor(bytes);
      const targetSlideId = fromOriginal('40',deck => deck.slides[1].id)(first);
      const donor = prepare('40',cmd('setShapeAction',{slideId:'256',shapeId:'2',action:{kind:'slide',targetSlideId}}))(first);
      return cmd('importSlides',{slideNumbers:[1,2],position:1,theme,dataBase64:donor.toString('base64')});
    },async ctx => {
      const {slides,layouts,masters} = ctx.d.ast().presentation;
      const link = page => [page.id,page.layout.partPath,page.master.partPath,page.theme.partPath];
      const original = fromOriginal('40',deck => deck.slides.map(link))(ctx.original);
      const remaining = slides.filter(page => original.some(([id]) => page.id === id));
      assert.deepEqual(remaining.map(link),original);
      if (!ctx.changed) return original;
      const [base,a,b] = slides;
      assert.equal(slides.length,original.length+2);
      assert.equal(new Set(slides.map(item => item.id)).size,slides.length);
      const distinct = theme === 'source';
      const paths = new Set();
      for (const page of [a,b]) {
        assert.equal(page.theme.name,base.theme.name);
        assert.equal(page.layout.name,base.layout.name);
        assert.equal(page.master.partPath !== base.master.partPath,distinct);
        assert.equal(page.theme.partPath !== base.theme.partPath,distinct);
        const owner = masters.find(item => item.partPath === page.master.partPath);
        assert.ok(owner.layoutPartPaths.includes(page.layout.partPath));
        const layout = layouts.find(item => item.partPath === page.layout.partPath);
        assert.equal(layout.master.partPath,owner.partPath);
        assert.equal(layout.elements.some(item => item.placeholder?.type === 'chart'),distinct);
        assert.equal(page.elements.find(shape => shape.id === '3').fill.color,distinct ? '#266228' : '#B23E35');
        const item = await media(ctx,{slideId:page.id,shapeId:'900'});
        assert.equal(item.mimeType,'audio/wav');
        check(ctx,item.resourceId,cue);
        paths.add(item.resourceId);
      }
      const action = (await ctx.read({scope:'shape',slideId:a.id,shapeId:'2'})).shape.clickAction;
      assert.equal(action.kind,'slide');
      assert.equal(action.target,b.partPath);
      assert.equal(paths.size,1);
      assert.deepEqual(link(a).slice(1),link(b).slice(1));
      if (ctx.saved) {
        const parts = unzipSync(ctx.saved);
        const bytes = Buffer.from(cue.dataBase64,'base64');
        assert.equal(Object.values(parts).filter(value => bytes.equals(value)).length,1);
        for (const name of [a.partPath,b.partPath,...link(a).slice(1)]) {
          assert.ok(parts[name]);
          const report = await ctx.d.validateSchema({part:name});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
        }
      }
      return [link(base),link(a),link(b),action.target,...paths];
    });
  }

  const sound = action => cmd('setSlideTransitionSound',{slideId:target.slideId,action});
  const start = sound({kind:'start',loop:true,...cue});
  for (const stopping of [false,true]) {
    const edit = stopping ? sound({kind:'stop'}) : start;
    scenario(stopping ? 'PC-098-stop' : 'PC-098-start','55',edit,async ctx => {
      const transition = (await timing(ctx)).transition;
      const active = ctx.changed !== stopping;
      assert.equal(transition.type,'fade');
      assert.equal(!!transition.stopSound,stopping && ctx.changed);
      assert.equal(!!transition.sound,active);
      if (active) {
        assert.equal(transition.sound.loop,true);
        check(ctx,transition.sound.resourceId,cue);
      }
      if (ctx.saved) {
        const parts = unzipSync(ctx.saved);
        const xml = Buffer.from(parts['ppt/slides/slide1.xml']).toString();
        assert.equal(xml.includes('<p:endSnd'),stopping);
        assert.equal(xml.includes('<p:stSnd'),!stopping);
        if (active) {
          const rels = Buffer.from(parts['ppt/slides/_rels/slide1.xml.rels']).toString();
          assert.ok(xml.includes('r:embed="' + transition.sound.relationshipId + '"'));
          assert.ok(rels.includes('Id="' + transition.sound.relationshipId + '"'));
        }
      }
      return transition;
    },stopping ? prepare('55',start) : undefined);
  }
}
