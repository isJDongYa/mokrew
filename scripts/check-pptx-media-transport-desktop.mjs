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
import {strFromU8} from 'fflate';
import {tableDriver} from './check-pptx-table-menu-desktop.mjs';
import {selectAssets} from './check-pptx-extra-insert-desktop.mjs';

const name='pptx-55-audio-video-captions.pptx';
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const ribbon='.document-ribbon:not([hidden]) ';
const shape=id=>page+' [data-slide-shape="'+id+'"]';
const check=name=>ribbon+'input[aria-label="'+name+'"]';
const button=label=>'button[aria-label="'+label+'"]';
const show='.office-slideshow[open] ';
const stage=show+'.office-slideshow-stage';
const close=show+button('关闭');
const picker=show+'select[aria-label="跳转幻灯片"]';
const frame=id=>stage+' [data-presentation-shape="'+id+'"] .office-slide-media-frame';
const form='.form-popover form';
export const pptxTransportFixtures=[name];

async function closePlayer({ ui, call, evaluate, until, mouseClick }) {
  const point = await evaluate('(() => { const r = '+ui(close)+'.getBoundingClientRect(); return {x:r.x+r.width/2,y:r.y+r.height/2} })()');
  // The controls auto-hide during playback. Move the pointer before checking the click target.
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: point.x - 2, y: point.y });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
  await until(() => evaluate(ui(close)+'.contains(document.elementFromPoint('+point.x+','+point.y+'))'),
    'reveal the playback toolbar and hit the close button');
  await mouseClick(close);
}

export async function checkPptxAudioSpanDesktop(context){
  const {evaluate,ui,hit,shot,until,mouseClick,valueOf}=context;
  const snapshot=shapes=>{
    const s=shapes.find(e=>e.id==='91'),p=s.playback;
    return {source:s.resourceId,autoplay:!!p.autoplay,loop:p.loop,rewind:p.rewind,muted:p.muted,volume:p.volume,
      span:p.playAcrossSlides,hidden:!p.showWhenStopped,hiddenObject:!!s.hidden};
  };
  const {tab,tool,wait,commit,finish,status,current,nextFrame}=await tableDriver(context,'audioSpan',name,1,snapshot);
  const end=check('停止页 (页)');
  const choose=async()=>{
    await hit('select the transparent audio target',shape(91));
    await tab('音频工具');await wait(end,'show the audio playback range');
  };
  const present=async()=>{
    await tab('放映');await tool('从头放映');await wait(stage,'play the actual slide show');
  };
  const original=await current(),revision=(await status()).revision;
  await shot('pptx-audioSpan-idle');
  await choose();
  assert.equal(await evaluate(ui(end)+'.disabled'),true);
  const gain=shape(91)+' .office-slide-media-volume';
  await wait(gain,'expose audio volume in edit mode');
  await valueOf(gain,'9');
  assert.equal((await status()).revision,revision);
  assert.deepEqual(await current(),original);
  await commit('P13-across',()=>mouseClick(check('跨幻灯片播放')),async(before,after)=>{
    assert.equal(after.span,4);assert.equal(before.span,1);
    assert.equal(await evaluate(ui(end)+'.valueAsNumber'),4);
    return after;
  });
  await commit('P14-loop',()=>mouseClick(check('循环播放')),async(before,after)=>{
    assert.equal(after.loop,true);assert.equal(after.autoplay,false);
    return after;
  });
  await commit('P16-background',()=>tool('设为背景音乐'),async(before,after)=>{
    assert.ok(before.loop&&!before.hidden&&!before.rewind);
    assert.deepEqual(after,{...before,hidden:true,autoplay:true,rewind:true});
    for(const label of ['跨幻灯片播放','循环播放','未播放时隐藏','播完返回开头']){
      assert.equal(await evaluate(ui(check(label))+'.checked'),true);
    }
    return after;
  });
  await commit('P13-end',()=>valueOf(end,'3'),async(before,after)=>{
    assert.deepEqual(after,{...before,span:3});return after;
  });
  const readings={};
  const travel=async label=>{
    await present();
    const source=frame(91)+' audio';
    await until(()=>evaluate('(()=>{const a='+ui(source)+';return !!a&&!a.paused&&a.currentTime>0&&a.readyState>=3})()'),'hear the unmuted background source');
    assert.equal(await evaluate(ui(frame(91))+'.style.visibility'),'hidden');
    await evaluate('(()=>{const a=window.music='+ui(source)+';window.musicPauses=0;a.addEventListener("pause",()=>musicPauses++);'+
      'const stream=a.captureStream(),c=window.musicContext=new AudioContext(),node=c.createMediaStreamSource(stream);'+
      'const analyser=window.musicAnalyser=c.createAnalyser();node.connect(analyser);window.musicGraph={stream,node};return c.resume()})()');
    const sample=async page=>{
      const data=await until(()=>evaluate('(()=>{const a=music,m=musicAnalyser,b=new Float32Array(m.fftSize);m.getFloatTimeDomainData(b);'+
        'const peak=Math.max(...b.map(Math.abs));return a.isConnected&&!a.paused&&peak>.001&&{peak,volume:a.volume,muted:a.muted,pauses:musicPauses,seconds:a.currentTime}})()'),
        'verify a non-silent decoded signal on page '+page);
      assert.equal(data.volume,.35);assert.equal(data.muted,false);assert.equal(data.pauses,0);
      return data;
    };
    const go=async index=>{
      await valueOf(picker,String(index-1));
      await until(()=>evaluate(ui(stage)+'.dataset.slideId==="'+String(255+index)+'"'),'jump to page '+index);
      await nextFrame();
    };
    const trace=[await sample(1)];
    for(const index of [2,3,2]){
      await go(index);
      assert.equal(await evaluate(ui(stage+' .office-show-continuous-audio audio')+'===music'),true);
      trace.push(await sample(index));
    }
    await shot('pptx-audioSpan-'+label+'-continuous');
    await go(4);
    assert.equal(await evaluate('music.paused&&!music.hasAttribute("src")&&!music.isConnected'),true);
    await evaluate('musicContext.close()');
    await go(1);
    await until(()=>evaluate('(()=>{const a='+ui(source)+';return a&&a!==music&&!a.paused})()'),'restart once on the originating page');
    assert.equal(await evaluate(ui(stage)+'.querySelectorAll("audio.office-slide-media").length'),1);
    await closePlayer(context);await until(()=>evaluate('!'+ui(stage)),'finish the show and release the audio');
    readings[label]=trace;
  };
  await travel('live');
  await finish([],readings,(changed,before,after)=>{
    const xml=strFromU8(after['ppt/slides/slide1.xml']);
    assert.ok(xml.includes('numSld="3"'));
    assert.deepEqual(after[original.source],before[original.source]);
  });
  await travel('cold');
  context.passed('U-P12','U-P13','U-P14','U-P16');
}

async function dragTrim(context,side,from,to){
  const {evaluate,ui,call}=context;
  const box=await evaluate(ui('.slide-trim-timeline input.trim-'+side)+'.getBoundingClientRect().toJSON()');
  const grab=(type,at)=>call('Input.dispatchMouseEvent',{
    type,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1,
    x:box.x+8+at*(box.width-16),y:box.y+box.height/2,
  });
  await grab('mousePressed',from);
  for(let step=1;step<=8;step++)await grab('mouseMoved',from+(to-from)*step/8);
  await grab('mouseReleased',to);
  await context.evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const value=await evaluate(ui('.slide-trim-timeline input.trim-'+side)+'.valueAsNumber');
  assert.ok(value>0,side);
  return value;
}

export async function checkPptxAudioFadeDesktop(context){
  const {ui,evaluate,mouseClick,hit,valueOf,until,shot,waitForForm}=context;
  const describe=shapes=>{
    const s=shapes.find(e=>e.id==='91');return {trim:s.mediaTrim,fade:s.mediaFade,poster:s.posterResourceId};
  };
  const {tab,tool,wait,commit,finish,status,current,cancel,nextFrame}=await tableDriver(context,'audioFade',name,1,describe);
  await hit('select a 150 ms PCM cue',shape(91));await tab('音频工具');
  const initial=await status();
  const submit=async()=>{
    await mouseClick(form+' button[type="submit"]');await waitForForm();
  };
  const fade=async(start,end)=>{
    await tool('淡入淡出');await wait(form+' input','edit the fade envelope');
    await valueOf(form+' input[aria-label="淡入（毫秒）"]',String(start));
    await valueOf(form+' input[aria-label="淡出（毫秒）"]',String(end));
  };
  for(const [start,end] of [[-1,0],[100,51]]){
    await fade(start,end);await mouseClick(form+' button[type=submit]');
    await until(()=>evaluate('(()=>{const s='+ui(form)+'?.textContent+" "+'+ui('#notice')+'?.textContent;return /PPTX fade/.test(s)})()'),
      'reject a negative or overlapping fade');
    await shot('pptx-audioFade-invalid-'+end);
    await cancel();await nextFrame();
    assert.equal((await status()).revision,initial.revision);
  }
  await commit('P11-fade',async()=>{await fade(100,50);await submit()},async(_,after)=>{
    assert.deepEqual(after.fade,{inMs:100,outMs:50});return after;
  });
  const first=form+' input[type=number][aria-label="起点（秒）"]';
  const last=form+' input[type=number][aria-label="终点（秒）"]';
  const duration=form+' output[aria-label="时长（秒）"]';
  const trim=async()=>{await tool('裁剪音频');await wait(first+':not(:disabled)','load the audio duration')};
  await trim();
  assert.equal(Number(await evaluate(ui(first)+'.step')),.001);
  assert.equal(await evaluate(ui(last)+'.valueAsNumber'),.15);
  await valueOf(first,'.149');await valueOf(last,'.05');
  assert.equal(await evaluate(ui(duration)+'.value'),'0.001');
  await cancel();await nextFrame();
  assert.equal((await current()).trim,undefined);
  await commit('P15-drag',async()=>{
    await trim();
    const value=await dragTrim(context,'start',0,.4);
    assert.ok(Math.abs(Math.round(value*1000)-60)<=1,String(value));
    await valueOf(first,'.06');
    assert.equal(await evaluate(ui(duration)+'.value'),'0.09');
    await shot('pptx-audioFade-drag');
    await submit();
  },async(_,after)=>{
    assert.deepEqual(after.trim,{startMs:60,endMs:0});
    assert.deepEqual(after.fade,{inMs:60,outMs:30});
    return after;
  });
  await finish(['U-P11','U-P15'],{durationMs:150},(changed,before,after)=>{
    const xml=strFromU8(after['ppt/slides/slide1.xml']);
    assert.match(xml,/<p14:trim st="60" end="0"\/><p14:fade in="60" out="30"\/>/u);
    assert.ok(!changed.some(k=>k.startsWith('ppt/media/')));
  });
}

const english='pptx-55-harbor-english.vtt';
export const pptxTrackFixtures=[name,english];

export async function checkPptxVideoTracksDesktop(context){
  const {project,evaluate,ui,mouseClick,until,hit,valueOf,shot}=context;
  const {copyFileSync}=await import('node:fs');
  const {join}=await import('node:path');
  const alias='Inspection-en-US.vtt';
  copyFileSync(join(project,english),join(project,alias));
  const describe=shapes=>shapes.find(e=>e.id==='90').mediaCaptions.map(t=>({...t}));
  const {wait,tab,tool,commit,finish,current}=await tableDriver(context,'videoTracks',name,1,describe);
  const choose=async()=>{
    await hit('select video 90',shape(90));await tab('视频工具');
    await wait(ribbon+'select[aria-label="首选字幕"]','choose a preferred caption language');
  };
  await choose();
  const [original]=await current();
  await commit('PL28-add',async()=>{
    await tool('添加字幕');await selectAssets(context,[alias]);
  },async(before,after)=>{
    assert.equal(after.length,2);assert.equal(after[1].language,'en-US');assert.deepEqual(before,[after[0]]);
    return after[1];
  });
  const [,added]=await current();
  await commit('PL28-reorder',()=>valueOf(ribbon+'select[aria-label="首选字幕"]',added.id),async(before,after)=>{
    assert.deepEqual(after,[added,original]);return after;
  });
  const inspect=async expected=>{
    await tab('放映');await tool('从头放映');
    await wait(frame(90)+' .office-slide-play','start with the original video poster');
    await mouseClick(frame(90)+' .office-slide-play');
    const player=ui(frame(90)+' video');
    await until(()=>evaluate(player+'?.readyState>=2'),'decode the captioned movie');
    await evaluate(player+'.pause()');
    const cues=[];
    for(let index=0;index<expected.length;index++){
      await evaluate('Array.from('+player+'.textTracks,(t,i)=>t.mode=i==='+index+'?"showing":"disabled")');
      await until(()=>evaluate(player+'.textTracks['+index+'].cues?.length>0'),'load the selected text track');
      const actual=await evaluate('(()=>{const t='+player+'.textTracks['+index+'];return {language:t.language,lines:Array.from(t.cues,c=>[c.startTime,c.endTime,c.text])}})()');
      assert.equal(actual.language,expected[index].language);
      assert.deepEqual(actual.lines,actual.language==='en-US'?[[0,1.5,'Gate four is clear.'],[1.55,2.4,'Wait for the next tone.']]:[[0,1.5,'四号闸口可以通过。']]);
      cues.push(actual);
      await shot('pptx-videoTracks-'+expected.length+'-'+actual.language);
    }
    await closePlayer(context);await until(()=>evaluate('!'+ui(stage)),'return from showing the movie');return cues;
  };
  await finish([],{},(changed,before,after)=>{
    const rels=strFromU8(after['ppt/slides/_rels/slide1.xml.rels']);
    for(const track of [original,added]){assert.ok(rels.includes(track.relationshipId));assert.ok(after[track.resourceId]?.length)}
  });
  const streams=await inspect([added,original]);
  await choose();
  await commit('PL28-delete',async()=>{
    await tool('删除字幕');await mouseClick('[role=menuitem][aria-label="'+original.label+'"]');
  },async(before,after)=>{assert.deepEqual(after,[added]);return after});
  await finish([],{streams},(changed,before,after)=>{
    const rels=strFromU8(after['ppt/slides/_rels/slide1.xml.rels']);
    assert.ok(!rels.includes(original.relationshipId));
    assert.ok(rels.includes(added.relationshipId));
    assert.ok(after[added.resourceId]?.length);
  });
  await inspect([added]);
  context.passed('PL-28');
}

const linkedMovie='pptx-55-replacement-local.webm';
export const pptxLinkedFixtures=[name,linkedMovie];

export async function checkPptxLinkedVideoDesktop(context){
  const {ui,evaluate,mouseClick,until,shot,project}=context;
  const {join}=await import('node:path'),{pathToFileURL}=await import('node:url');
  const describe=shapes=>shapes.filter(e=>e.type==='video'&&e.externalSource).map(e=>({
    id:e.id,external:e.externalSource,resource:e.resourceId,relationship:e.relationshipId,
  }));
  const {tab,tool,wait,commit,finish,status,current,cancel,nextFrame}=await tableDriver(context,'linkedVideo',name,1,describe);
  const old=await status(),picker='.path-picker[open]';
  await tab('插入');
  for(const label of ['视频','链接到视频','音频']){
    await tool(label);await wait(picker,'open '+label+' picker');await cancel();await nextFrame();
    assert.equal((await status()).revision,old.revision);
  }
  const path=pathToFileURL(join(project,linkedMovie)).href;
  await commit('D13-link',async()=>{
    await tool('链接到视频');await selectAssets(context,[linkedMovie]);
  },async(before,after)=>{
    assert.equal(after.length,1);assert.equal(after[0].external,path);
    assert.equal(after[0].resource,undefined);
    await wait(shape(after[0].id)+'.office-active-object','select the new linked video');
    await until(()=>evaluate(ui(shape(after[0].id)+' video')+'?.videoWidth>0'),'decode the local file selected for linking');
    return after;
  });
  const [video]=await current();
  await finish([],{labels:['视频','链接到视频','音频']},(changed,before,after)=>{
    assert.ok(!changed.some(part=>part.startsWith('ppt/media/')));
    const rels=strFromU8(after['ppt/slides/_rels/slide1.xml.rels']);
    assert.ok(rels.includes('TargetMode="External"')&&rels.includes(path)&&rels.includes(video.relationship));
  });
  const region=shape(video.id)+' .office-slide-media-frame';
  await wait(region+'[data-slide-media-status="missing-source"]','show the unopened link without a network or file request');
  assert.equal(await evaluate('performance.getEntriesByType("resource").some(item=>item.name.includes('+JSON.stringify(linkedMovie)+'))'),false);
  const locate=region+' '+button('选择链接视频');
  await shot('pptx-linkedVideo-cold-not-authorized');
  const reopened=await status();
  await mouseClick(locate);await wait(picker,'request confirmation of the original linked file');
  await cancel();await nextFrame();assert.equal((await status()).revision,reopened.revision);
  await mouseClick(locate);await selectAssets(context,[linkedMovie]);
  assert.equal((await status()).revision,reopened.revision);
  await tab('放映');await tool('从头放映');await wait(frame(video.id)+' .office-slide-play','enable the confirmed link');
  await mouseClick(frame(video.id)+' .office-slide-play');
  await until(()=>evaluate(ui(frame(video.id)+' video')+'?.currentTime>.05'),'decode the authorized file during the show');
  await shot('pptx-linkedVideo-open-authorized');await closePlayer(context);
  context.passed('U-D13','U-D14');
}

export async function checkPptxMediaContextDesktop(context){
  const {ui,evaluate,mouseClick,until,shot,project,savedChecklistSamples,call}=context;
  const {existsSync,readFileSync,mkdirSync,writeFileSync}=await import('node:fs');
  const {join}=await import('node:path'),{unzipSync}=await import('fflate');
  const source=unzipSync(readFileSync(join(project,name)));
  const media=shapes=>shapes.filter(e=>e.type==='video'||e.type==='audio');
  const {tab,wait,current,status,nextFrame}=await tableDriver(context,'mediaContext',name,1,media);
  const initial=await status(),items=await current(),evidence=[];
  const video=items.find(e=>e.id==='90'),audio=items.find(e=>e.id==='91');
  assert.equal(audio.posterResourceId,undefined);assert.ok(video.posterResourceId);
  await until(()=>evaluate(ui(shape(90)+' .office-slide-media-frame img')+'?.naturalWidth>0'),'decode the video poster');
  const opacity=()=>evaluate('getComputedStyle('+ui(shape(91)+' .office-slide-play')+').opacity');
  assert.equal(await opacity(),'0');
  await shot('pptx-mediaContext-transparent');
  const directory=join(savedChecklistSamples??project,'downloads-'+Date.now());
  mkdirSync(directory,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:directory});
  try{
    for(const [id,suffix,label,model] of [[91,'wav','音频',audio],[90,'mp4','视频',video]]){
      const node=ui(shape(id));
      const point=await evaluate('(()=>{const b='+node+'.getBoundingClientRect();return {x:b.x+b.width*.2,y:b.y+b.height*.25}})()');
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point,buttons:0});
      await nextFrame();
      if(id===91)assert.equal(await opacity(),'1');
      for(const [type,buttons] of [['mousePressed',2],['mouseReleased',0]])await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons,clickCount:1});
      const action='[role=menuitem][aria-label="另存为'+label+'"]';
      await wait(action,'offer the media-specific source download');
      await wait(shape(id)+'.office-active-object','select the intended media object');
      await shot('pptx-mediaContext-menu-'+id);
      await mouseClick(action);
      const file=join(directory,model.name+'.'+suffix),bytes=source[model.resourceId];
      await until(()=>existsSync(file)&&readFileSync(file).equals(Buffer.from(bytes)),'save the unchanged original '+suffix+' bytes');
      await tab(label+'工具');
      await wait(shape(id)+' .office-slide-media-controls:not([hidden])','show playback controls for '+label);
      evidence.push({id,file:model.name+'.'+suffix,bytes:bytes.length,poster:model.posterResourceId});
    }
  }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
  await tab('开始');await nextFrame();
  assert.equal(await opacity(),'0');
  assert.deepEqual(await current(),items);
  assert.equal((await status()).revision,initial.revision);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'mediaContext.json'),JSON.stringify(evidence));
  context.passed('U-P01','U-P10','U-P19');
}

// The supplied video in #55 has no audio track. Add a generated 440 Hz cue
// to its isolated test copy so a muted or lost stream cannot pass this check.
async function addSoundTrack(project) {
  const {readFileSync,writeFileSync}=await import('node:fs');
  const {join}=await import('node:path');
  const {execFileSync}=await import('node:child_process');
  const {unzipSync,zipSync}=await import('fflate');
  const path=join(project,name),parts=unzipSync(readFileSync(path));
  const source='ppt/media/inspection-original.mp4';
  const file=join(project,'av-test.mp4');
  execFileSync('ffmpeg',['-v','error','-i','pipe:0','-f','lavfi','-i','sine=frequency=440:sample_rate=48000:duration=3.2',
    '-c:v','copy','-c:a','aac','-t','3.2','-movflags','+faststart','-y',file],{input:parts[source]});
  parts[source]=readFileSync(file);
  writeFileSync(path,zipSync(parts));
}

export async function checkPptxVideoBoundsDesktop(context){
  const {project,ui,evaluate,call,mouseClick,shot,until,hit,valueOf,waitForForm}=context;
  await addSoundTrack(project);
  const describe=shapes=>{
    const s=shapes.find(e=>e.id==='90'),p=s.playback;
    return {trim:s.mediaTrim,poster:s.posterResourceId,volume:p.volume,muted:p.muted,hidden:!p.showWhenStopped,source:s.resourceId};
  };
  const {tab,tool,wait,commit,finish,current,cancel,nextFrame,status}=await tableDriver(context,'videoBounds',name,1,describe);
  await hit('select video 90',shape(90));await tab('视频工具');
  const first=form+' input[type=number][aria-label="起点（秒）"]';
  const last=form+' input[type=number][aria-label="终点（秒）"]';
  const length=form+' output[aria-label="时长（秒）"]';
  const trim=async()=>{await tool('裁剪视频');await wait(last+':not(:disabled)','decode the audiovisual timeline');await nextFrame()};
  const rev=(await status()).revision;
  await trim();
  assert.equal(await evaluate(ui(first)+'.valueAsNumber'),0);
  assert.equal(await evaluate(ui(last)+'.valueAsNumber'),3.2);
  assert.equal(Number(await evaluate(ui(last)+'.step')),.001);
  await valueOf(last,'.7');await valueOf(first,'1');
  assert.equal(await evaluate(ui(length)+'.value'),'0.001');
  await cancel();await nextFrame();assert.equal((await status()).revision,rev);
  await commit('P08-drag',async()=>{
    await trim();
    const left=await dragTrim(context,'start',0,.77/3.2);
    const right=await dragTrim(context,'end',1,2.21/3.2);
    assert.ok(Math.abs(left-.77)<.015&&Math.abs(right-2.21)<.015,JSON.stringify({left,right}));
    await valueOf(first,'.77');await valueOf(last,'2.21');
    assert.equal(await evaluate(ui(length)+'.value'),'1.44');
    await mouseClick(form+' '+button('预览裁剪区间'));
    await until(()=>evaluate(ui('.slide-trim-source video')+'?.currentTime>.77'),'advance from the trim start');
    await shot('pptx-videoBounds-both-handles');
    await mouseClick(form+' button[type=submit]');await waitForForm();
  },async(before,after)=>{
    assert.equal(before.poster,after.poster);assert.ok(after.poster);
    assert.deepEqual(after.trim,{startMs:770,endMs:990});return after;
  });
  await commit('P07-reset',()=>tool('清除剪裁'),async(before,after)=>{
    assert.equal(after.trim,undefined);assert.equal(before.poster,after.poster);
    return after;
  },true);
  await commit('P02-unmute',()=>mouseClick(check('静音')),async(before,after)=>{
    assert.equal(before.muted,true);assert.equal(after.muted,false);assert.equal(after.volume,48);return after;
  });
  await commit('P04-hidden',()=>mouseClick(check('未播放时隐藏')),async(_,after)=>{
    assert.equal(after.hidden,true);return after;
  });
  const readings={};
  const inspect=async label=>{
    await tab('放映');await tool('从头放映');
    const player=frame(90)+' video',play=frame(90)+' .office-slide-play',video=ui(player);
    await wait(play,'keep hidden video keyboard-accessible');
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',buttons:0,x:4,y:5});
    await evaluate(ui(stage)+'.focus()');
    assert.equal(await evaluate('getComputedStyle('+ui(frame(90))+').opacity'),'0');
    await until(()=>evaluate(ui(frame(90)+' img')+'?.naturalWidth>0'),'decode the retained poster');
    const key=async(key,code,k)=>{for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode:k})};
    await evaluate(ui(play)+'.focus()');assert.equal(await evaluate('document.activeElement==='+ui(play)),true);
    await key(' ','Space',32);
    await until(()=>evaluate(video+'?.currentTime>.8&&'+video+'.videoWidth===320'),'play video from the trimmed start').catch(async message=>{
      throw new Error(JSON.stringify(await evaluate('(()=>{const n='+video+',f='+ui(frame(90))+';return [n?.currentTime,n?.videoWidth,n?.error?.message,n?.paused,f?.outerHTML.slice(0,320),document.activeElement?.tagName]})()')),{cause:message});
    });
    await evaluate('(()=>{const a='+video+',s=window.mediaStream=a.captureStream(),c=window.mixer=new AudioContext();'+
      'const node=window.signalNode=c.createMediaStreamSource(s),m=window.levelMeter=c.createAnalyser();node.connect(m);return c.resume()})()');
    const signal=await until(()=>evaluate('(()=>{const m=levelMeter,d=new Float32Array(m.fftSize),v='+video+';m.getFloatTimeDomainData(d);'+
      'const peak=Math.max(...d.map(Math.abs));return peak>.001&&{peak,tracks:mediaStream.getTracks().map(t=>t.kind).sort(),time:v.currentTime,volume:v.volume}})()'),
      'decode both channels within the cut');
    assert.deepEqual(signal.tracks,['audio','video']);assert.equal(signal.volume,.48);
    assert.ok(signal.time>=.77&&signal.time<2.21);
    await evaluate(video+'.focus()');await key(' ','Space',32);
    await until(()=>evaluate(video+'.paused'),'pause both channels');
    const held=await evaluate(video+'.currentTime');
    await nextFrame();assert.equal(await evaluate(video+'.currentTime'),held);
    await evaluate(video+'.currentTime=2.03');
    await until(()=>evaluate('!'+video+'.seeking&&Math.abs('+video+'.currentTime-2.03)<.02'),'seek the paused movie near its selected tail');
    await shot('pptx-videoBounds-'+label+'-paused');
    await key(' ','Space',32);
    await until(()=>evaluate(video+'.paused&&Math.abs('+video+'.currentTime-.77)<.02'),'stop at the cut and seek to its first frame');
    await evaluate(ui(stage)+'.focus()');
    assert.equal(await evaluate('getComputedStyle('+ui(frame(90))+').opacity'),'0');
    await evaluate('mixer.close()');
    readings[label]={signal,held,returned:await evaluate(video+'.currentTime')};
    await cancel();await until(()=>evaluate('!'+ui(stage)),'leave the show');
  };
  await inspect('live');
  await finish([],readings,(changed,before,after,final)=>{
    for(const part of [final.poster,final.source])assert.deepEqual(before[part],after[part]);
  });
  await inspect('cold');
  context.passed('PL-27','U-P02','U-P04','U-P07','U-P08');
}
