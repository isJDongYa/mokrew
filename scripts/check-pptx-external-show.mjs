// Replay time-stamped External screen observations against a desktop showReference
// run. A sample interval is not an exact animation clock. Keep navigation,
// unavailable decoders and early page advances visible even when timing fails.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { comparePlayback } from './pptx-show-comparison.mjs';

const [base,manifest,out] = process.argv.slice(2).map(p=>resolve(p));
const json = file=>JSON.parse(readFileSync(file,'utf8'));
const digest = bytes=>createHash('sha256').update(bytes).digest('hex');
const local=json(join(base,'mokrew.json'));
const source=json(manifest);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
assert.equal(local.version,readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim());
assert.equal(source.application,'External');
assert.deepEqual(source.cases.map(c=>c.key),['55','58','V16']);
const root=dirname(manifest);
const result={application:source.application,version:source.version,observer:source.observer,cases:[]};
assert.notEqual(out,base,'Keep the External capture and local player evidence in separate directories');
mkdirSync(out,{recursive:true});

function pinned(record,dir) {
  assert.equal(record.file,basename(record.file));
  const bytes=readFileSync(join(dir,record.file));
  assert.equal(digest(bytes),record.sha256,'Changed capture or presentation '+record.file);
  return bytes;
}

async function project(frame,dir,name,stage) {
  const image=await loadImage(pinned(frame,dir));
  const [x,y,width,height]=stage;
  assert.ok(x>=0&&y>=0&&width>0&&height>0&&x+width<=image.width&&y+height<=image.height);
  assert.ok(Math.abs(width/height-16/9)<.002);
  const canvas=createCanvas(960,540);
  const ctx=canvas.getContext('2d');
  ctx.drawImage(image,x,y,width,height,0,0,960,540);
  const data=canvas.toBuffer('image/png');
  writeFileSync(join(out,name),data);
  return {frame:name,image:digest(data),raw:frame.sha256,stage,rgba:ctx.getImageData(0,0,960,540).data};
}

// Least-squares blend on the changing pixels of a single entrance target.
// Neither expected opacity nor another player's frames enter the estimate.
function entrance(hidden,visible,actual,box) {
  let dot=0, energy=0;
  let left=960,top=540;
  for(let y=Math.max(0,Math.floor(box.y*540)-10); y<Math.min(540,(box.y+box.height)*540+10);y++) {
    for(let x=Math.max(0,Math.floor(box.x*960)-10);x<Math.min(960,(box.x+box.width)*960+10);x++) {
      for(let k=0;k<3;k++) {
        const i=(y*960+x)*4+k;
        const d=visible[i]-hidden[i];
        if(Math.abs(d)<24)continue;
        if (Math.abs(actual[i]-hidden[i])>=24) {
          left=Math.min(left,x);
          top=Math.min(top,y);
        }
        dot+=(actual[i]-hidden[i])*d;
        energy+=d*d;
      }
    }
  }
  if(energy<100000)throw new Error('No independent entrance contrast in '+JSON.stringify(box));
  const opacity=Math.round(Math.min(1,Math.max(0,dot/energy))*1000)/1000;
  return {opacity,...(opacity>.1 && left<960?{position:[left/960,top/540]}:{})};
}

for(const item of source.cases) {
  const {key,deck,recording,clicks,observations}=item;
  const bytes=pinned(deck,join(root,source.inputs));
  const file=resolve(root,recording.file);
  const raw=JSON.parse(pinned({...recording,file:basename(file)},dirname(file)));
  assert.equal(raw.key,key);
  assert.ok(Number.isFinite(raw.elapsed)&&raw.elapsed>=0&&raw.frames.length>0&&item.review?.trim());
  const navigation=raw.navigation??item.navigation;
  assert.ok(Array.isArray(navigation) && navigation.length>=2 && navigation[0]==='Right' &&
    navigation.slice(1).every(key=>key==='Left'),'Missing reviewed navigation for '+key);
  assert.equal(clicks[0].sample,'prev');
  assert.equal(clicks.at(-2).sample,'next');
  assert.equal(clicks.at(-1).sample,'back');
  const session=open(deck.file,bytes);
  const p=session.ast().presentation;
  const media=p.slides[0].elements.filter(e=>['audio','video'].includes(e.type)).map(e=>({
    kind:e.type,id:e.id,resource:digest(session.readPreviewResource(e.resourceId).bytes),
  }));
  const bounds=id=>{
    const {x,y,width,height}=p.slides[0].elements.find(e=>e.id===id).bounds;
    return {x:x/p.slideSize.width,y:y/p.slideSize.height,width:width/p.slideSize.width,height:height/p.slideSize.height};
  };
  const target=key==='55'?'90':'5';
  const trigger=key==='V16'?'4':undefined;
  const box=bounds(target);
  // On some local displays the window finishes expanding during the
  // first transition. Calibrate each capture to its actual content area.
  const stage=index=>observations[index]?.stage??item.stage??source.stage;
  if(key==='58')assert.equal(raw.action,'Right');
  else {
    const [left,top,w,h]=stage('prev');
    const x=(raw.action[0]-left)/w, y=(raw.action[1]-top)/h;
    const hit=bounds(trigger??target);
    assert.ok(x>=hit.x && x<=hit.x+hit.width && y>=hit.y && y<=hit.y+hit.height,'Missed trigger '+key);
  }
  session.close();
  const captures=new Map();
  let last=0;
  for(const [i,f] of raw.frames.entries()){
    assert.ok(Number.isFinite(f.start)&&Number.isFinite(f.end)&&f.start>=last && f.end>=f.start,'Non-monotone capture times');
    last=f.end;
    captures.set(i,f);
  }
  for(const step of ['prev','final','next','back'])if(raw[step])captures.set(step,raw[step]);
  const frames=new Map();
  for(const [index,f] of captures){
    const image=await project(f,dirname(file),key+'-'+index+'.png',stage(index));
    const interval=typeof index==='number'?[Math.max(0,f.start-raw.elapsed),f.end]:undefined;
    const page=observations[index]?.page;
    assert.ok(page==='end'||page==='transition'||p.slides.some(s=>s.id===page),'Missing reviewed page for '+key+' '+index);
    frames.set(index,{...image,index,interval,page});
  }
  const fade=key!=='55' && item.fadeEnd!==undefined;
  if(fade) {
    assert.equal(frames.get(item.fadeEnd).page,'256');
    for(const f of frames.values())if(f.page==='256'){
      Object.assign(f,entrance(frames.get('prev').rgba,frames.get(item.fadeEnd).rgba,f.rgba,box));
    }
  }
  const samples=[...frames.values()].filter(f=>f.interval);
  const onset=samples.find(f=>f.opacity>.02);
  const completed=samples.find(f=>f.opacity>=.98);
  const review=frames.get('back');
  assert.ok(review);
  const events=clicks.map(row=>{
    const f=frames.get(row.sample);
    assert.ok(f,'Missing actual External frame');
    const {action,ms,click}=row;
    const ordinal=row.sample==='prev'?0:row.sample==='next'?2:row.sample==='back'?1+navigation.length:1;
    assert.equal(click,ordinal,'Inconsistent navigation order in '+key);
    const selected=action!=='next';
    const event={action,ms,click,slideId:f.page,frame:f.frame,image:f.image,sample:f.index,interval:f.interval};
    if(!selected)return event;
    event.target=target;
    if(f.page==='256'){
      const observed=observations[row.sample];
      const coordinates=f.position??observed.position;
      if(coordinates)[event.x,event.y]=coordinates;
      event.opacity=f.opacity??observed.opacity;
    }
    if(click===1 && key!=='55')event.trigger=trigger??null;
    if(click===1 && f.interval && (ms<f.interval[0] || ms>f.interval[1]))event.outsideSample=true;
    return event;
  });
  result.cases.push({key,sha256:deck.sha256,media,events,review:item.review,action:raw.action,navigation,
    navigationSource:raw.navigation?'capture':'observer',inputLatencyMs:raw.elapsed,
    recording:recording.sha256,trigger,box,firstVisibleInterval:onset?.interval,completedInterval:completed?.interval,
    samples:Array.from(frames.values(),({rgba,...rest})=>rest)});
}
writeFileSync(join(out,'external.json'),JSON.stringify(result,null,2)+'\n');
const comparison=await comparePlayback(local,result,'External',base,out);
writeFileSync(join(out,'comparison.json'),JSON.stringify(comparison,null,2)+'\n');
console.log(comparison.status,comparison.differences.length,'differences across',comparison.images.length,'compared frames');
