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
import {createHash} from 'node:crypto';
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
import {arrangementSource as name} from './docx-picture-arrangement-fixture.mjs';

export const fixtures=[name];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const frame='.document-body .office-page [data-word-picture="1"]';
const surface=frame+' .word-picture-surface';
const menu=name=>'[role^=menuitem][aria-label="'+name+'"]';
const ribbon=name=>'.document-ribbon:not([hidden]) button[aria-label="'+name+'"]';
const box='dialog.word-settings[open]';
const bands=['#303030','#787878','#888888','#cccccc','#2050a0','#de6438'];
const color=s=>s?.pictureStyle??{};

async function setup(c) {
  const t=probe(c,name),events=[];
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const d=pictures({...c,evaluate});
  const file=join(c.project,name),digest=()=>hash(readFileSync(file)),source=digest();
  assert.ok(source.startsWith('07aca519153f'));
  // Controlled samples either side of 50% luminance. The last band is transparent.
  const pattern=await c.evaluate(`(()=>{
    const canvas=document.createElement('canvas');canvas.width=700;canvas.height=280;
    const g=canvas.getContext('2d');
    ${JSON.stringify(bands)}.forEach((color,i)=>{g.fillStyle=color;g.fillRect(i*100,0,100,280)});
    return canvas.toDataURL().split(',')[1];
  })()`);
  const png=Buffer.from(pattern,'base64'),media='word/media/image1.png';
  t.prepare((xml,parts)=>{assert.ok(parts[media]);parts[media]=png;return xml});
  const input=digest(),original=unzipSync(readFileSync(file));
  await t.open();await c.resize(2020,1150);
  const read=async()=>(await t.read({scope:'drawings',id:'1'})).item;
  const view=async()=>{
    await d.observe(surface);
    await d.node(frame,'n.scrollIntoView({block:"center",inline:"center"})');
    await d.idle();
    await c.until(()=>d.node(surface+' img','n&&n.complete&&n.naturalWidth===700'),'loaded color bands');
    return d.node(surface,`(()=>{
      const r=n.getBoundingClientRect(),s=getComputedStyle(n),image=getComputedStyle(n.querySelector('img'));
      return {left:r.x,top:r.y,width:r.width,height:r.height,filter:s.filter,reflect:s.webkitBoxReflect,
        mask:s.maskImage,border:s.border,transform:s.transform,color:image.filter,crop:[image.left,image.top]};
    })()`);
  };
  const pixels=async(points)=>{
    const rect=await view();
    const {data}=await c.call('Page.captureScreenshot',{format:'png',fromSurface:true});
    return c.evaluate(`(async()=>{
      const i=new Image();i.src='data:image/png;base64,${data}';await i.decode();
      const canvas=document.createElement('canvas');canvas.width=i.width;canvas.height=i.height;
      const g=canvas.getContext('2d');g.drawImage(i,0,0);
      const {left,top,width,height}=${JSON.stringify(rect)};
      return ${JSON.stringify(points)}.map(([u,v])=>[...g.getImageData(Math.round((left+u*width)*i.width/innerWidth),
        Math.round((top+v*height)*i.height/innerHeight),1,1).data].slice(0,3));
    })()`);
  };
  const record=async(label,extra={})=>{
    const {revision,cursor,dirty}=await d.status(),drawing=await read();
    events.push({label,revision,cursor,dirty,digest:digest(),drawing,paper:await view(),...extra});
    t.report('effects',{source,input,media:hash(png),events});
    return drawing;
  };
  const edit=async()=>{
    const control='button.document-mode[aria-label="编辑"]';
    if(await d.node(control,'!!n'))await d.click(control);
    await d.observe('.document-body[data-word-paper-editor]');
    await d.selected();
  };
  const change=async(tag,action,check,save=true)=>{
    await d.selected();
    const before=await read(),start=await d.status(),prior=digest();
    await action();
    await c.until(async()=>(await d.status()).cursor===start.cursor+1,tag+' one command');
    const current=await record(tag+'-changed');
    assert.notDeepEqual(current,before);
    await c.shot(tag+'-edited');
    await check(current,await view());
    for(const [operation,expected,k] of [['撤销',before,0],['重做',current,1]]){
      await d.history(operation);
      await c.until(async()=>(await d.status()).cursor===start.cursor+k,tag+operation);
      assert.deepEqual(await record(tag+'-'+operation),expected);
      assert.equal(digest(),prior);
    }
    if(save){
      await t.reopen();
      copyFileSync(file,join(c.savedChecklistSamples,tag+'.docx'));
      const saved=unzipSync(readFileSync(file));
      for(const k of Object.keys(original).filter(k=>k.startsWith('word/media/')||k.endsWith('.rels')))assert.equal(hash(saved[k]),hash(original[k]));
      assert.deepEqual(await record(tag+'-reopened'),current);
      await c.shot(tag+'-reopened');await edit();
    }
    return current;
  };
  const choose=async(tag,label,...entries)=>{
    // A file-tree reopen can repaint the ribbon while the first popover
    // is open. Re-open only the navigation levels, never an edit action.
    const cursor=(await d.status()).cursor;
    for(let attempt=0;attempt<4;attempt++){
      assert.equal((await d.status()).cursor,cursor);
      await d.selected();
      await d.tool(label);
      for(const [i,entry] of entries.entries()){
        const target=menu(entry);
        await d.idle();
        if(!await d.node(target,'!!n'))break;
        const last=i===entries.length-1;
        if(last)await c.shot(tag+'-choices-'+attempt);
        if(!await d.node(target,'!!n'))break;
        await c.mouseClick(target);
        if(last)return;
      }
      await d.press('Escape','Escape',27);await d.idle();
    }
    assert.fail('Missing menu '+entries.join(' / '));
  };
  const escape=async()=>{await d.press('Escape','Escape',27);await d.idle()};
  const start=await record('input');
  await edit();
  return {d,t,view,pixels,record,change,choose,escape,start,read,edit};
}

export async function pictureTone(c) {
  const {d,pixels,record,change,choose,escape}=await setup(c);
  const sample=async label=>{
    const rgb=await pixels(Array.from({length:7},(_,i)=>[(i+.5)/7,.43]));
    await record(label,{rgb});return rgb;
  };
  const before=await sample('input-pixels');
  assert.deepEqual(before[6],[255,255,255]);
  const mode=async (tag,label,check)=>{
    await change(tag,()=>choose(tag,'图片颜色',label),picture=>check(color(picture)));
    await d.tool('图片颜色');await d.observe(menu(label)+'[aria-checked=true]');
    await c.shot(tag+'-checked');await escape();
    return sample(tag+'-pixels');
  };
  const gray=await mode('122','灰度',v=>assert.equal(v.grayscale,true));
  assert.equal(new Set(gray[4]).size,1);
  const bw=await mode('123','黑白',v=>assert.equal(v.threshold,50));
  assert.deepEqual(bw.slice(0,4).map(px=>px[0]),[0,0,255,255]);
  assert.ok(bw.every(px=>new Set(px).size===1));
  assert.notDeepEqual(gray,bw);
  const pale=await mode('124','冲蚀',v=>assert.deepEqual([v.brightness,v.contrast],[70,-70]));
  for(let i=0;i<6;i++)assert.ok(pale[i].every((x,j)=>x>before[i][j]));
  assert.deepEqual(pale[6],before[6]);
  assert.deepEqual(await mode('124-auto','自动',v=>assert.deepEqual(v,{})),before);
  c.passed('UI-O123','UI-O124');
}

export const pictureContrast=c=>adjust(c,'contrast','对比度',111);
export const pictureLight=c=>adjust(c,'brightness','亮度',113);
async function adjust(c,key,label,index) {
  const {d,t,record,pixels,change,read}=await setup(c);
  const title=step=>(step>0?'增加':'降低')+label;
  const sample=async tag=>{
    const rgb=await pixels([[.07,.47],[.5,.47]]);await record(tag,{rgb});return rgb.map(px=>px[0]);
  };
  const before=await sample('input-pixels');
  for(const sign of [1,-1]){
    const selector=ribbon(title(sign));
    const hint=await d.node(selector,'n&&[n.ariaLabel,n.dataset.hint,n.title]');
    assert.equal(hint[0],title(sign));assert.ok(hint.slice(1).includes(title(sign)));
    const point=await c.mousePoint(selector);
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await record('hover-'+sign,{hint});await c.shot('hover-'+sign);
  }
  const adjust=async (tag,step,value,save=false,protect)=>{
    const result=await change(tag,()=>d.tool(title(step)),p=>{
      assert.equal(color(p)[key]??0,value);
      if(protect){
        for(const field of ['crop','rotation','width','height'])assert.deepEqual(p[field],protect[field]);
        assert.equal(color(p).brightness,color(protect).brightness);
      }
    },save);
    return result;
  };
  await adjust(String(index),1,10,true);
  const first=await sample('plus10');
  assert.ok(first[1]>before[1] && (key==='contrast'?first[0]<before[0]:first[0]>before[0]));
  await adjust(String(index+1),-1,0,true);
  assert.deepEqual(await sample('reverse'),before);
  await adjust('minus10',-1,-10,true);
  const lower=await sample('minus10-pixels');
  assert.ok(lower[1]<before[1] && (key==='contrast'?lower[0]>before[0]:lower[0]<before[0]));
  for(let n=0;n<=100;n+=10)await adjust('up'+n,1,n,n===100);
  await d.observe(ribbon(title(1))+':disabled');await c.shot('upper-limit');
  if(key==='contrast'){
    await t.edit({kind:'word.setImageProperties',drawingId:'1',rotation:14,crop:{left:8,right:12,top:5,bottom:5},
      pictureStyle:{brightness:20,contrast:100}});
    await c.until(()=>d.node(surface,"n?.style.transform.includes('rotate(14deg)')&&parseFloat(n.querySelector('img').style.left)<0"),
      'paper repainted after the agent crop and rotation');
    await d.idle();
    const protectedPhoto=await read();assert.equal(protectedPhoto.rotation,14);assert.equal(protectedPhoto.crop.left,8);
    await adjust('112-protected',-1,90,true,protectedPhoto);
  }
  c.passed('UI-O'+index,'UI-O'+(index+1));
}

export async function pictureOutline(c) {
  const {d,t,change,choose,read,record,view,escape}=await setup(c);
  await t.edit({kind:'word.setImageProperties',drawingId:'1',rotation:15,crop:{left:10,right:4,top:8,bottom:6}});
  const transformed=await read();
  const geometry=photo=>['width','height','crop','rotation','resourceId'].forEach(key=>assert.deepEqual(photo[key],transformed[key]));
  const test=async(tag,steps,check)=>change(tag,()=>choose(tag,...steps),async(photo,paper)=>{
    geometry(photo);
    assert.notEqual(paper.transform,'matrix(1, 0, 0, 1, 0, 0)');
    assert.ok(paper.crop.every(value=>parseFloat(value)<0));
    await check(color(photo),paper);
  });
  await test('115-blue',['图片边框','线条颜色','蓝色'],(s,p)=>{
    assert.equal(s.borderColor,'3277BF');assert.match(p.border,/50, 119, 191/);
  });
  await test('115-width',['图片边框','粗细','3 磅'],(s,p)=>{
    assert.equal(s.borderWidth,3);assert.match(p.border,/4px solid/);
  });
  await test('115-remove',['图片边框','无边框'],(s,p)=>{
    assert.ok(!s.borderWidth);assert.match(p.border,/none/);
  });
  await test('116-red',['图片边框','线条颜色','红色'],s=>assert.equal(s.borderColor,'B3261E'));
  await test('116-mono',['图片颜色','黑白'],s=>assert.equal(s.threshold,50));
  await test('125-left',['图片效果','阴影','左下'],(s,p)=>{
    assert.equal(s.shadowAngle,135);assert.equal(s.rotateShadow,true);const [x,y]=p.filter.match(/-?[0-9.]+px/g).map(value=>parseFloat(value));
    assert.ok(Math.abs(x+4)<.001 && Math.abs(y-4)<.001);
  });
  await test('125-remove',['图片效果','阴影','无阴影'],(s,p)=>{
    assert.ok(!s.effect);assert.equal(s.threshold,50);assert.equal(p.filter,'none');
  });
  await test('125-right',['图片效果','阴影','右下'],(s,p)=>{
    assert.equal(s.shadowAngle,45);assert.match(p.filter,/drop-shadow/);
  });
  const photo=await read(),status=await d.status(),before=await view();
  await d.tool('图片样式设置');await d.observe(box);
  assert.equal(await d.node(box+' [name=borderColor]','n.value'),'#b3261e');
  await d.fill('borderWidth',5);
  assert.match((await view()).border,/6px solid/);
  await c.shot('117-preview');await escape();
  await c.until(()=>d.node(box,'!n'),'dismiss style dialog');
  assert.deepEqual(await read(),photo);assert.deepEqual(await view(),before);
  assert.equal((await d.status()).revision,status.revision);await record('117-cancel');
  await change('116-reset',()=>d.tool('重设图片样式'),(p,render)=>{
    assert.ok(!p.pictureStyle);geometry(p);
    assert.equal(render.filter,'none');assert.equal(render.color,'none');assert.match(render.border,/none/);
  });
  c.passed('UI-O115','UI-O116','UI-O117','UI-O125');
}

export async function pictureDepth(c) {
  const {d,change,choose,view,record}=await setup(c);
  const geometry=()=>d.node(frame,`(()=>{
    const r=n.getBoundingClientRect(),handles=n.querySelector('.word-picture-handles').getBoundingClientRect();
    return {width:r.width,height:r.height,hWidth:handles.width,hHeight:handles.height,transform:getComputedStyle(n).transform,
      atCenter:!!document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)?.closest('[data-selected]')};
  })()`);
  const before=await geometry();
  const apply=async(tag,label,preset,longitude)=>{
    await change(tag,()=>choose(tag,'图片效果','三维旋转',label),p=>{
      assert.equal(color(p).camera?.preset,preset);assert.equal(color(p).camera?.longitude,longitude);
    });
    const rect=await geometry(),paper=await view();
    await record(tag+'-frame',{rect});
    assert.ok(rect.atCenter);assert.ok(Math.abs(rect.width-paper.width)<1);
    assert.ok(Math.abs(rect.width-rect.hWidth)<4 && Math.abs(rect.height-rect.hHeight)<4);
    return rect;
  };
  const parallel=await apply('129-parallel','平行 30°','orthographicFront',30);
  const perspective=await apply('129-perspective','透视 -30°','perspectiveFront',-30);
  const turned=await apply('129-turn','透视 45°','perspectiveFront',45);
  assert.ok(parallel.width<before.width && perspective.height>parallel.height && turned.width<perspective.width);
  assert.deepEqual(await apply('129-reset','无旋转'),before);
  c.passed('UI-O129');
}

export async function pictureAlpha(c) {
  const {change,choose,pixels,record}=await setup(c);
  const test=async(tag,group,name,check)=>{
    await change(tag,()=>choose(tag,'图片效果',group,name),(photo,render)=>check(color(photo),render));
    const rgb=await pixels([[.07,.011],[.07,.35],[.862,.24],[.876,.24],[.94,.24]]);
    await record(tag+'-pixels',{rgb});return rgb;
  };
  const small=await test('127-blue','发光','蓝色 6 磅',(s,p)=>{
    assert.equal(s.glowRadius,6);assert.equal(s.glowColor,'3277BF');assert.match(p.filter,/drop-shadow/);
  });
  const large=await test('127-orange','发光','橙色 18 磅',(s,p)=>{
    assert.equal(s.glowRadius,18);assert.equal(s.glowColor,'E78224');assert.match(p.filter,/drop-shadow/);
  });
  assert.ok(small[2][2]>small[2][0] && large[2][0]>large[2][2]);
  assert.ok(large[3][1]<small[3][1]);
  assert.deepEqual(large[4],[255,255,255]);
  await test('127-both','阴影','右下',s=>assert.equal(s.effect,'both'));
  await test('127-retain','阴影','无阴影',s=>assert.equal(s.effect,'glow'));
  const crisp=await test('127-off','发光','无发光',s=>assert.ok(!s.effect));
  const soft=await test('128-soft','柔化边缘','5 磅',(s,p)=>{
    assert.equal(s.softEdge,5);assert.match(p.mask,/linear-gradient/);
  });
  const softer=await test('128-softer','柔化边缘','25 磅',s=>assert.equal(s.softEdge,25));
  assert.ok(crisp[0][0]<soft[0][0] && soft[0][0]<softer[0][0]);
  assert.deepEqual(crisp[1],softer[1]);
  const restored=await test('128-off','柔化边缘','无柔化边缘',(s,p)=>{
    assert.ok(!s.softEdge);assert.equal(p.mask,'none');
  });
  assert.deepEqual(restored,crisp);
  c.passed('UI-O127','UI-O128');
}

export async function pictureReflection(c) {
  const {d,t,read,change,choose,pixels,record,escape}=await setup(c);
  const place=y=>t.edit({kind:'word.setImageProperties',drawingId:'1',placement:'floating',horizontalRelativeFrom:'page',
    verticalRelativeFrom:'page',horizontalOffset:75,verticalOffset:y,width:315,height:115,wrap:'none'});
  await place(260);
  const test=async(tag,dist)=>{
    await change(tag,()=>choose(tag,'图片效果','倒影','下方 '+dist+' 磅'),(photo,p)=>{
      const v=color(photo);
      assert.equal(v.reflection,dist);assert.equal(v.reflectionLength,55);assert.equal(v.reflectionOpacity,45);
      assert.match(p.reflect,/below/);
    });
    const rgb=await pixels([[.07,1.035],[.07,1.13],[.07,1.3],[.07,1.52],[.07,1.7]]);
    await record(tag+'-pixels',{rgb});return rgb.map(px=>px[0]);
  };
  const near=await test('126-near',0),far=await test('126-far',8);
  assert.ok(near[0]<far[0] && far[1]<far[2] && far[2]<far[3] && far[3]<far[4]);
  const photo=await read(),status=await d.status();
  await choose('130','图片效果','更多设置…');await d.observe(box);
  assert.equal(await d.node(box+' [role=tab][aria-selected=true]','n.textContent'),'效果');
  for(const [field,value] of [['reflection',8],['reflectionLength',55],['reflectionOpacity',45]])
    assert.equal(await d.node(box+' [name='+field+']','n.valueAsNumber'),value);
  await c.shot('130-settings');
  await d.fill('reflection',20);await d.fill('softEdge',12);
  await c.shot('130-preview');await escape();await c.until(()=>d.node(box,'!n'),'close effect dialog');
  assert.deepEqual(await read(),photo);assert.equal((await d.status()).revision,status.revision);
  await record('130-cancel');
  await place(665);
  await change('126-edge',()=>choose('126-edge','图片效果','倒影','下方 4 磅'),p=>assert.equal(color(p).reflection,4));
  const edge=await d.node(surface,`(()=>{
    const r=n.getBoundingClientRect(),page=n.closest('.office-page'),p=page.getBoundingClientRect();
    return {bottom:r.bottom,page:p.bottom,overflow:getComputedStyle(page).overflow,clip:getComputedStyle(page).clipPath};
  })()`);
  const gap=await pixels([[.07,1.14],[.21,1.14],[.35,1.14],[.5,1.14],[.93,1.14]]);
  await record('126-page',{edge,gap});await c.shot('126-edge-crop');
  assert.ok(gap.every(pixel=>pixel.join()===gap[0].join()));
  assert.ok(edge.page>edge.bottom&&edge.page<edge.bottom+40);
  assert.ok(['hidden','clip'].includes(edge.overflow)||edge.clip!=='none');
  c.passed('UI-O126','UI-O130');
}

export async function pictureSizeDialog(c){
  const {d,read,change,record,escape}=await setup(c);
  const values=async()=>Promise.all(['宽','高'].map(axis=>d.node('.document-ribbon input[aria-label="图片'+axis+'度（厘米）"]','n.valueAsNumber')));
  const dialog=async()=>Promise.all(['width','height'].map(k=>d.node(box+' [name='+k+']','n.valueAsNumber')));
  const open=async()=>{
    const active=await values();
    await d.tool('图片尺寸设置');await d.observe(box);
    assert.deepEqual(await dialog(),active);
  };
  const start=await read(),initial=await values(),revision=(await d.status()).revision;
  await open();await d.fill('width',7.5);
  const linked=await dialog();
  assert.deepEqual(linked,[7.5,Number((7.5*start.height/start.width).toFixed(2))]);
  await c.shot('100-linked');await escape();await c.until(()=>d.node(box,'!n'),'cancel picture dimensions');
  assert.deepEqual(await read(),start);assert.deepEqual(await values(),initial);assert.equal((await d.status()).revision,revision);
  await record('100-cancel',{initial,linked});
  await change('100-size',async()=>{
    await open();await d.fill('width',7.5);await d.click(box+' button[type=submit]');
  },photo=>{
    assert.ok(Math.abs(photo.width*2.54/72-7.5)<.01);
    assert.ok(Math.abs(photo.width/photo.height-start.width/start.height)<.001);
  });
  assert.deepEqual(await values(),linked);
  await open();await c.shot('100-return');await escape();
  await record('100-result',{values:await values()});
  c.passed('UI-O100');
}
