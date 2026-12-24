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
import { tableDriver } from './check-pptx-table-menu-desktop.mjs';

export const pictureStyleFixtures = ['pptx-23-picture-editing-and-shared-assets.pptx'];
const slide='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const shape=id=>slide+' [data-slide-shape="'+id+'"]';
const menu=label=>'[role=menuitem][aria-label="'+label+'"]';
const form='.form-popover form';
const summary=items=>items.filter(el=>el.type==='image').map(el=>({
  id:el.id,yaw:el.appearance3d?.scene?.camera?.rotation?.longitude??0,source:el.resourceId,bounds:el.bounds,rotation:el.rotation,crop:el.crop,mask:el.geometry?.preset,
  line:el.line?Object.fromEntries(['color','width','dash','join','kind','transparency'].map(key=>[key,el.line[key]])):null,
  radii:(el.effects??[]).map(e=>e.radius),transparency:el.transparency??0,effects:(el.effects??[]).map(e=>e.type),filters:el.pictureEffects??[],
}));
const at=(items,id='5')=>items.find(item=>item.id===id);
const baseline=items=>items.map(({id,source,rotation,bounds,crop})=>({id,source,rotation,bounds,crop}));
const filter=(items,kind)=>at(items).filters.find(f=>f.kind===kind);
async function pictureDriver(context,name) {
  const {evaluate,ui,hit,mouseClick,waitForForm,until}=context;
  const driver=await tableDriver(context,name,pictureStyleFixtures[0],1,summary);
  const {tab,tool,wait,commit,current}=driver;
  const pick=async id=>{await hit('select picture '+id,shape(id));await tab('图片工具')};
  await pick(5);
  const source=await current();
  assert.ok(at(source).rotation && at(source).crop.left);
  const entry=async(label,value)=>{
    await tool(label);await wait(menu(value),'open '+label);
    await mouseClick(menu(value));
  };
  const submit=async(label,values,cancel=false)=>{
    await tool(label);
    await wait(form,label+' fields');
    await evaluate(`(()=>{
      const form=${ui(form)};
      for(const [name,value] of Object.entries(${JSON.stringify(values)})) {
        const field=[...form.elements].find(el=>el.getAttribute('aria-label')===name);
        if(!field)throw Error('missing '+name);
        field.value=value;
        field.dispatchEvent(new Event('input',{bubbles:true}));
      }
      if(!${cancel})form.requestSubmit();
    })()`);
    if(cancel)await driver.cancel();
    await waitForForm();
  };
  const check=async(code,action,verify,reset=false)=>{
    await pick(5);
    await commit(code,action,async(before,after)=>{
      assert.deepEqual(baseline(after),baseline(source));
      assert.deepEqual(after.filter(x=>x.id!=='5'),source.filter(x=>x.id!=='5'));
      const value=await verify(after,before);
      return {value,object:at(after)};
    },reset);
  };
  const pixels=async()=>until(()=>evaluate(`(()=>{
    const image=${ui(shape(5)+' .slide-picture-frame img')};
    if(!image?.naturalWidth||!image.complete)return;
    const canvas=document.createElement('canvas');
    canvas.width=72;canvas.height=39;
    const ctx=canvas.getContext('2d');ctx.drawImage(image,0,0,72,39);
    const pixels=ctx.getImageData(0,0,72,39).data;
    let opaque=0,colors=0,mean=0,blue=0;
    for(let i=0;i<pixels.length;i+=4) {
      if(!pixels[i+3])continue;
      const [r,g,b]=pixels.slice(i,i+3);
      opaque++;
      if(r!==g||g!==b)colors++;
      if(b>r+6)blue++;
      mean+=(r+g+b)/3;
    }
    return {opaque,colors,blue,mean:opaque?mean/opaque:0,opacity:getComputedStyle(image).opacity};
  })()`),'read processed image pixels');
  return {...driver,pick,source,check,submit,entry,pixels};
}
export async function checkPptxPicturePaintDesktop(context) {
  const {evaluate,ui,valueOf}=context;
  const {tool,check,submit,finish,entry,nextFrame}=await pictureDriver(context,'picturePaint');
  await check('quick',()=>entry('快速样式','白色相框与阴影'),async state=>{
    assert.ok(at(state).effects.includes('outerShdw'));assert.equal(at(state).line.width,5);
  });
  await check('reset-style',()=>tool('重设样式'),async state=>{assert.equal(at(state).line,null);assert.deepEqual(at(state).effects,[])});
  const paint={'边框颜色':'#2961c1','边框宽度（pt）':'7.5','线型':'dash','边框透明度 (%)':'37','边框拐角':'round'};
  const outline=shape(5)+' .slide-picture-outline';
  const border=()=>evaluate(`(()=>{
    const css=getComputedStyle(${ui(outline)});
    return {corners:css.borderRadius,opacity:css.opacity,clip:css.clipPath,
      sides:['Top','Right','Bottom','Left'].map(side=>[css['border'+side+'Style'],css['border'+side+'Color'],parseFloat(css['border'+side+'Width'])])};
  })()`);
  await check('round',()=>submit('图片边框',paint),async state=>{
    const edge=await border();
    assert.equal(at(state).line.join,'round');assert.equal(at(state).line.width,7.5);
    assert.equal(at(state).line.transparency,37);
    assert.ok(edge.sides.every(([dash,color,w])=>dash==='dashed'&&color==='rgb(41, 97, 193)'&&w>3));
    assert.ok(parseFloat(edge.corners)>0);
    assert.equal(edge.opacity,'0.63');
    await valueOf('.slide-status-tools input[data-zoom]','175%');await nextFrame();
    const zoomed=await border();
    assert.ok(zoomed.sides[0][2]>edge.sides[0][2]);
    await context.hit('fit page','.slide-status-tools button[aria-label="适应整页"]');
    return {edge,zoomed};
  });
  await check('clear',()=>submit('图片边框',{'边框显示':'none'}),async state=>{
    assert.equal(at(state).line.kind,'none');
    assert.equal(await evaluate('Boolean('+ui(outline)+')'),false);
  });
  await check('bevel',()=>submit('图片边框',{...paint,'边框拐角':'bevel'}),async state=>{
    const edge=await border();
    assert.ok(edge.clip.startsWith('polygon'));assert.equal(at(state).line.join,'bevel');
    return edge;
  });
  await check('explicit-solid-miter',()=>submit('图片边框',{'线型':'solid','边框拐角':'miter','边框透明度 (%)':'0'}),async state=>{
    const edge=await border();
    assert.deepEqual(at(state).line,{kind:'solid',color:'#2961C1',width:7.5,dash:'solid',join:'miter',transparency:0});
    assert.ok(edge.sides.every(([style])=>style==='solid'));assert.equal(edge.opacity,'1');
    return edge;
  });
  await check('keep-solid-miter',()=>submit('图片边框',{'边框宽度（pt）':'4'}),async state=>{
    assert.deepEqual(at(state).line,{kind:'solid',color:'#2961C1',width:4,dash:'solid',join:'miter',transparency:0});
  });
  await check('crop-ellipse',()=>entry('裁剪样式','椭圆'),async state=>{
    assert.equal(at(state).mask,'ellipse');
    const css=await evaluate('getComputedStyle('+ui(shape(5)+' .slide-picture-frame')+').clipPath');
    assert.ok(css.includes('pptx-picture-mask-'));return css;
  });
  await finish(['U-O08','U-O09','U-O12','U-O18']);
}

export async function checkPptxPictureColorDesktop(context) {
  const {check,submit,entry,pixels,finish,status,tool}=await pictureDriver(context,'pictureColor');
  const orig=await pixels();
  assert.ok(orig.colors>0);
  await check('gray',()=>entry('重新着色','灰阶'),async state=>{
    const result=await pixels();
    assert.ok(filter(state,'grayscl')&&result.opaque&&result.colors===0);
    return result;
  });
  await check('blue',()=>entry('重新着色','蓝色单色'),async state=>{
    const result=await pixels();
    assert.ok(!filter(state,'grayscl')&&filter(state,'duotone')&&result.colors>0&&result.blue>0);
    return result;
  });
  await check('restore',()=>entry('重新着色','恢复原色'),async state=>{
    const result=await pixels();
    assert.deepEqual(result,orig);assert.ok(!filter(state,'duotone'));return result;
  });
  const before=await status();
  await submit('图片透明度',{'透明度 (%)':'91'},true);
  assert.equal((await status()).revision,before.revision);
  await check('mask',()=>submit('设置透明色',{'目标颜色':'#ffffff'}),async state=>assert.ok(filter(state,'clrChange')));
  for(const percent of [100,0,35]) {
    await check('alpha-'+percent,()=>submit('图片透明度',{'透明度 (%)':String(percent)}),async(state,before)=>{
      assert.equal(at(state).transparency,percent);
      assert.deepEqual(filter(state,'clrChange'),filter(before,'clrChange'));
      const result=await pixels();
      assert.ok(percent===100?result.opaque===0:result.opaque>0);
      return result;
    });
  }
  await check('remove',()=>tool('移除透明色'),async state=>{
    assert.ok(!filter(state,'clrChange'));assert.equal(at(state).transparency,35);
  });
  await check('warm',()=>entry('重新着色','棕色单色'),async state=>filter(state,'duotone'));
  await finish(['U-O11','U-O13'],{orig});
}

export async function checkPptxPictureLuminanceDesktop(context) {
  const {ui,evaluate}=context;
  const {tool,submit,check,pixels,finish}=await pictureDriver(context,'pictureLuminance');
  const brightness=async state=>[filter(state,'lum')?.brightness??0,filter(state,'lum')?.contrast??0,at(state).transparency];
  await check('opacity',()=>submit('图片透明度',{'透明度 (%)':'28'}),async state=>assert.equal(at(state).transparency,28));
  for(const [caption,value,direction] of [['亮度',98,1],['亮度',-98,-1],['对比度',98,1],['对比度',-98,-1]]){
    const field=caption==='亮度'?0:1;
    const step=(direction===1?'增加':'降低')+caption;
    const read=async(state,before,expected)=>{
      const previous=await brightness(before);
      previous[field]=expected;
      assert.deepEqual(await brightness(state),previous);
      assert.equal(previous[2],28);
      const measured=await pixels();
      assert.ok(measured.opaque>0);
      if(Math.abs(expected)===100) {
        const button='.document-ribbon:not([hidden]) button[aria-label="'+step+'"]';
        assert.equal(await evaluate(ui(button)+'.disabled'),true);
        if(!field)assert.ok(direction>0?measured.mean>250:measured.mean<4,JSON.stringify(measured));
      }
      return measured;
    };
    const name=(field?'contrast-':'brightness-')+(direction>0?'up':'down');
    await check(name+'-numeric',()=>submit('图片'+caption,{[caption+' (%)']:String(value)}),(state,before)=>read(state,before,value));
    await check(name+'-step',()=>tool(step),(state,before)=>read(state,before,100*direction),true);
    if(!field&&direction<0)await check('restore',()=>submit('图片亮度',{'亮度 (%)':'0'}),(state,before)=>read(state,before,0));
  }
  await finish(['U-O14','U-O15']);
}
export async function checkPptxPictureEffectsDesktop(context) {
  const {submit,check,finish,wait}=await pictureDriver(context,'pictureEffectsLocal');
  for(const [label,kind,selector] of [
    ['图片阴影','outerShdw','[data-picture-shadow]'],['图片辉光','glow','[data-picture-glow]'],
    ['图片软边','softEdge','[data-picture-soft-edge]'],['图片倒影','reflection','[data-picture-reflection]'],
  ]) {
    await check(kind,()=>submit(label,{'半径（pt）':'9'}),async state=>{
      assert.ok(at(state).effects.includes(kind));
      await wait(shape(5)+' '+selector,'show '+label);
    });
  }
  await check('rotate3d',()=>submit('三维旋转',{'偏航（°）':'15'}),async state=>{
    assert.equal(at(state).yaw,15);
    assert.equal(at(state).effects.length,4);
    await wait(shape(5)+' img','keep native picture in 3D');
  });
  await finish(['U-O07']);
}

export async function checkPptxPictureControlsDesktop(context) {
  const {ui,evaluate,mousePoint,mouseClick,resize,call,shot,until,hit,valueOf}=context;
  const {tab,tool,wait,move,commit,status,current,finish,cancel,nextFrame}=await tableDriver(context,
    'pictureControls',pictureStyleFixtures[0],1,items=>summary(items).map(row=>({...row,
      aspect:items.find(item=>item.id===row.id).locks?.noChangeAspect===true})));
  const ribbon='.document-ribbon:not([hidden]) ';
  const quick='.office-slide-quick-tools[aria-label="幻灯片对象快捷工具"]';
  const action=label=>'button[aria-label="'+label+'"]';
  const input=label=>ribbon+'input[aria-label="'+label+'"]';
  const frame='.office-slide-crop-box';
  const select=async id=>{await hit('select '+id,shape(id));await tab('图片工具');await nextFrame()};
  const click=async(id,button='left',count=1,modifiers=0)=>{
    const point=await mousePoint(shape(id));
    for(const type of ['mousePressed','mouseReleased']){
      await call('Input.dispatchMouseEvent',{type,...point,button,buttons:type==='mouseReleased'?0:button==='left'?1:2,
        clickCount:count,modifiers});
    }
    await nextFrame();
  };
  const first=await status();
  const samples=[];
  for(const [width,height,id] of [[1830,1020,5],[845,796,6]]){
    await resize(width,height);
    await hit('fit slide into editing viewport','.slide-status-tools '+action('适应整页'));
    await nextFrame();
    await click(id);
    await wait(quick,'open picture quick tools');
    await new Promise(r=>setTimeout(r,200));
    const result=await evaluate(`(()=>{
      const object=${ui(shape(id))},panel=${ui(quick)},slide=${ui(slide)};
      const r=panel.getBoundingClientRect(),box=object.getBoundingClientRect();
      const overlap=other=>r.top<other.bottom&&other.top<r.bottom&&r.left<other.right&&other.left<r.right;
      return {bar:r.toJSON(),box:box.toJSON(),screen:innerWidth,handles:object.querySelectorAll('[data-direction]').length,
        rotation:!!object.querySelector('.office-slide-rotate-handle'),overlay:overlap(box),
        text:[...slide.querySelectorAll('.slide-text-paragraph')].filter(el=>overlap(el.getBoundingClientRect())).map(el=>el.textContent)};
    })()`);
    console.log('position',JSON.stringify(result));
    assert.equal(result.handles,8);assert.ok(result.rotation);
    assert.ok(!result.overlay&&result.bar.left>0&&result.bar.right<result.screen);
    assert.deepEqual(result.text,[]);
    samples.push(result);
    await shot('pptx-pictureControls-'+width);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:16,y:150,buttons:0});
    await until(()=>evaluate('!'+ui(quick)),'dismiss on pointer leave');
  }
  await resize(1840,1040);await nextFrame();
  await select(6);
  const dimensions=await evaluate('['+ui(input('宽度 (厘米)'))+'.value,'+ui(input('高度 (厘米)'))+'.value,'+
    ui(input('锁定纵横比'))+'.checked]');
  assert.deepEqual(dimensions,['12.30','6.51',true]);
  await select(8);
  for(const name of ['在画布上裁剪','裁剪'])assert.equal(await evaluate(ui(ribbon+action(name))+'.disabled'),true);
  await click(5);
  await click(5,'left',2);
  await wait(frame,'start crop with double click');
  await cancel();
  await until(()=>evaluate('!'+ui(frame)),'cancel double click crop');
  await wait(shape(5)+'.office-active-object','keep rotated image after Escape');
  await click(5,'right');
  for(const label of ['在画布上裁剪','设置对象格式','图层顺序'])await wait(menu(label),label+' on picture context menu');
  await mouseClick(menu('在画布上裁剪'));
  await wait(frame,'crop via context menu');
  await hit('cancel draft','.office-slide-quick-tools '+action('取消裁剪'));
  await tab('视图');await tool('选择窗格');
  const list='.office-properties:not([hidden]) .office-slide-selection-list ';
  await wait(list+'[data-slide-object="5"] .office-nav-item[aria-pressed="true"]','locate same image in pane');
  await mouseClick('.office-properties:not([hidden]) '+action('关闭窗格'));
  assert.equal((await status()).revision,first.revision);
  await select(5);
  await commit('fill',async()=>{
    await tool('在画布上裁剪');await wait(frame,'show canvas crop');
    await valueOf('.office-slide-quick-tools select[aria-label="裁剪比例和适应方式"]','fill');
    await hit('apply fill mode','.office-slide-quick-tools '+action('应用裁剪'));
  },async(before,after)=>{
    assert.deepEqual(baseline(after).map(({crop,...item})=>item),baseline(before).map(({crop,...item})=>item));
    assert.notDeepEqual(at(before).crop,at(after).crop);
    assert.ok(Object.values(at(after).crop).every(value=>value>=0));
    return at(after).crop;
  });
  await select(6);
  const change=async(label,value)=>{
    const field=ui(input(label+' (厘米)'));
    await evaluate(field+'.focus();'+field+'.select()');
    await call('Input.insertText',{text:value});
    await evaluate(field+'.blur()');
  };
  const box=items=>at(items,'6').bounds;
  await commit('resize',()=>change('宽度','6.15'),async(before,after)=>{
    assert.equal(box(after).width,2214000);
    assert.equal(box(after).height,Math.round(2214000*box(before).height/box(before).width));
    return box(after);
  });
  await select(6);
  await commit('unlock',()=>mouseClick(input('锁定纵横比')),async(before,after)=>{
    assert.equal(at(after,'6').aspect,false);assert.equal(at(before,'6').aspect,true);
  });
  await select(6);
  await commit('height',()=>change('高度','5.3'),async(before,after)=>{
    assert.equal(box(after).width,box(before).width);assert.equal(box(after).height,1908000);
    return box(after);
  });
  await select(6);
  await commit('natural',()=>tool('还原原始尺寸'),async(before,after)=>{
    assert.equal(box(after).width,576*9525);
    assert.deepEqual(at(after).crop,at(before).crop);
    return box(after);
  });
  await click(5);
  await click(6,'left',1,8);
  await tab('图片工具');
  await commit('align',async()=>{await tool('对齐对象');await mouseClick(menu('左对齐'))},async(before,after)=>{
    assert.deepEqual(at(before,'8'),at(after,'8'));
    assert.deepEqual(before.map(x=>x.source),after.map(x=>x.source));
    assert.notDeepEqual(box(after),box(before));
    return after.map(({id,bounds})=>({id,bounds}));
  },true);
  await finish(['U-O01','U-O02','U-O05','U-O16','U-O19','U-O22'],{dimensions,samples,targets:await current()});
}

export async function checkPptxPictureScopeDesktop(context) {
  const {evaluate,ui,hit,shot,mouseClick,call,until}=context;
  const read=items=>({pictures:summary(items),text:items.filter(item=>item.type==='shape').map(({id,text})=>({id,text}))});
  const {tab,tool,wait,nextFrame,status,current,commit,finish,cancel}=await tableDriver(context,'pictureScope',pictureStyleFixtures[0],1,read);
  const evidence=[];
  const inspect=async mode=>{
    await nextFrame();
    const entries=await evaluate(`[...new Set([...document.querySelectorAll('.document-ribbon [aria-label],#overlays [aria-label],dialog[open] [aria-label]')]
      .filter(el=>el.getClientRects().length).map(el=>el.getAttribute("aria-label")))]`);
    const outside=entries.filter(name=>/图片文本修复|人像美颜|[2２] ?倍放大|图片转 ?PDF|图片设计|提取卡证|图片转文档|图片转表格|更多图库/i.test(name));
    assert.deepEqual(outside,[]);
    evidence.push({mode,entries});
  };
  await inspect('no picture');
  const old=await status(),source=await current();
  const select=async id=>{await hit('select '+id,shape(id));await tab('图片工具')};
  await select(6);
  await inspect('single picture');
  await tool('锐化');
  const sharpen='dialog[open][aria-label="锐化"] ';
  await until(()=>evaluate(ui(sharpen+'img')+'?.naturalWidth'),'render sharpened preview');
  await inspect('single sharpen');
  await shot('pptx-pictureScope-sharpen');
  await mouseClick(sharpen+'header button');
  await until(()=>evaluate('!'+ui(sharpen+'img')),'exit preview');
  assert.deepEqual(await current(),source);
  await nextFrame();
  if(await evaluate('!!'+ui('.office-group-popup')))await cancel();
  const point=await evaluate(`(()=>{const obj=${ui(shape(6))},box=obj.getBoundingClientRect();
    for(const dx of [.34,.55,.73])for(const dy of [.26,.45,.65]){
      const x=box.left+dx*box.width,y=box.top+dy*box.height;
      if(obj.contains(document.elementFromPoint(x,y)))return {x,y};
    }
    return {hit:document.elementFromPoint(box.left+box.width/2,box.top+box.height/2)?.className};
  })()`);
  assert.ok(point.x,JSON.stringify(point));
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  await wait(menu('在画布上裁剪'),'picture menu');await inspect('picture context');
  await cancel();
  await select(6);
  await evaluate(ui(shape(5))+'.dispatchEvent(new MouseEvent("click",{bubbles:true,shiftKey:true}))');
  await tab('图片工具');
  await inspect('two pictures');
  await tool('多图轮播');
  const dialog='dialog[open][aria-label="多图轮播"] ';
  await wait(dialog+'.pptx-carousel-stage','multi-image carousel');
  await inspect('carousel');
  await mouseClick(dialog+'button[aria-label="预览效果"]');
  await until(()=>evaluate('Array.from('+ui(dialog+'.pptx-carousel-stage')+'.children,e=>e.getAnimations().length).filter(Boolean).length===3'),'preview all three');
  await cancel();await nextFrame();
  assert.deepEqual(await current(),source);
  const popup='dialog.office-slide-ocr[open] ';
  const text=popup+'textarea';
  const open=async()=>{
    await select(6);
    await tool('识别图片文字');
    await wait(text,'OCR results');
    const value=await evaluate(ui(text)+'.value');
    assert.ok(value.trim(),value);
    await evaluate(ui(text)+'.focus();'+ui(text)+'.select()');
    assert.equal(await evaluate(ui(text)+'.selectionEnd'),value.length);
    await call('Input.insertText',{text:'A-17 核验记录'});
    return value;
  };
  const recognized=await open();
  await inspect('image OCR');
  await cancel();
  assert.deepEqual(await current(),source);
  assert.equal((await status()).revision,old.revision);
  assert.equal(await open(),recognized);
  await mouseClick(popup+'button[aria-label="复制结果"]');
  await until(()=>evaluate("navigator.clipboard.readText().then(text=>text==='A-17 核验记录')"),'copy corrected OCR into the clipboard');
  await shot('pptx-pictureScope-OCR');
  await commit('insert',()=>mouseClick(popup+'button[aria-label="插入为文本框"]'),async(before,after)=>{
    assert.deepEqual(before.pictures,after.pictures);
    const inserted=after.text.at(-1);
    assert.equal(after.text.length,before.text.length+1);
    assert.equal(inserted.text,'A-17 核验记录');
    return {recognized,inserted};
  });
  await finish(['U-S04','U-S65'],{recognized,evidence},(changed,before,after)=>{
    assert.ok(changed.includes('ppt/slides/slide1.xml'));
    assert.ok(changed.every(name=>!name.startsWith('ppt/media/')));
    assert.deepEqual(before['ppt/media/image.png'],after['ppt/media/image.png']);
  });
}

export async function checkPptxPictureLocalDesktop(context) {
  const {hit}=context;
  const {tool,pick,submit,commit,finish,wait}=await pictureDriver(context,'pictureLocal');
  await commit('X02-rotate',()=>submit('旋转',{'角度':'20'}),async(before,after)=>{
    assert.equal(at(after).rotation,20);
    assert.deepEqual(after,before.map(x=>x.id==='5'?{...x,rotation:20}:x));
    return [at(before).rotation,at(after).rotation];
  },true);
  await pick(5);
  await commit('X02-remove',async()=>{
    await tool('移除图片背景');
    const modal='dialog.office-picture-background[open]';
    await wait(modal+' canvas','selected image background preview');
    await hit('apply background to the selected picture only',modal+' button[aria-label="应用到图片"]');
  },async(before,after)=>{
    const source=at(after).source;
    assert.notEqual(at(before).source,source);
    assert.deepEqual(after,before.map(x=>x.id==='5'?{...x,source}:x));
    return [at(before).source,source];
  });
  await finish(['X02'],{},(changed,before,after,state)=>{
    const dest=at(state).source;
    assert.ok(changed.includes(dest));
    for (const ref of state.filter(x=>x.id!=='5')) assert.deepEqual(after[ref.source],before[ref.source]);
  });
}
