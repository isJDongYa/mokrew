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
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';
import {pair} from './pptx-handoff-shapes.mjs';
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';

function parents(items,target){
  for(const item of items){
    if(item.id===target)return [];
    if(item.children){
      const deep=parents(item.children,target);
      if(deep)return [item.id,...deep];
    }
  }
}
export async function editShapes(c,code,i,expected,driver){
  const {deck,canvas,ribbon,checkpoint,go,click,tool,tab,visible,frame,key,form,size,choose}=driver;
  const {ui,evaluate,call,valueOf}=c;
  const [a,b]=pair(code);
  const current=i===1&&code!=='P066'?b:a, next=current===a?expected.a:expected.b;
  const selector=id=>canvas+' [data-slide-shape="'+id+'"]';
  const pane='.office-slide-selection-list';
  const row=id=>pane+' [data-slide-object="'+id+'"]';
  const select=async target=>{
    const items=(await deck()).slides.find(s=>s.id===target.slideId).elements;
    const path=parents(items,target.shapeId);
    assert.ok(path,'shape in selection pane');
    if(!path.length)return click(selector(target.shapeId));
    await tab('视图');
    if(!await evaluate('Boolean('+ui(pane)+')'))await tool('选择窗格');
    const chain=[...path,target.shapeId];
    for(let k=0;k<path.length;k++){
      if(!await evaluate(ui(row(chain[k+1]))+'?.getClientRects().length')){
        await click(row(chain[k])+' .office-slide-object-disclosure');await frame();
      }
    }
    await click(row(target.shapeId)+' .office-nav-item');await frame();
  };
  await go(current.slideId);
  const adjust=async axis=>{
    await select(current);
    await size(axis,axis==='rotation'?next.rotation:next.box[axis]/12700);
  };
  const append=async marker=>{
    const item=selector(current.shapeId),editor=item+' [data-slide-inline-editor]';
    await evaluate(ui(item)+'.focus({preventScroll:true})');
    await key('F2',113);await visible(editor);
    await evaluate(selectSlideText(ui(editor),next.text.length-marker.length));
    await call('Input.insertText',{text:marker});
    return commitSlideText(c);
  };
  const gesture=pptxGuideDesktopDriver(c);
  const center=async selector=>{
    await visible(selector);
    const box=await gesture.box(selector);
    return {x:box.left+box.width/2,y:box.top+box.height/2};
  };
  const connector=async()=>{
    await select(a);
    const tip=selector(a.shapeId)+' [data-connector-end="start"]';
    const start=await center(tip);
    const port=canvas+' [data-connection-shape="4"][data-connection-site="1"]';
    await gesture.mouse('mousePressed',start);
    const target=await center(port);
    assert.equal(await evaluate('Boolean('+ui(canvas+' [data-connection-shape="5"]')+')'),false);
    await gesture.mouse('mouseMoved',target);await frame();
    await gesture.mouse('mouseReleased',target);
  };
  const chevron=async()=>{
    await select(a);
    const parent=selector(a.shapeId),handle=parent+' [data-adjustment-handle="0"]';
    const start=await center(handle);
    const width=next.box.width,height=next.box.height;
    const position=width-Math.min(width,height)*.27;
    const finish=await evaluate(`(()=>{
      const matrix=${ui(parent+' > .office-slide-geometry')}.getScreenCTM();
      const {x,y}=new DOMPoint(${position},0).matrixTransform(matrix);
      return {x,y};
    })()`);
    await gesture.mouse('mousePressed',start);
    await gesture.mouse('mouseMoved',finish);await frame();
    await gesture.mouse('mouseReleased',finish);
  };
  const shapeTab=()=>click(ribbon+' [role=tab][data-office-tab=shape]');
  const submit=async values=>{
    await visible('.form-popover form');
    await evaluate(`(()=>{
      const form=document.querySelector('.form-popover form');
      for(const [key,value] of Object.entries(${JSON.stringify(values)})){
        const input=form.querySelector('[aria-label='+JSON.stringify(key)+']');
        if(!input)throw new Error('missing field '+key);
        input.value=value;
        if(input.value!==value)throw new Error('rejected '+key+' '+value);
        input.dispatchEvent(new Event('change',{bubbles:true}));
      }
      form.requestSubmit();
    })()`);
    await c.waitForForm();
  };
  const dropBefore=async id=>{
    await select(current);
    if(!await evaluate('Boolean('+ui(pane)+')')){await tab('视图');await tool('选择窗格')}
    const from=current.shapeId;
    const source=await c.mousePoint(row(from)+' .office-nav-item[draggable=true]');
    const destination=await evaluate(`(()=>{
      const item=${ui(row(id))},r=item.getBoundingClientRect();
      const x=r.left+r.width*.46,y=r.top+r.height*.78;
      if(!item.contains(document.elementFromPoint(x,y)))throw new Error('layer row obscured');
      return {x,y};
    })()`);
    await call('Input.setInterceptDrags',{enabled:true});
    let data,dropped=false;
    try{
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...source});
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...source,button:'left',buttons:1,clickCount:1});
      const [drag]=await Promise.all([c.cdpEvent('Input.dragIntercepted'),call('Input.dispatchMouseEvent',{
        type:'mouseMoved',x:source.x+9,y:source.y+7,button:'left',buttons:1})]);
      data=drag.data;
      assert.ok(data.items.some(e=>e.mimeType==='application/x-mokrew-pptx-object'&&e.data===from));
      await call('Input.dispatchDragEvent',{type:'dragEnter',...destination,data});
      await call('Input.dispatchDragEvent',{type:'dragOver',...destination,data});
      await visible(row(id)+'[data-slide-object-drop="after"]');
      await call('Input.dispatchDragEvent',{type:'drop',...destination,data});
      dropped=true;
    }finally{
      if(data&&!dropped)await call('Input.dispatchDragEvent',{type:'dragCancel',...destination,data});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...destination,button:'left',clickCount:1});
      await call('Input.setInterceptDrags',{enabled:false});
    }
  };
  const fill=async()=>{
    await select(current);await shapeTab();
    return valueOf(ribbon+' input[aria-label="形状填充"]','#7d8536');
  };
  const arrow=async()=>{
    await select(current);await shapeTab();await tool('轮廓样式');
    const action=i?'自定义终点箭头':'自定义起点箭头';
    await choose(action);return submit({'箭头类型':i?'diamond':'triangle','箭头宽度':'med','箭头长度':'lg'});
  };
  const brush=async()=>{
    await go(b.slideId);await select(b);await tab('开始');
    await click(ribbon+' [aria-label="格式刷"]:not(:disabled)');
    await visible('.document-body[data-slide-brush="format"]');
    await go(a.slideId);
    await c.mouseClick(selector(a.shapeId));
  };
  const line=async()=>{
    await select(current);await shapeTab();await tool('轮廓样式');
    await choose('粗细');await choose('3 磅');
    const prior=await checkpoint();
    assert.equal((current===a?prior.a:prior.b).line.width,3);
    await valueOf(ribbon+' input[aria-label="形状轮廓"]','#7d8536');
  };
  const palette=async colours=>{
    await tab('设计');await tool('更换母版配色');
    await submit(Object.fromEntries(Object.entries(colours).map(([role,colour])=>['强调色 '+role.slice(6),colour.toLowerCase()])));
  };
  switch(code){
    case 'P064':case 'P143':return adjust(['width','x','y'][i]);
    case 'P130':return adjust(['x','rotation','y'][i]);
    case 'P131':return adjust(['x','width','y'][i]);
    case 'P109':case 'P135':return i===1?line():adjust(i?'y':'x');
    case 'P066':if(!i)return brush();if(i===1)return append(' M-066-B');if(i===2)return adjust('x');break;
    case 'P139':if(!i)return dropBefore('5');if(i===1)return append(' M-139-B');if(i===2)return adjust('x');break;
    case 'P134':return !i?connector():i===1?adjust('x'):line();
    case 'P127':return !i?chevron():adjust(i===1?'width':'x');
    case 'P090':return i===1?fill():arrow();
    case 'P140':return i===1?fill():palette(i?{accent2:'#A45975'}:{accent3:'#18AD91'});
    case 'P140Palette':return palette(expected.palette);
    case 'P140Fill':case 'P140Line':{
      if(i===1)return palette(expected.palette);
      const outline=code==='P140Line';
      await select(a);await shapeTab();
      if(i===0)return valueOf(ribbon+' input[aria-label="'+(outline?'形状轮廓':'形状填充')+'"]','#b02c18');
      await tool('重置样式');
      return choose(outline?'恢复继承轮廓':'恢复继承填充');
    }
    case 'P141':
      await select(current);await shapeTab();
      if(i===1){await tool('渐变填充');return submit({'渐变角度':'63'})}
      await tool('编辑渐变色标');
      await click('[role=menuitem][aria-label^="色标 2"]');
      return submit(i?{'透明度 (%)':'36'}:{'位置 (%)':'43'});
    case 'P074':
      if(i===1)return dropBefore('57');
      if(i===2)return adjust('x');
      if(!i){
        await select(a);await click(ribbon+' [role=tab][data-office-tab=shape]');
        await tool('替代文字');await form('说明',next.description);return;
      }
      break;
  }
  assert.fail('Unregistered drawing control '+code+' '+i);
}
