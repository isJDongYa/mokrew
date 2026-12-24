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
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';
export async function editReferences(c,code,i,expected,driver){
  const {go,tab,tool,visible,frame,click,ribbon,canvas,key}=driver;
  const {mouseClick,evaluate,ui,call,valueOf,waitForForm,until}=c;
  const shape=id=>canvas+' [data-slide-shape="'+id+'"]';
  const enter=async (selector,value)=>{
    await visible(selector);
    await evaluate(ui(selector)+'.focus();'+ui(selector)+'.select()');
    await call('Input.insertText',{text:String(value)});
  };
  const text=async (selector,from,to,italic=false,cell=false)=>{
    await tab('开始');
    await evaluate(ui(selector)+'.focus({preventScroll:true})');await key('F2',113);
    const editor=selector+(cell?'':' ')+'[data-slide-inline-editor]';
    await visible(editor);
    await evaluate(selectSlideText(ui(editor),0,from.length));
    assert.equal(await evaluate('getSelection().toString()'),from);
    if(italic)await tool('斜体');
    else await call('Input.insertText',{text:to});
    await commitSlideText(c);
  };
  const place=async (id,property,box)=>{
    await click(shape(id));
    await click(ribbon+' [data-office-tab=shape]');
    await tool('位置与尺寸');
    const field=({width:'宽',height:'高',x:'X',y:'Y'})[property]+'（英寸）';
    const control='.form-popover input[aria-label="'+field+'"]';
    await visible(control);await valueOf(control,String(box[property]/914400));
    await click('.form-popover button[type=submit]');await waitForForm();
  };
  if(code==='P075'){
    await go('256');
    const cell=at=>canvas+' td[data-slide-cell="6:cell:'+at+'"]';
    if(i===1){
      await mouseClick(cell('1:4'));await tab('表格工具');
      return valueOf(ribbon+' input[aria-label="列宽 (厘米)"]','4.5');
    }
    return text(cell('1:1'),i?expected.text[0].slice(0,-3):'WEST BAY',expected.text[0],false,true);
  }
  if(code==='P095'){
    if(i===1){
      await go('257');await tab('切换');return tool('增加 间隔');
    }
    await go('305');
    return text(shape('2'),i?expected.title:'Breakwater cue · blinds',expected.title,i===2);
  }
  if(code==='P098'){
    if(i===1){
      await go('257');
      return text(shape(3),expected.note.split(' 2098020')[0],expected.note);
    }
    await go('256');
    return place(4,i?'y':'x',expected.objects.find(o=>o.id==='4'&&o.page==='256').bounds);
  }
  const [a,b]=expected.charts;
  const current=i===1&&['P055','P138'].includes(code)?b:a;
  await go(current.page);
  if(code==='P137'&&i!==1)return place(5,i?'height':'width',a.bounds);
  await mouseClick(shape(current.id));
  await tab('图表工具');await frame();
  if(code==='P138'&&i===1)return valueOf(ribbon+' select[aria-label="图例"]','r');
  if(code==='P055'&&i===1){
    await valueOf(ribbon+' select[aria-label="当前图表元素"]','title:::');
    await tool('图表元素');
    const panel='.office-slide-chart-tool[data-chart-tool="elements"] .office-slide-chart-element-form';
    await enter(panel+' input',b.title);
    return click(panel+' button[type=submit]');
  }
  if(code.startsWith('P080')&&i!==1){
    await tool('主轴范围');
    const field=label=>'.form-popover input[aria-label="'+label+'"]';
    await visible(field('最大值'));
    if(i===0){await valueOf(field('最小值'),'10');await valueOf(field('最大值'),'80')}
    else await valueOf(field('主要单位'),'14');
    await click('.form-popover button[type=submit]');return waitForForm();
  }
  await tool('编辑图表数据');
  const panel='.office-slide-chart-editor';
  const field=code==='P137'?'名称':code==='P138'&&!i?'数值 · 1':'数值 · 2';
  const input=panel+' input[aria-label="系列 1 · '+field+'"]';
  await visible(input);
  if(['P137','P138'].includes(code)){
    const scope=panel+' input[name="chart-data-scope"]';
    assert.equal(await evaluate(ui(scope+':checked')+'.value'),'selection');
    await mouseClick(scope+'[value=shared]');
    await until(()=>evaluate(ui(scope+':checked')+'.value==="shared"'),'use shared chart source');
  }
  await enter(input,code==='P137'?a.series[0][0]:a.series[0][1][field.endsWith('1')?0:1]);
  await mouseClick(panel+' button[type=submit]');
  await until(()=>evaluate('!'+ui(panel)),'apply the edited chart data');
}

export async function verifyReferences(c,code,expected,{canvas,click,visible}){
  const {evaluate,ui,until,activeDocument,host}=c;
  if(code==='P095'){
    const {walkTimedShow}=await import('./check-pptx-external-show-desktop.mjs');
    const source=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'timing',page:5,detail:true,limit:100}});
    const {timing,animations,playbackEffects}=source.content.pptx;
    const unavailable=playbackEffects.items.filter(effect=>effect.playback==='unavailable').map(effect=>effect.id);
    const cues=animations.items.map(a=>[a.id,a.targetShapeId,a.preset,a.trigger,a.durationMs]);
    assert.deepEqual(unavailable,['19']);
    assert.equal(timing.total,23);
    assert.equal(cues.length,3);
    assert.deepEqual(cues.map(a=>a[0]),['17','19','21']);
    await click('.document-mode[aria-label="编辑"]');
    await visible('.document-mode[aria-label="只读"]:not([aria-busy])');
    const playback=await walkTimedShow(c,{order:expected.pages.map(e=>e[0]),text:expected.title,
      advance:4500,cues,unavailable});
    assert.deepEqual(playback[4].animation.map(a=>a.animationId),['17','21']);
    assert.deepEqual(playback[4].timingOnly.map(a=>a.animationId),['19']);
    return {cues,unavailable,playback};
  }
  assert.equal(code,'P098');
  await click('.office-nav [data-slide-number="2"]');
  const root=canvas+'[data-document-page="2"]';
  const current=await host.runtime.dispatch('document.status',{id:await activeDocument()});
  const rendered=await until(()=>evaluate(`(()=>{
    const surface=${ui(root)};
    if(!surface||surface.dataset.documentRevision!=="${current.revision}")return;
    return [...surface.querySelectorAll('[data-object-preview-status]')].map(frame=>{
      const status=frame.querySelector('.office-slide-object-status');
      const img=frame.querySelector('img');
      return {
        state:frame.dataset.objectPreviewStatus,text:status.textContent,visible:!status.hidden&&status.getBoundingClientRect().height>0,
        width:img?.naturalWidth,height:img?.naturalHeight,
      };
    });
  })()`),'settle normal OLE previews and known undecodable pictures');
  assert.equal(rendered[0].state,'ready');
  assert.deepEqual([rendered[0].width,rendered[0].height],[496,262]);
  assert.deepEqual(rendered.slice(1).map(o=>[o.state,o.text,o.visible]),[
    ['missing','没有可用后备图',true],['decode-error','无法显示后备图',true]]);
  const network=await evaluate("performance.getEntriesByType('resource').some(entry=>entry.name.includes('example.invalid'))");
  assert.equal(network,false);
  return {rendered,network,revision:current.revision};
}
