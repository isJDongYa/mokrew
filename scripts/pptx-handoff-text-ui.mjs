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
import {target,observeText} from './pptx-handoff-text.mjs';
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';

function insertion(before,after){
  let start=0,end=before.length,next=after.length;
  while(start<end&&start<next&&before[start]===after[start])start++;
  while(end>start&&next>start&&before[end-1]===after[next-1]){end--;next--}
  assert.ok(start<end||next>start);
  return {start,end,insert:after.slice(start,next)};
}

export async function editText(c,code,i,expected,driver){
  const {ui,call,evaluate,valueOf,waitForForm,mouseClick,until}=c;
  const {deck,canvas,field,ribbon,go,click,tool,tab,visible,frame,key,form,size}=driver;
  const k=i===1&&target[code].length>1?1:0;
  const [page,id,row,col]=target[code][k];
  await go(String(page));
  const original=observeText(code,await deck())[k];
  const shape=canvas+' [data-slide-shape="'+id+'"]';
  const cell=row===undefined?null:canvas+' [data-slide-cell="'+original.grid[row][col][0]+'"]';
  const editor=cell?cell+'[data-slide-inline-editor]':shape+' :is([data-slide-inline-editor],textarea.document-inline-input)';
  const select=async(start,end=start)=>{
    if(cell){
      await mouseClick(cell+' [data-slide-text-offset="0"]');
      if(!await evaluate('Boolean('+ui(editor)+')'))await key('F2',113);
    }else{
      await evaluate(ui(shape)+'.focus({preventScroll:true})');await key('F2',113);
    }
    await visible(editor);
    await evaluate(selectSlideText(ui(editor),start,end));await frame();
  };
  const rewrite=async()=>{
    const {start,end,insert}=insertion(original.body,expected[k].body);
    await select(start,end);
    if(!insert)await key('Backspace',8);
    else if(insert.startsWith('\n')){
      await key('Enter',13);
      if(insert.length>1)await call('Input.insertText',{text:insert.slice(1)});
    }
    else await call('Input.insertText',{text:insert});
    await commitSlideText(c);
  };
  const adjust=async axis=>{
    if(cell){
      await tab('视图');
      const pane='.office-slide-selection-list';
      if(!await evaluate('Boolean('+ui(pane)+')'))await tool('选择窗格');
      await click(pane+' [data-slide-object="'+id+'"] .office-nav-item');
    }else await click(shape);
    await size(axis,expected[k].bounds[axis]/12700);
  };
  const range=async(start,end=start)=>{
    await select(start,end);await commitSlideText(c);await frame();await tab('开始');
  };
  const submit=async(label,values)=>{
    await tool(label);await visible(field);
    await evaluate(`(()=>{
      const panel=${ui(field)};
      for(const [key,value] of ${JSON.stringify(Object.entries(values))})panel.querySelector('[aria-label="'+key+'"]').value=value;
      panel.requestSubmit();
    })()`);
    await waitForForm();
  };
  if(code==='P059'||code==='P119'&&i!==1){
    const query=code==='P119'?'North Intake':['Calibration','/','Verification'][i];
    const replacement=code==='P119'?(i?'119C North Intake':'North Intake M-119-A'):['Verification','M-059-B /','Verification M-059-C'][i];
    const name=(await deck()).slides[0].elements.find(o=>o.id===String(id)).name;
    await tab('开始');await tool('查找');await visible(field);
    await evaluate(`(()=>{
      const panel=${ui(field)};panel.querySelector('input').value=${JSON.stringify(query)};
      panel.requestSubmit();
    })()`);
    const option='[role=menuitem][aria-label='+JSON.stringify(name)+']';
    await visible(option);await mouseClick(option);
    await until(()=>evaluate('window.getSelection().toString()==='+JSON.stringify(query)),'matched current text');
    await tool('替换');await visible(field+' select[aria-label="替换范围"]');
    assert.equal(await evaluate(ui(field+' select[aria-label="替换范围"]')+'.value'),'current');
    await evaluate(`(()=>{
      const panel=${ui(field)},[from,to]=panel.querySelectorAll('input');
      if(from.value!==${JSON.stringify(query)})throw Error('lost search selection');
      to.value=${JSON.stringify(replacement)};panel.requestSubmit();
    })()`);
    await waitForForm();
    return;
  }
  if(code==='P067'){
    if(i===2)return rewrite();
    const start=i?original.body.indexOf('\n')+2:1;
    await range(start,start+1);
    await valueOf(ribbon+' select[aria-label="段落级别"]',i?'0':'1');
    return;
  }
  if(code==='P068'&&i!==1){
    if(!i){
      await range(original.body.length);await tab('插入');await tool('页码字段');
      const first=await driver.checkpoint();
      assert.equal(first[0].body,original.body+'1');
    }
    await range(i?0:original.body.length);await tab('插入');
    await submit('符号',{'符号字符':i?'▲':'★'});return;
  }
  if(code==='P119'){
    await click(shape);await tab('绘图工具');
    await submit('艺术字变形',{'弧形角度（度）':'130'});return;
  }
  if(code==='P121'){
    await range(i===1?2:0,i===1?3:2);
    if(i===1){await tab('绘图工具');await submit('文字轮廓',{'轮廓颜色':'#7d1928','轮廓粗细（pt）':'3.5'})}
    else if(!i)await valueOf(ribbon+' input[aria-label="文字颜色"]','#a81354');
    else await tool('加粗');
    return;
  }
  if(code==='P122'){
    if(i===1)await click(shape);
    else await range(0,original.body.length);
    await tab('绘图工具');
    if(i===1)await submit('文字三维旋转',{'投影':'orthographicFront','X 轴（度）':'22','Y 轴（度）':'41','Z 轴（度）':'0'});
    else await submit('文字阴影',{'效果颜色':'#932f78','模糊（pt）':'0.5','不透明度（%）':'100','距离（pt）':i?'16':'19','方向（度）':'8'});
    return;
  }
  if(code==='P048'&&i===1){
    await click(shape);await tab('开始');await valueOf(ribbon+' select[aria-label="文字垂直对齐"]','middle');
    return;
  }
  if(code==='P128'&&i!==1)return adjust(i?'y':'x');
  if(['P097','P068','P133'].includes(code)&&i===1)return adjust('x');
  if(code==='P092'&&i===1)return adjust('width');
  if(code==='P093'&&i===1){
    await range(17,22);await tool('字距');await form('字距（pt）','1.5');
    return;
  }
  if(code==='P069'){
    const at=i===1?36:17;
    await range(at,at+1);
    if(i===1){await tool('行距');await form('行距数值','150')}
    else{await tool('段落缩进');await form(i?'首行缩进（pt）':'左缩进（pt）',i?'-18':'36')}
    return;
  }
  if(['P048','P058','P092','P093','P097','P128','P132','P133'].includes(code))return rewrite();
  throw Error('Unsupported text operation '+code);
}
