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
import {selectSlideText,commitSlideText} from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';

export async function editGrid(c,code,i,target,{canvas,ribbon,click,go,tool,tab,size,visible,frame,key}){
  const {ui,evaluate,call,waitForForm}=c;
  const table=code==='P142'?'5':'6';
  const cell=(r,col)=>canvas+' td[data-slide-cell="'+table+':cell:'+r+':'+col+'"]';
  await go('256');
  const set=async(label,values)=>{
    await tool(label);
    await visible('.form-popover form');
    await evaluate(`(()=>{
      const form=document.querySelector('.form-popover form');
      for(const [name,value] of Object.entries(${JSON.stringify(values)})){
        const field=form.querySelector('[aria-label='+JSON.stringify(name)+']');
        if(!field)throw new Error('missing table field '+name);
        field.value=value;
        if(field.value!==value)throw new Error(name+' rejected '+value);
        field.dispatchEvent(new Event('change',{bubbles:true}));
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const select=async(r,col,group='表格样式')=>{
    await click(cell(r,col));await tab(group);await frame();
  };
  if(code==='P076'){
    await select(1,i===1?2:1,'表格工具');
    if(i===1)return tool('底端对齐');
    return set('单元格边距',i===0?{'左（pt）':'15'}:{'上（pt）':'7.2'});
  }
  if(code==='P077'){
    await select(1,1);
    if(i===1)return set('单元格填充',{'填充方式':'rgb','颜色':'#afd9f7'});
    return click(ribbon+' input[aria-label="'+(i===0?'标题行':'隔行底色')+'"]');
  }
  if(code==='P091Reset'){
    await select(3,i===2?1:0);
    return set('单元格边框',{'应用范围':'single','边框位置':i===2?'left':'right',
      '线型':i?'inherit':'solid','线宽（pt）':'4','边框颜色':'#932582'});
  }
  if(i===1){
    const [r,col]=code==='P091'?[3,2]:[1,0];
    await tab('开始');
    await evaluate(ui(cell(r,col))+'.focus({preventScroll:true})');
    await key('F2',113);
    const editor=cell(r,col)+'[data-slide-inline-editor]';
    await visible(editor);
    const text=' M-'+code+'-B';
    await evaluate(selectSlideText(ui(editor),target.rows[r][col].text.length-text.length));
    await call('Input.insertText',{text});
    await commitSlideText(c);
    return;
  }
  if(code==='P091'){
    await select(3,0);
    return set('单元格边框',{'应用范围':'single','边框位置':'right','线型':'solid','线宽（pt）':i?'3':'2','边框颜色':'#932582'});
  }
  assert.equal(code,'P142');
  await click(canvas+' [data-slide-shape="7"]');
  const axis=i===0?'width':'height';
  await size(axis,target.bounds[axis]/12700);
}

// The cells carry two independent definitions. The visible edge must have
// one segment, including when both sides fall back to the table style.
export async function inspectGridEdge(c,canvas,code,step){
  const {evaluate,until}=c;
  const expected=code==='P091Reset'?['#256A91','#932582','#256A91','#236F78']:['#256A91','#256A91','#256A91','#932582'];
  const segments=canvas+'[data-document-page="1"] [data-slide-table-border="v:3:1"]';
  const sample=()=>evaluate(`[...document.querySelectorAll(${JSON.stringify(segments)})].map(line=>({
    color:line.getAttribute('stroke'),cap:line.getAttribute('stroke-linecap'),width:getComputedStyle(line).strokeWidth,
    height:line.getBoundingClientRect().height,
  }))`);
  return until(async()=>{
    const lines=await sample();
    return lines.length===1&&lines[0].color===expected[step]&&parseFloat(lines[0].width)>0&&lines[0].height>0&&lines[0];
  },'one visible table edge '+expected[step]).catch(async error=>{
    throw new Error(error.message+' '+JSON.stringify(await sample()));
  });
}
