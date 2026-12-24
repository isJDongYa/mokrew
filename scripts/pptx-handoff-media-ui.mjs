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
import {replaceSlideTextInput} from './check-pptx-text-input.mjs';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

export async function editMedia(c,code,i,expected,driver){
  const {ui,evaluate,valueOf}=c;
  const {canvas,ribbon,go,click,tool,tab,visible,frame,key,form,size}=driver;
  const shape=id=>canvas+' [data-slide-shape="'+id+'"]';
  const page=i===1&&['P083','P085','P136'].includes(code)?'257':code==='P053'?(i===1?'258':'257'):'256';
  const fields=id=>expected.find(x=>x.id===page).elements.find(o=>o.id===String(id));
  await go(page);
  const adjust=async(id,axis)=>{
    await click(shape(id));await size(axis,fields(id).bounds[axis]/12700);
  };
  const replace=async(id,text)=>{
    const item=shape(id),editor=item+' [data-slide-inline-editor]';
    await evaluate(ui(item)+'.focus({preventScroll:true})');await key('F2',113);await visible(editor);
    await replaceSlideTextInput(c,editor,text);
  };
  const add=async(left,top)=>{
    await tab('插入');await tool('文本框');
    await visible('.document-body[data-slide-draw-tool="textBox"]');
    const g=pptxGuideDesktopDriver(c),r=await g.box(canvas);
    const at=f=>({x:r.left+r.width*(left+f),y:r.top+r.height*(top+f)});
    await g.mouse('mousePressed',at(0));await g.mouse('mouseMoved',at(.25));await g.mouse('mouseReleased',at(.25));
    const editor=canvas+' [data-slide-text-placement] [data-slide-inline-editor]';await visible(editor);
    await replaceSlideTextInput(c,editor,'M-'+code+'-'+'ABC'[i]);
  };
  switch(code){
    case 'P053':
      await tab('切换');
      if(i===0)await valueOf(ribbon+' select[aria-label="切换方向"]','r');
      else if(i===1){
        await click(ribbon+' input[aria-label="自动换页"]');
        const enabled=await driver.checkpoint();
        if(enabled[2].transition.advanceAfterMs!==0)throw Error('Unexpected first activation interval');
        await valueOf(ribbon+' input[aria-label="间隔 (秒)"]','5.1');
      }
      else await valueOf(ribbon+' input[aria-label="切换时长 (秒)"]','1.8');
      break;
    case 'P083':
      if(i===1)return adjust(5,'x');
      await click(shape(5));await click(ribbon+' [role=tab][data-office-tab=shape]');
      await tool('替代文字');await form(i?'标题':'说明',i?'M-P083-C':'M-P083-A');
      break;
    case 'P085':return adjust(5,['x','width','y'][i]);
    case 'P105':return i===1?add(.25,.5):adjust(4,i?'y':'x');
    case 'P108':
      if(!i)return add(.25,.25);
      if(i===1)return adjust(2,'x');
      return replace(expected[0].elements.find(o=>o.text==='M-P108-C').id,'M-P108-C');
    case 'P116':return i===1?adjust(401,'x'):replace(2,i?'M-P116-C':'M-P116-A');
    case 'P126':return i===1?add(.5,.5):adjust(87,i?'y':'width');
    case 'P129':{
      if(i!==1)return adjust(2,i?'y':'x');
      const pane='.office-slide-selection-list';
      await tab('视图');
      if(!await evaluate('Boolean('+ui(pane)+')'))await tool('选择窗格');
      const row=id=>pane+' [data-slide-object="'+id+'"]';
      if(!await evaluate(ui(row(842))+'?.getClientRects().length'))await click(row(841)+' .office-slide-object-disclosure');
      await click(row(842)+' .office-nav-item');await frame();
      await size('width',fields(841).children[0].bounds.width/12700);
      break;
    }
    case 'P136':return i===1?add(.5,.5):adjust(5,i?'x':'width');
    default:throw Error(code);
  }
}
