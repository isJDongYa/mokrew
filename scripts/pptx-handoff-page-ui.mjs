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
import {replaceSlideTextInput,enterSlideFormat,slideFormatInput,selectSlideText} from './check-pptx-text-input.mjs';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

export async function editPage(c,code,i,expected,driver){
  const {call,ui,evaluate,valueOf,waitForForm,mouseClick}=c;
  const {deck,canvas,field,ribbon,checkpoint,go,click,tool,tab,visible,frame,key,form,size,choose}=driver;
  const shape=id=>canvas+' [data-slide-shape="'+id+'"]';
  const apply=async()=>{await evaluate(ui(field)+'.requestSubmit()');await waitForForm()};
  const replace=async(id,text)=>{
    const item=shape(id),editor=item+' [data-slide-inline-editor]';
    await evaluate(ui(item)+'.focus({preventScroll:true})');await key('F2',113);await visible(editor);
    await replaceSlideTextInput(c,editor,text);
  };
  const notes=async()=>{
    await tab('视图');await tool('讲者备注');
    await visible(field+' textarea[aria-label="备注"]');await valueOf(field+' textarea[aria-label="备注"]',expected.notes);
    await apply();
  };
  if(code==='P062'||code==='P062Link'){
    if(!i){
      await go(expected.order[0]);await tab('开始');await tool('新建幻灯片选项');await choose('从文稿插入幻灯片');
      await c.waitForFolder(c.project);
      const row=c.pickerRow(join(c.project,'donor.pptx')),gallery='.office-slide-import-dialog[open]';
      await c.until(()=>evaluate('Boolean('+row+')'),'locate the second presentation');
      await evaluate(row+'.click();'+c.pickerButton('确认')+'.click()');
      await visible(gallery+' [data-import-slide-number="1"] .slide-surface');
      await valueOf(gallery+' select[aria-label="主题"]','source');
      await click(gallery+' button[aria-label="全选"]');
      assert.equal(await evaluate(ui(gallery)+'.querySelectorAll("[data-import-slide-number][aria-pressed=true]").length'),3);
      await click(gallery+' button[aria-label="插入"]:not(:disabled)');
    }else if(i===1){
      await go(expected.imported[0].id);await tab('开始');await tool('上移');
    }else{
      await go(expected.imported[1].id);await replace(6,expected.imported[1].title);
    }
    return;
  }
  if(code==='P089'){
    const handout=i===1,kind=handout?'handout':'notes';
    await go('256');await tab('视图');await tool(handout?'讲义母版':'备注母版');
    const target='.office-master-paper[data-master-canvas="'+kind+'"] .office-master-placeholder[data-placeholder-type="'+(handout?'dt':'ftr')+'"]';
    await click(target);await tool('移动占位符');
    await form(i?'左（pt）':'宽（pt）',['245','300','55'][i]);await tool('关闭母版视图');
    return;
  }
  if(code==='P087'){
    await go(i===1?'261':'256');
    if(!i){
      await tab('设计');await tool('自定义主题');
      const input=field+' input[type=color]';await visible(input);
      await valueOf(input,'#73412e');await apply();
    }else if(i===1){
      await tab('开始');await tool('版式');await click('.office-slide-layout-picker [data-layout-part="ppt/slideLayouts/slideLayout12.xml"]');
      const live=await checkpoint();assert.equal(live.masters[5],expected.masters[5]);
      await tab('设计');await tool('设置背景格式');
      const chooser='.office-slide-background-picker',color=chooser+' input[aria-label="背景颜色"]';
      await visible(color);await valueOf(color,'#b9d4e3');
      await evaluate(ui(color)+'.dispatchEvent(new Event("input",{bubbles:true}))');
      await click(chooser+' button[aria-label="应用背景"]');
    }else{
      await tab('视图');await tool('幻灯片母版');
      const row='.office-master-nav [data-master-part='+JSON.stringify((await deck()).masters[0].partPath)+']';
      await click(row);await visible(row+'[aria-current=page]');
      await tool('母版字体方案');await form('标题西文字体','Cambria');await tool('关闭母版视图');
    }
    return;
  }
  if(code==='P100'){
    await go('256');
    if(i===1){
      await tab('开始');await evaluate(ui(shape(4))+'.focus({preventScroll:true})');await key('F2',113);
      const editor=shape(4)+' [data-slide-inline-editor]';await visible(editor);
      await evaluate(selectSlideText(ui(editor),0,6));await frame();
      assert.equal(await evaluate('getSelection().toString()'),'Intake');
      await enterSlideFormat(c,slideFormatInput('字体'),'Times New Roman');
      await c.until(async()=> (await deck()).slides[0].elements.find(e=>e.id==='4').textBody.paragraphs[0].runs[0].fontFamily==='Times New Roman','format the selected word');
      await key('Escape',27);
    }else{
      await tab('视图');await tool('幻灯片母版');
      const row='.office-master-nav [data-master-part='+JSON.stringify((await deck()).masters[0].partPath)+']';
      await click(row);await visible(row+'[aria-current=page]');await frame();
      await tool('母版字体方案');await form('标题西文字体',expected.fonts[0].majorLatin);await tool('关闭母版视图');
    }
    return;
  }
  if(code==='P102'){
    await go(i===1?'258':'256');await tab('设计');
    if(!i){
      const image=(await deck()).slides[1].background.fill;
      const path=join(c.project,'slide-background.png');
      writeFileSync(path,await driver.resource(image.resourceId),{flag:'wx'});
      await tool('图片填充');await c.until(()=>evaluate('Boolean('+c.pickerAddress+')'),'image picker');
      await evaluate('(()=>{const a='+c.pickerAddress+';a.value='+JSON.stringify(c.project)+';a.form.requestSubmit()})()');
      await c.waitForFolder(c.project);
      const row=c.pickerRow(path);await c.until(()=>evaluate('Boolean('+row+')'),'replacement texture in picker');
      await evaluate(row+'.click();'+c.pickerButton('确认')+'.click()');
      await c.until(()=>evaluate('!'+c.pathPicker),'image applied');
    }else if(i===1){
      await tool('图案填充');await visible(field+' [aria-label="前景色"]');
      await valueOf(field+' [aria-label="前景色"]','#74395a');await apply();
    }else{
      await tool('调整纹理平铺');
      for(const [label,v] of [['水平比例（%）','85'],['垂直比例（%）','75'],['水平偏移（pt）','1'],['垂直偏移（pt）','2']]){
        const input=field+' [aria-label="'+label+'"]';await visible(input);await valueOf(input,v);
      }
      await apply();
    }
    return;
  }
  if(code==='P107'){
    await go('256');
    if(!i){
      await tab('插入');await tool('文本框');
      await visible('.document-body[data-slide-draw-tool="textBox"]');
      const g=pptxGuideDesktopDriver(c),r=await g.box(canvas);
      const at=f=>({x:r.left+r.width*f,y:r.top+r.height*f});
      await g.mouse('mousePressed',at(.25));await g.mouse('mouseMoved',at(.5));await g.mouse('mouseReleased',at(.5));
      const editor=canvas+' [data-slide-text-placement] [data-slide-inline-editor]';await visible(editor);
      await replaceSlideTextInput(c,editor,'M-P107-A');
    }else if(i===1){
      await tab('开始');await tool('新建幻灯片');
    }else await replace(expected.boxes[0][0][0],'M-P107-C Ready');
    return;
  }
  if(code==='P049'){
    await go(i===1?'257':'256');
    if(i===1){
      const cell=canvas+' td[data-slide-cell="5:cell:1:0"]';
      const glyph=cell+' [data-slide-text-offset="0"]';
      await visible(glyph);assert.equal(await evaluate(ui(glyph)+'.textContent'),'North Pier');
      await mouseClick(glyph);await visible(cell+'[data-slide-inline-editor]');
      await replaceSlideTextInput(c,cell,expected.table[1][0]);
    }else{
      await click(shape(3));
      const axis=i?'y':'x';
      await size(axis,expected.bounds[axis]/12700);
    }
    return;
  }
  if(code==='P056'){
    await go('256');
    if(i===1){await click(shape(5));await size('x',270);return}
    const {guideRibbon}=pptxGuideDesktopDriver(c);
    await tab('视图');await click(await guideRibbon('设置参考线位置'));
    await choose(i?'水平 · 96.125 pt':'垂直 · 144 pt');
    await form('位置（pt）',i?'108':'270');
    return;
  }
  if(code==='P057'){
    if(!i){
      await go('256');await click(shape(4));await tab('绘图工具');await tool('单击跳转到幻灯片');
      await visible(field+' select');await valueOf(field+' select','257');await apply();
      const live=await checkpoint();assert.equal(live.target,'257');assert.deepEqual(live.order,['256','257','258']);
      await go('257');await tab('开始');await tool('下移');
    }else{
      await go(i===1?'257':'256');await replace(i===1?2:4,i===1?expected.title:expected.caption);
    }
    return;
  }
  if(code==='P060'){
    await go('256');
    if(i===1){await notes();return}
    await click('.office-nav button[aria-label="大纲"]');
    const line='.office-nav .office-slide-outline [data-slide-id="256"]';
    await visible(line);await click(line);await replace(2,expected.heading);
    await c.until(()=>evaluate(ui(line)+'?.textContent.includes('+JSON.stringify(expected.heading)+')'),'changed title in the native outline');
    return;
  }
  if(code==='P088'){
    await go(i===1?'257':'256');
    if(!i){await tab('开始');await tool('下移')}
    else await replace(2,expected.titles[i===1?1:0]);
    return;
  }
  if(code==='P103'){
    await go(i===2?'257':'256');
    if(i===1){await notes();return}
    await tab('插入');await tool('幻灯片页码');
    return;
  }
  if(code==='P120'){
    await go('259');
    if(i===1){
      const pane='.office-slide-selection-list';
      await tab('视图');
      if(!await evaluate('Boolean('+ui(pane)+')'))await tool('选择窗格');
      const row=id=>pane+' [data-slide-object="'+id+'"]';
      if(!await evaluate(ui(row(4))+'?.getClientRects().length'))await click(row(7)+' .office-slide-object-disclosure');
      await click(row(4)+' .office-nav-item');await frame();
      await size('x',expected.members[0][1].x/12700);
    }else{
      await tab('视图');await tool('幻灯片母版');
      const row='.office-master-nav [data-master-part='+JSON.stringify((await deck()).masters[2].partPath)+']';
      await click(row);await visible(row+'[aria-current=page]');await frame();
      await tool('母版字体方案');await form('标题西文字体',expected.fonts[2].majorLatin);
      await tool('关闭母版视图');
    }
    return;
  }
  assert.fail('unregistered page operation '+code);
}
