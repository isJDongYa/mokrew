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
// Only drive mounted controls. The independent native-edit script supplies the
// target boxes and colors, then verifies each physical file and reopened AST.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {pair} from './pptx-handoff-shapes.mjs';
import {penInput} from './pptx-handoff-canvas.mjs';

async function replaceVector(c,{tool,deck,resource}){
  const slide=(await deck()).slides.find(s=>s.id==='257');
  const icon=slide.elements.find(e=>e.id==='9');
  const bytes=await resource(icon.pictureSources.vector.resourceId);
  assert.match(bytes.toString('utf8'),/width="224" height="160"/u);
  return choosePicture(c,tool,'替换矢量图形','Other icon.svg',bytes);
}

async function drawInk(c,i,{canvas,tab,tool,frame,visible,click}){
  const {call,evaluate,ui,valueOf}=c;
  await tab('审阅');await tool('画笔');await tool('墨迹颜色和宽度');
  const settings='.office-slide-ink-settings';
  await visible(settings);
  await valueOf(settings+' input[type=color]','#d54d28');
  await valueOf(settings+' input[type=number]','3');
  await click(settings+' button[type=submit]');await frame();
  const rect=await evaluate(ui(canvas)+'.getBoundingClientRect().toJSON()');
  const points=penInput(i).map(([x,y,force])=>({x:rect.left+rect.width*x,y:rect.top+rect.height*y,force}));
  const send=(type,p)=>call('Input.dispatchMouseEvent',{type,...p,pointerType:'pen',button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:1});
  for(const [j,p] of points.entries()){
    await send(j?'mouseMoved':'mousePressed',p);await frame();
  }
  const preview=canvas+' .office-slide-ink-layer [data-live-ink][data-slide-pressure-ink]';
  await visible(preview);
  assert.equal(await evaluate(ui(preview)+'.getAttribute("fill").toUpperCase()'),'#D54D28');
  assert.equal(await evaluate('('+ui(preview)+'.getAttribute("d").match(/A/g)??[]).length'),6);
  await send('mouseReleased',{...points[2],force:0});
}

async function choosePicture(c,tool,label,name,bytes){
  const {project,until,evaluate}=c;
  const path=join(project,name);writeFileSync(path,bytes,{flag:'wx'});
  await tool(label);await until(()=>evaluate('Boolean('+c.pickerAddress+')'),'picture picker');
  await evaluate('(()=>{const a='+c.pickerAddress+';a.value='+JSON.stringify(project)+';a.form.requestSubmit()})()');
  await c.waitForFolder(project);
  const row=c.pickerRow(path);
  await until(()=>evaluate('Boolean('+row+')'),'replacement picture in project');
  await evaluate(row+'.click();'+c.pickerButton('确认')+'.click()');
  await until(()=>evaluate('!'+c.pathPicker),'picker closed');
}

async function donor(c){
  const {createPptxDocumentSession}=await import(pathToFileURL(join(c.tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const file=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx','pptx-23-picture-editing-and-shared-assets.pptx');
  const session=createPptxDocumentSession(file,readFileSync(file));
  try{return Buffer.from(session.readPreviewResource('ppt/media/image5.png').bytes)}
  finally{session.close()}
}

export async function editContent(c,code,i,target,driver){
  const {ui,evaluate,valueOf,waitForForm}=c;
  const {canvas,field,ribbon,go,click,tool,tab,visible,frame,size}=driver;
  const [a,b]=pair(code);
  const second=i===1;
  const item=second?target.b:target.a;
  const {slideId,shapeId}=second?b:a;
  const shape=id=>canvas+' [data-slide-shape="'+id+'"]';
  const submit=async (name,entries)=>{
    await tool(name);await visible(field);
    for(const [label,value] of Object.entries(entries)){
      const input=field+' [aria-label='+JSON.stringify(label)+']';
      await visible(input);await valueOf(input,String(value));
    }
    await evaluate(ui(field)+'.requestSubmit()');await waitForForm();
  };
  await go(slideId);
  if(code==='P113'&&!second)return drawInk(c,i,driver);
  if(code==='P118'&&second){
    const pane='.office-slide-selection-list';
    await tab('视图');
    if(!await evaluate('Boolean('+ui(pane)+')'))await tool('选择窗格');
    const row=id=>pane+' [data-slide-object="'+id+'"]';
    const page=(await driver.deck()).slides.find(s=>s.id===slideId);
    const group=page.elements.find(e=>e.children?.some(o=>o.id===shapeId));
    assert.ok(group);
    if(!await evaluate(ui(row(shapeId))+'?.getClientRects().length'))await click(row(group.id)+' .office-slide-object-disclosure');
    await click(row(shapeId)+' .office-nav-item');
  }else await click(shape(shapeId));
  await frame();
  if(code==='P118'&&!i){
    await click(ribbon+' [data-office-tab="shape"]');
    await tool('形状填充选项');
    const panel='.office-slide-color-popover';await visible(panel);
    await valueOf(panel+' input[aria-label="透明度（%）"]','35');
    await valueOf(panel+' input[aria-label="自定义颜色"]','#b94f41');
    return;
  }
  if((['P073','P081','P118'].includes(code)&&i===2)||(['P113','P114'].includes(code)&&second))return size('x',item.box.x/12700);
  if(code==='P072'&&!second){
    const property=i?'y':'width';
    return size(property,item.box[property]/12700);
  }
  if(code==='P081'&&!i){
    await evaluate(ui(shape(b.shapeId))+'.dispatchEvent(new MouseEvent("click",{bubbles:true,shiftKey:true}))');await frame();
    await tab('图片工具');return submit('相同宽度',{'宽度（pt）':200});
  }
  await tab('图片工具');
  if(['P051','P081'].includes(code)&&second)return choosePicture(c,tool,'替换图片','Replacement.png',await donor(c));
  if(['P071','P125'].includes(code)&&second)return submit('自定义单色',{'单色':'#1b6778'});
  switch(code){
    case 'P051':case 'P072':case 'P125':
      return submit('裁剪',Object.fromEntries(Object.entries({left:'左',top:'上',right:'右',bottom:'下'})
        .map(([k,label])=>[label+' (%)',item.crop?.[k]??0])));
    case 'P071':return i?submit('图片对比度',{'对比度 (%)':19}):submit('图片亮度',{'亮度 (%)':23});
    case 'P073':return second?replaceVector(c,driver):submit('图标填充',{'填充颜色':'#224466'});
    case 'P082':return second
      ?submit('图片倒影',{'半径（pt）':2,'距离（pt）':12,'不透明度 (%)':79,'倒影范围 (%)':40})
      :submit('图片辉光',{'半径（pt）':8,'不透明度 (%)':i?84:72,'效果颜色':'#0f4a7d'});
    case 'P114':return submit('图片边框',{'边框颜色':'#7d8536','边框宽度（pt）':i?3:2});
    case 'P118':return submit('图片阴影',{'距离（pt）':17,'半径（pt）':8,'方向（°）':75,'不透明度 (%)':81,'效果颜色':'#172b41'});
    default:assert.fail(code);
  }
}
