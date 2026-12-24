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
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {tableDriver} from './check-pptx-table-menu-desktop.mjs';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

export const homeSearchFixtures=['pptx-12-native-text-search.pptx'];
const form='.form-popover form';
const shape=id=>'.document-body .slide-surface:not([hidden]) [data-slide-shape="'+id+'"]';
const save=(context,name,data)=>{
  if(!context.savedChecklistSamples)return;
  mkdirSync(context.savedChecklistSamples,{recursive:true});
  writeFileSync(join(context.savedChecklistSamples,name+'.json'),JSON.stringify(data,null,2));
};
export async function checkPptxHomeSearchDesktop(context) {
  const {hit,mouseClick,evaluate,ui,until,shot,project,waitForForm,passed}=context;
  const file=homeSearchFixtures[0];
  const source=readFileSync(join(project,file));
  const {tab,tool,wait,status,nextFrame,cancel}=await tableDriver(context,'homeSearch',file,1,x=>x);
  const before=await status();
  await tab('开始');
  await tool('查找');
  await wait(form,'search in whole deck');
  await evaluate(`(()=>{const form=${ui(form)};form.querySelector('input').value='calibration';
    form.querySelector('select').value='all';form.requestSubmit()})()`);
  const first='[role=menuitem][aria-label="Station summary"]';
  await wait(first,'first search result');
  await mouseClick(first);
  const sequence=[];
  const read=async()=>evaluate(`(()=>{
    const f=document.activeElement,range=getSelection();
    return {page:Number(f.closest('[data-document-page]')?.dataset.documentPage),match:range.toString(),
      fragment:range.anchorNode?.textContent?.slice(0,34),offset:range.anchorOffset};
  })()`);
  for(const [i,page] of [1,16,16,18,1].entries()) {
    if(i) {
      await tab('开始');
      await tool('查找下一个');
    }
    const found=await until(async()=>{
      const state=await read();
      return state.page===page&&state.match.toLowerCase()==='calibration'&&JSON.stringify(sequence.at(-1))!==JSON.stringify(state)&&state;
    },'reach search result '+(i+1)+' on slide '+page);
    sequence.push(found);
    await shot('pptx-home-search-'+i);
  }
  assert.deepEqual(sequence[0],sequence.at(-1));
  assert.notDeepEqual(sequence[1],sequence[2]);
  await tab('开始');
  await tool('替换');
  await wait(form,'replace current occurrence or all');
  const scopes=await evaluate(`Array.from(${ui(form)}.querySelectorAll('option'),o=>o.value)`);
  assert.deepEqual(scopes,['current','all']);
  await cancel();
  await waitForForm();
  await nextFrame();
  assert.equal((await status()).revision,before.revision);
  assert.deepEqual(readFileSync(join(project,file)),source);
  save(context,'homeSearch',{file,sequence,scopes});
  passed('U-C47','U-C48');
}

export const homeSelectFixtures=['pptx-55-audio-video-captions.pptx'];
export async function checkPptxHomeSelectDesktop(context) {
  const {hit,call,mouseClick,evaluate,ui,until,shot,project,passed}=context;
  const file=homeSelectFixtures[0],source=readFileSync(join(project,file));
  const {tab,tool,wait,status,nextFrame,cancel}=await tableDriver(context,'homeSelect',file,1,x=>x);
  const before=await status();
  const menu=async label=>{
    await tab('开始');
    await tool('选择');
    const item='[role=menuitem][aria-label="'+label+'"]';
    await wait(item,'open home selection menu');
    await mouseClick(item);
    await nextFrame();
  };
  const list='.office-properties:not([hidden]) .office-slide-selection-list ';
  const item=id=>list+'[data-slide-object="'+id+'"] .office-nav-item';
  const selected=id=>wait(shape(id)+'.office-active-object','select object '+id);
  await menu('选择音频');
  await selected(91);
  await shot('pptx-home-audio');
  await menu('选择窗格');
  await wait(item(91)+'[aria-pressed="true"]','select matching audio row');
  await hit('select title on canvas',shape(2));
  await wait(item(2)+'[aria-pressed="true"]','canvas to list');
  await mouseClick(item(91));
  await selected(91);
  await shot('pptx-home-selection-pane');
  await mouseClick(item(2));
  await selected(2);
  await hit('activate selected title',shape(2));
  await evaluate(ui(shape(2))+".focus({preventScroll:true})");
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
  const editor='[data-slide-inline-editor]';
  await wait(editor,'enter title edit');
  await cancel();
  await until(()=>evaluate('!'+ui(editor)),'leave the active inline cursor');
  await menu('鼠标选择模式');
  await selected(2);
  assert(await evaluate(ui(shape(2))+'===document.activeElement'));
  assert.equal((await status()).revision,before.revision);
  assert.deepEqual(readFileSync(join(project,file)),source);
  save(context,'homeSelect',{file,selection:[91,2,91,2],titleEditor:true,pointer:true});
  passed('U-C50','U-C51','U-C52');
}

export const homeFormatFixtures=['pptx-07-tables-and-charts.pptx'];
const titleState=elements=>{
  const title=elements.find(e=>e.id==='2');
  const {text,paragraphs,properties}=title.textBody;
  const {alignment,level=0,bullet,lineSpacing,spaceBefore,spaceAfter,fontAlignment,runs}=paragraphs[0];
  const {fontSize,bold,italic,underline,strike,baseline,highlight,color,textPaint,textEffects}=runs[0];
  return {text,bounds:title.bounds,alignment,level,bullet,lineSpacing,spaceBefore,spaceAfter,fontAlignment,
    fontSize,bold,italic,underline,strike,baseline,highlight,color,textPaint,textEffects,vertical:properties.vertical};
};
async function titleDriver(context,name) {
  const {hit,evaluate,ui}=context;
  const driver=await tableDriver(context,name,homeFormatFixtures[0],1,titleState);
  await hit('select editable title',shape(2));
  await driver.tab('开始');
  const ink=()=>evaluate(`(()=>{
    const node=${ui(shape(2)+' [data-slide-text-offset="0"]')},line=node.closest('[data-slide-paragraph]');
    const css=getComputedStyle(node),paragraph=getComputedStyle(line),rect=node.getBoundingClientRect();
    return {width:rect.width,left:rect.left,weight:css.fontWeight,italic:css.fontStyle,decoration:css.textDecorationLine,
      color:css.color,highlight:css.backgroundColor,baseline:css.verticalAlign,size:parseFloat(css.fontSize),
      alignment:paragraph.textAlign,last:paragraph.textAlignLast,spacing:paragraph.lineHeight};
  })()`);
  const step=async(code,label,verify,action)=>{
    const original=await ink();
    await driver.commit(code,action??(()=>driver.tool(label)),async(before,after)=>{
      assert.deepEqual(before.bounds,after.bounds);
      assert.equal(before.text,after.text);
      const now=await ink();
      await verify(before,after,now,original);
      return {before,after,now,original};
    });
  };
  return {...driver,ink,step};
}
export async function checkPptxHomeCharactersDesktop(context) {
  const {evaluate,ui}=context;
  const {step,finish}=await titleDriver(context,'homeCharacters');
  for(const [code,label,key,value] of [['C04','加粗','bold',false],['C05','斜体','italic',true],
    ['C06','下划线','underline','single'],['C07','删除线','strike','sngStrike']]) {
    await step(code,label,(_,after,now)=>{
      assert.equal(after[key],value);
      if(key==='bold')assert(+now.weight<600);
      else if(key==='italic')assert.equal(now.italic,'italic');
      else assert(now.decoration.includes(key==='underline'?'underline':'line-through'));
    });
    const button='.document-ribbon:not([hidden]) button[aria-label="'+label+'"]';
    assert.equal(await evaluate(ui(button)+'.getAttribute("aria-pressed")'),String(Boolean(value)));
  }
  for(const [code,label,mul] of [['C09','增大字号',1],['C10','减小字号',-1]])await step(code,label,(before,after,now,old)=>{
    assert((after.fontSize-before.fontSize)*mul>0);
    assert((now.width-old.width)*mul>0);
  });
  for(const [label,offset] of [['上标',30],['下标',-25],['下标',0]])await step('C21-'+offset,label,(_,after,now)=>{
    assert.equal(after.baseline??0,offset);
    assert.equal(now.baseline,offset?offset+'%':'baseline');
  });
  await finish(['U-C04','U-C05','U-C06','U-C07','U-C09','U-C10','U-C21']);
}

export async function checkPptxHomeParagraphsDesktop(context) {
  const {step,tool,wait,finish}=await titleDriver(context,'homeParagraphs');
  for(const [code,label,kind] of [['C13','切换项目符号','character'],['C14','切换编号','number']]) {
    await step(code,label,(_,after)=>assert.equal(after.bullet.kind,kind));
  }
  await step('C15','增加缩进',(before,after)=>assert.equal(after.level,before.level+1));
  await step('C26','减少缩进',(before,after)=>assert.equal(after.level,before.level-1));
  for(const [code,label,align] of [['C16','居中','center'],['C17','右对齐','right'],['C18','两端对齐','justify'],['C19','分散对齐','distributed']]) {
    await step(code,label,(_,after,now,old)=>{
      assert.equal(after.alignment,align);
      assert.equal(now.alignment,align==='distributed'?'justify':align);
      if(align==='center'||align==='right')assert(now.left>old.left);
      if(align==='distributed')assert(now.last==='justify'&&now.width>old.width);
    });
  }
  await finish(['U-C13','U-C14','U-C15','U-C16','U-C17','U-C18','U-C19']);
}

export const homeFontFixtures=['pptx-54-theme-gallery-and-font-replacement.pptx'];
export async function checkPptxHomeFontsDesktop(context) {
  const {tree,project,evaluate,ui,waitForForm}=context;
  const {unzipSync,zipSync}=await import('fflate');
  const {pathToFileURL}=await import('node:url');
  const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const file=homeFontFixtures[0],path=join(project,file);
  const d=createPptxDocumentSession(file,readFileSync(path));
  let chart;
  try {
    const slideId=d.ast().presentation.slides[1].id;
    d.apply({kind:'presentation.setSlideLayout',slideId,layoutPartPath:'ppt/slideLayouts/slideLayout12.xml'});
    d.apply({kind:'presentation.addChart',slideId,shapeId:'9001',name:'Staff',chartType:'bar',
      series:[{name:'Readings',categories:['Mon','Tue'],values:[3,4]}],title:'Weekdays',
      bounds:{x:1700000,y:1800000,width:4500000,height:2400000}});
    chart=d.ast().presentation.slides[1].elements.find(x=>x.id==='9001').partPath;
    const parts=unzipSync(d.serialize());
    // Independent chart character style for the fixture. The live user operation
    // and both save paths below use only the native editor.
    parts[chart]=Buffer.from(Buffer.from(parts[chart]).toString().replace('<a:r><a:t>Weekdays',
      '<a:r><a:rPr><a:latin typeface="Times New Roman"/></a:rPr><a:t>Weekdays'));
    writeFileSync(path,zipSync(parts));
  } finally {d.close()}
  const {tab,tool,wait,commit,finish}=await tableDriver(context,'homeFonts',file,1,
    items=>items.find(e=>e.id==='4').textBody.paragraphs[0].runs.map(({fontFamily,text})=>({fontFamily,text})));
  const {deck}=pptxGuideDesktopDriver(context);
  const read=async()=>{
    const presentation=await deck();
    return {masters:presentation.slides.slice(0,2).map(s=>s.master.partPath),
      direct:presentation.slides.slice(0,2).map(s=>s.elements.find(e=>e.id==='4').textBody.paragraphs[0].runs[0].fontFamily),
      themes:presentation.masters.map(m=>m.theme.fonts.minorLatin)};
  };
  const start=await read();
  assert.deepEqual(start.direct,['Arial','Aptos']);
  assert.deepEqual(start.themes,['Arial','Arial']);
  assert.equal(new Set(start.masters).size,2);
  const replace=async(label,to)=>{
    await tool(label);
    await wait(form,'change fonts');
    await evaluate(`(()=>{const f=${ui(form)},inputs=f.querySelectorAll('input');
      if(inputs.length===2)inputs[0].value='Arial';inputs[inputs.length-1].value=${JSON.stringify(to)};f.requestSubmit()})()`);
    await waitForForm();
  };
  await tab('开始');
  const missing='Missing QA Mokrew Typeface';
  await commit('C49-missing',()=>replace('替换字体',missing),async()=>{
    const observed=await read();
    assert.deepEqual(observed.direct,[missing,'Aptos']);
    assert.deepEqual(observed.themes,[missing,missing]);
    const fallback=await evaluate(`(()=>{
      const item=${ui(shape(4)+' [data-slide-text-offset="0"]')},range=document.createRange();
      range.selectNodeContents(item);
      const ctx=document.createElement('canvas').getContext('2d');
      const width=family=>{ctx.font='18px '+family;return ctx.measureText(item.textContent).width};
      return {width:range.getBoundingClientRect().width,text:item.textContent,font:getComputedStyle(item).fontFamily,
        widths:['serif','monospace'].map(family=>[width(family),width('"Missing QA Mokrew Typeface",'+family)])};
    })()`);
    assert(fallback.width>0&&fallback.text.includes('Intake'));
    assert(fallback.widths.every(([base,observed])=>base===observed));
    return {observed,fallback};
  },true);
  await tab('设计');
  await commit('C49-direct',()=>replace('替换全稿字体','Georgia'),async()=>{
    const observed=await read();
    assert.deepEqual(observed.direct,['Georgia','Aptos']);
    assert.deepEqual(observed.themes,['Georgia','Georgia']);
    return observed;
  });
  await tab('设计');
  await commit('E06-unify',()=>replace('统一字体','Verdana'),async()=>{
    const observed=await read();
    assert.deepEqual(observed.direct,['Verdana','Verdana']);
    assert.deepEqual(observed.themes,['Verdana','Verdana']);
    return observed;
  });
  await finish(['U-C49','U-E06'],{start,chart},(changed,before,after)=>{
    assert(changed.includes(chart));
    assert.match(Buffer.from(before[chart]).toString(),/typeface="Times New Roman"/);
    assert.match(Buffer.from(after[chart]).toString(),/typeface="Verdana"/);
    const themeRefs=archive=>Object.values(archive).flatMap(bytes=>Buffer.from(bytes).toString().match(/typeface="\+[^"]+"/gu)??[]).sort();
    assert(themeRefs(before).length>0);
    assert.deepEqual(themeRefs(before),themeRefs(after));
  });
  const reopened=await read();
  assert.deepEqual(reopened.direct,['Verdana','Verdana']);
  assert.deepEqual(reopened.themes,['Verdana','Verdana']);
}

async function fields(context,values) {
  const {evaluate,ui,waitForForm}=context;
  await evaluate(`(()=>{
    const f=${ui(form)};
    for(const [name,value] of Object.entries(${JSON.stringify(values)})){
      const input=f.querySelector('[aria-label="'+name+'"]');
      if(!input)throw new Error('Missing field '+name);
      input.value=value;
      input.dispatchEvent(new Event('change',{bubbles:true}));
    }
    f.requestSubmit();
  })()`);
  await waitForForm();
}
export async function checkPptxHomeSpacingDesktop(context) {
  const {mouseClick,evaluate,ui}=context;
  const {step,tool,wait,finish}=await titleDriver(context,'homeSpacing');
  const option=caption=>'[role=menuitem][aria-label="'+caption+'"]';
  const choose=async label=>{
    await tool('常用行距');
    await wait(option(label),'find preset '+label);
    await mouseClick(option(label));
  };
  for(const [i,n] of [1,1.5,2,2.5,3].entries()) {
    await step('C'+(41+i),'常用行距',async(_,after,now)=>{
      assert.deepEqual(after.lineSpacing,{kind:'percent',value:100*n});
      assert(Math.abs(parseFloat(now.spacing)/now.size-n)<.01,JSON.stringify(now));
    },()=>choose(n+' 倍'));
  }
  await step('C46','其他行距',(_,after,now)=>{
    assert.deepEqual(after.lineSpacing,{kind:'points',value:26.75});
    assert(Math.abs(parseFloat(now.spacing)/now.size-26.75/after.fontSize)<.01);
  },async()=>{
    await choose('其他行距…');
    await wait(form,'open custom spacing form');
    await fields(context,{'单位':'points','行距数值':'26.75'});
  });
  await step('C46-reset','常用行距',(_,after)=>assert.deepEqual(after.lineSpacing,{kind:'percent',value:150}),()=>choose('1.5 倍'));
  await finish(['U-C32','U-C41','U-C42','U-C43','U-C44','U-C45','U-C46']);
}
export async function checkPptxHomePaintDesktop(context) {
  const {mouseClick,ui,evaluate,waitForForm}=context;
  const {step,tool,wait,finish,tab}=await titleDriver(context,'homePaint');
  const main=label=>mouseClick('.document-ribbon:not([hidden]) input[aria-label="'+label+'"]');
  await step('C11','文字颜色',(_,after,now)=>{
    assert.equal(after.color,'#FF0000');
    assert.equal(now.color,'rgb(255, 0, 0)');
  },()=>main('文字颜色'));
  await step('C12','文字高亮',(_,after,now)=>{
    assert.equal(after.highlight,'#FFFF00');
    assert.equal(now.highlight,'rgb(255, 255, 0)');
  },()=>main('文字高亮'));
  await step('C23','无高亮',(before,after,now)=>{
    assert(!after.highlight);
    assert.equal(after.color,before.color);
    assert.equal(now.highlight,'rgba(0, 0, 0, 0)');
  },async()=>{
    await tool('文字高亮选项');
    await mouseClick('.office-slide-color-popover button[aria-label="无高亮"]');
  });
  await step('C22','文字颜色选项',(_,after)=>assert.equal(after.textPaint.scheme,'accent3'),async()=>{
    await tool('文字颜色选项');
    await mouseClick('.office-slide-color-popover [data-slide-color-swatch="theme:accent3"]');
  });
  await tab('绘图工具');
  await step('C08','文字阴影',async(_,after)=>{
    assert(after.textEffects.some(e=>e.type==='outerShdw'));
    await wait(shape(2)+' [data-slide-text-effects~="outerShdw"]','visible lower right shadow');
  },async()=>{
    await tool('文字阴影');
    await wait(form,'shadow form');
    await fields(context,{'效果颜色':'#932f78','模糊（pt）':'0.5','不透明度（%）':'100','距离（pt）':'9','方向（度）':'45'});
  });
  await finish(['U-C08','U-C11','U-C12','U-C22','U-C23']);
}

export const homeFlowFixtures=['pptx-45-native-text-flow-and-fit.pptx'];
async function prepareSession(context,file,prepare) {
  const {project,tree}=context;
  const {pathToFileURL}=await import('node:url');
  const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file),session=createPptxDocumentSession(path,readFileSync(path));
  try {
    prepare(session);
    writeFileSync(path,session.serialize());
  } finally {session.close()}
}
const select=label=>'.document-ribbon:not([hidden]) select[aria-label="'+label+'"]:not(:disabled)';
export async function checkPptxHomeDirectionDesktop(context) {
  const file=homeFlowFixtures[0];
  await prepareSession(context,file,d=>{
    const slideId=d.ast().presentation.slides[1].id;
    d.apply({kind:'presentation.setShapeText',slideId,shapeId:'8',paragraphs:['东A，北','西B。南'].map(text=>({runs:[{text,fontSize:17}]}))});
  });
  const {hit,ui,evaluate,waitForForm}=context;
  const {tab,tool,wait,commit,finish,cancel,status}=await tableDriver(context,'homeDirection',file,2,items=>{
    const e=items.find(k=>k.id==='8');return {text:e.text,bounds:e.bounds,properties:e.textBody.properties};
  });
  const box=shape(8)+' > .slide-text-box';
  const metrics=()=>evaluate(`(()=>{
    const box=${ui(box)},style=getComputedStyle(box);
    const glyphs=Array.from(box.querySelectorAll('.slide-text-paragraph'),p=>{
      const s=p.querySelector('[data-slide-text-offset]'),t=s.firstChild;
      return Array.from(t.textContent,(_,index)=>{
        const r=document.createRange();r.setStart(t,index);r.setEnd(t,index+1);const b=r.getBoundingClientRect();
        return [b.x+b.width/2,b.y+b.height/2];
      });
    });
    return {mode:style.writingMode,orientation:style.textOrientation,glyphs};
  })()`);
  await hit('select editable direction',shape(8));
  await tab('文本工具');
  const items=[['C35','east-asian-vertical','vertical-rl',1],['C36','mongolian-vertical','vertical-lr',1],
    ['C37','vertical','sideways-rl',1],['C38','vertical-270','sideways-lr',-1],
    ['C39','word-art-vertical','vertical-lr',1],['C34','horizontal','horizontal-tb',0]];
  for(const [code,value,mode,dy] of items){
    await tab('文本工具');
    await commit(code,()=>selectVisible(context,'文字方向',value),async(before,after)=>{
      assert.equal(after.properties.vertical??'horizontal',value);
      assert.deepEqual(after.bounds,before.bounds);assert.equal(after.text,before.text);
      const data=await metrics(),[a,b]=data.glyphs;
      assert.equal(data.mode,mode);
      if(dy){
        assert((a[1][1]-a[0][1])*dy>0);
        assert((a[0][0]-b[0][0])*(mode.endsWith('rl')?1:-1)>0);
      }else assert(a[1][0]>a[0][0]&&b[0][1]>a[0][1]);
      assert.equal(data.orientation,code==='C39'?'upright':'mixed');
      return data;
    });
  }
  const before=await status();
  await tab('文本工具');await tool('文本框边距');await wait(form,'text inset dialog');
  await evaluate(ui(form+' input')+'.value="7.2"');
  await cancel();await waitForForm();
  assert.equal((await status()).revision,before.revision);
  await finish(['U-C30','U-C34','U-C35','U-C36','U-C37','U-C38','U-C39','U-C40']);
}

async function selectVisible(context,label,value) {
  const {evaluate,ui,mouseClick,valueOf,until}=context;
  const field=select(label);
  const {mode,name}=await evaluate(`(()=>{
    const group=${ui(field)}.closest('.office-tool-group');
    return {mode:group.closest('[data-office-group]').dataset.officeGroup,name:group.getAttribute('aria-label')};
  })()`);
  if(mode==='compact')await mouseClick('.document-ribbon .office-group-trigger[aria-label="'+name+'"]');
  if(mode==='hidden'){
    await mouseClick('.document-ribbon button[aria-label="更多功能组"]:not([hidden])');
    await mouseClick('[role=menuitem][aria-label="'+name+'"]');
  }
  const active=mode==='inline'?field:field.replace('.document-ribbon:not([hidden])','.office-group-popup');
  await until(()=>evaluate('Boolean('+ui(active)+'?.getClientRects().length)'),'show '+label);
  await valueOf(active,value);
}
export async function checkPptxHomeBaselineDesktop(context) {
  const file=homeFlowFixtures[0];
  const {evaluate,ui,hit}=context;
  await prepareSession(context,file,d=>{
    d.apply({kind:'presentation.setShapeText',slideId:d.ast().presentation.slides[1].id,shapeId:'7',
      paragraphs:[0,1,2].map(i=>({runs:[{text:'Gate '+i+' ',fontSize:20},{text:'旁注',fontSize:9}]}))});
  });
  const {tab,tool,wait,commit,finish}=await tableDriver(context,'homeBaseline',file,2,items=>{
    const e=items.find(k=>k.id==='7');return {text:e.text,bounds:e.bounds,properties:e.textBody.properties,
      paragraphs:e.textBody.paragraphs.map(({fontAlignment,spaceBefore,spaceAfter})=>({fontAlignment,spaceBefore,spaceAfter}))};
  });
  await hit('select three paragraphs',shape(7));
  const positions=()=>evaluate(`Array.from(${ui(shape(7))}.querySelectorAll('[data-slide-paragraph]'),p=>{
      const run=Array.from(p.querySelectorAll('[data-slide-text-offset]'),e=>{
        const r=document.createRange();r.selectNodeContents(e);
        const b=r.getBoundingClientRect();
        return {y:b.top,h:b.height,align:getComputedStyle(e).verticalAlign};
      });
      return {run,before:getComputedStyle(p).marginBlockStart,after:getComputedStyle(p).marginBlockEnd};
    })`);
  const observed={};
  for(const [value,css]of [['t','top'],['ctr','middle'],['base','baseline'],['b','bottom']]){
    await tab('开始');
    await commit('C27-'+value,()=>selectVisible(context,'段落基线',value),async(before,after)=>{
      assert.deepEqual(before.bounds,after.bounds);
      assert(after.paragraphs.every(p=>p.fontAlignment===value));
      const pos=await positions();
      assert.equal(pos.length,3);
      assert(pos.every(line=>line.run.length===2&&line.run.every(r=>r.align===css)),JSON.stringify(pos));
      observed[value]=pos[0].run[1].y-pos[0].run[0].y;
      return pos;
    });
  }
  assert(observed.b>observed.t&&observed.ctr>observed.t,JSON.stringify(observed));
  await tab('开始');
  await commit('C28',async()=>{
    await tool('段前与段后');await wait(form,'space before and after');
    await fields(context,{'段前（pt）':3.5,'段后（pt）':6.5});
  },async(before,after)=>{
    assert(after.paragraphs.every(p=>p.spaceBefore.value===3.5&&p.spaceAfter.value===6.5));
    const pos=await positions();
    assert(pos.every(p=>parseFloat(p.before)>0&&parseFloat(p.after)>parseFloat(p.before)));
    return pos;
  });
  await finish(['U-C27','U-C28'],{observed});
}

export async function checkPptxHomeFlowDesktop(context) {
  const file=homeFlowFixtures[0];
  const {hit,evaluate,ui,waitForForm}=context;
  const {tab,tool,wait,cancel,status,commit,finish}=await tableDriver(context,'homeFlow',file,2,
    items=>items.filter(k=>['4','7','8'].includes(k.id)).map(k=>({id:k.id,bounds:k.bounds,text:k.text,properties:k.textBody.properties})));
  const box=id=>shape(id)+' > .slide-text-box';
  await hit('select text box',shape(8));
  const y=()=>evaluate(ui(box(8)+' [data-slide-text-offset]')+'.getBoundingClientRect().top');
  const top=await y();
  let last=top;
  for(const anchor of ['middle','bottom','top']) {
    await tab('文本工具');
    await commit('C29-'+anchor,()=>selectVisible(context,'文字垂直对齐',anchor),async(before,after)=>{
      assert.equal(after.at(-1).properties.anchor,anchor);
      assert.deepEqual(before.at(-1).bounds,after.at(-1).bounds);
      const pos=await y();
      assert(anchor==='top'?Math.abs(pos-top)<1:pos>last);
      last=pos;
      return {top,pos};
    });
  }
  await hit('select overflow case',shape(4));
  await tab('文本工具');
  await commit('C29-clipped',()=>selectVisible(context,'文字垂直对齐','bottom'),async(before,after)=>{
    assert.equal(after[0].properties.anchor,'bottom');
    await wait(shape(4)+' .slide-text-overflow:not([hidden])','retain overflow warning');
  });
  await hit('select column case',shape(7));
  await tab('文本工具');
  const before=await status();
  await tool('文本分栏');
  await wait(form,'custom column count');
  await cancel();await waitForForm();
  assert.equal((await status()).revision,before.revision);
  for(const count of [2,3,1]) {
    await tab('文本工具');
    await commit('C31-'+count,async()=>{
      await tool('文本分栏');await wait(form,'change columns');
      await fields(context,{'栏数':count,'栏距（pt）':12.5,'栏顺序':'ltr'});
    },async(before,after)=>{
      assert.equal(after[1].properties.columns??1,count);
      assert.deepEqual(before[1].bounds,after[1].bounds);
      assert.equal(after[1].text,before[1].text);
      const state=await evaluate(`(()=>{
        const b=${ui(box(7))};
        return {columns:getComputedStyle(b).columnCount,gap:getComputedStyle(b).columnGap,
          x:Array.from(b.querySelectorAll('.slide-text-paragraph'),p=>p.getBoundingClientRect().left)};
      })()`);
      assert.equal(state.columns,count===1?'auto':String(count));
      if(count>1)assert(new Set(state.x).size>1&&parseFloat(state.gap)>1);
      return state;
    });
  }
  await finish(['U-C29','U-C31']);
}

export const homeConvertFixtures=['pptx-72-native-list-and-picture-to-smartart.pptx'];
export async function checkPptxHomeConvertDesktop(context) {
  const file=homeConvertFixtures[0];
  const labels=['Region','Branch','Gauge'];
  await prepareSession(context,file,d=>{
    const slideId=d.ast().presentation.slides[0].id;
    d.apply({kind:'presentation.setShapeText',slideId,shapeId:'71',paragraphs:labels.map((text,level)=>({level,runs:[{text}]}))});
  });
  const {hit,mouseClick}=context;
  const {tab,tool,wait,commit,finish,current}=await tableDriver(context,'homeConvert',file,1,items=>{
    const e=items.find(k=>k.id==='71'),d=e.diagram;
    if(!d)return {paragraphs:e.textBody.paragraphs.map(({level=0,text})=>({level,text}))};
    return {editable:d.nodes.filter(n=>n.editable).map(n=>({id:n.id,drawingIds:n.drawingIds,text:n.text})),
      hierarchy:!!d.hierarchy,links:d.connections.map(c=>[c.sourceId,c.destinationId])};
  });
  await hit('select the nested list',shape(71));
  await tab('文本工具');
  await commit('C33-create',()=>tool('转换为智能图形'),async(before,after)=>{
    assert.deepEqual(before.paragraphs,labels.map((text,level)=>({level,text})));
    assert.equal(after.hierarchy,true);
    assert.deepEqual(after.editable.map(n=>n.text),labels);
    const [a,b,c]=after.editable;
    for(const [p,q] of [[a,b],[b,c]])assert(after.links.some(([f,t])=>f===p.id&&t===q.id));
    assert(after.editable.every(n=>n.drawingIds.length));
    return after;
  });
  const id=(await current()).editable[2].id;
  const marker='.document-body .slide-surface:not([hidden]) button[data-slide-diagram-node='+JSON.stringify(id)+']';
  const pane='.office-properties:not([hidden]) .office-slide-diagram-pane ';
  const field=pane+'input[aria-label="节点文字"]';
  await mouseClick(marker);await tab('图示设计');
  await tool('图示文本窗格');await wait(field,'show the selected nested label');
  await commit('C33-edit',async()=>{
    await mouseClick(field);
    await context.evaluate(context.ui(field)+'.select()');
    await context.call('Input.insertText',{text:'Gauge B'});
    await mouseClick(pane+'button[aria-label="应用节点文字"]:not(:disabled)');
  },async(before,after)=>{
    assert.deepEqual(after.links,before.links);
    assert.deepEqual(after.editable.map(n=>n.text),['Region','Branch','Gauge B']);
  });
  await finish(['U-C33'],{},changed=>{
    assert(changed.some(p=>p.startsWith('ppt/diagrams/')&&p.endsWith('-data.xml')));
    assert(changed.some(p=>p.startsWith('ppt/diagrams/')&&p.endsWith('-drawing.xml')));
    assert(!changed.includes('ppt/slides/slide2.xml'));
  });
}
export const homeListFixtures=["pptx-22-paragraph-properties-and-lists.pptx","pptx-23-picture-editing-and-shared-assets.pptx"];
export async function checkPptxHomeLinesDesktop(context) {
  const file=homeListFixtures[0];
  await prepareSession(context,file,d=>{
    const slideId=d.ast().presentation.slides[0].id;
    const long='Read the loaded manifest before allowing a new vehicle to enter the main section of the loading bay. '+
      'Wait for all three indicators to turn green before the driver starts unloading.';
    d.apply({kind:'presentation.setShapeText',slideId,shapeId:'4',paragraphs:[long,'A second short line.'].map((text,index)=>({
      lineSpacing:{kind:'percent',value:index?140:110},spaceAfter:{kind:'points',value:6},runs:[{text,fontSize:16}]}))});
  });
  const {hit,evaluate,ui,mouseClick}=context;
  const {tab,tool,wait,commit,finish}=await tableDriver(context,'homeLines',file,1,items=>{
    const e=items.find(k=>k.id==='4');return {text:e.text,bounds:e.bounds,paragraphs:e.textBody.paragraphs.map(
      ({spaceAfter,alignment,lineSpacing})=>({spaceAfter,alignment,lineSpacing}))};
  });
  await hit('select text with multiple lines',shape(4));await tab('开始');
  const metrics=()=>evaluate(`Array.from(${ui(shape(4))}.querySelectorAll('[data-slide-paragraph]'),p=>{
    const node=p.querySelector('[data-slide-text-offset]'),range=document.createRange();range.selectNodeContents(node);
    const css=getComputedStyle(node);
    return {width:p.getBoundingClientRect().width,size:parseFloat(css.fontSize),line:getComputedStyle(p).lineHeight,
      rects:Array.from(range.getClientRects(),r=>[r.x,r.y,r.width]).filter(([x])=>x<p.getBoundingClientRect().right-1),gap:getComputedStyle(p).marginBlockEnd};
  })`);
  await commit('C18-long',()=>tool('两端对齐'),async(before,after)=>{
    assert(after.paragraphs.every(p=>p.alignment==='justify'));
    const data=await metrics(),p=data[0];
    assert(p.rects.length>2);
    assert(p.rects.slice(0,-1).every(([,y,width])=>Math.abs(width-p.width)<2),JSON.stringify(p));
    assert(p.rects.at(-1)[2]<p.width-4);
    assert(Math.abs(p.rects.at(-1)[0]-p.rects[0][0])<1);
    return data;
  });
  const original=await metrics();assert.notEqual(original[0].line,original[1].line);
  for(const [i,n] of [1,1.5,2,2.5,3].entries()){
    await tab('开始');
    await commit('C'+(41+i)+'-lines',async()=>{
      await tool('常用行距');
      const item='[role=menuitem][aria-label="'+n+' 倍"]';
      await wait(item,'choose '+n+' line spacing');await mouseClick(item);
    },async(before,after)=>{
      assert.deepEqual(after.bounds,before.bounds);
      assert(after.paragraphs.every(p=>p.lineSpacing.value===n*100&&p.spaceAfter.value===6));
      const data=await metrics(),p=data[0],dy=p.rects[1][1]-p.rects[0][1];
      assert(Math.abs(dy-p.size*n)<1.2,JSON.stringify(p));
      assert.equal(data[0].line,data[1].line);
      assert.equal(p.gap,original[0].gap);
      const overflow=await evaluate('Boolean('+ui(shape(4)+' .slide-text-overflow:not([hidden])')+')');
      return {n,data,overflow};
    });
  }
  await finish(['U-C18','U-C32','U-C41','U-C42','U-C43','U-C44','U-C45'],{original});
}

async function listDriver(context,name){
  const {hit,call,mouseClick,evaluate,ui}=context;
  const {selectSlideText,slideTextEditor,commitSlideText}=await import('./check-pptx-text-input.mjs');
  const body=shape(6);
  const driver=await tableDriver(context,name,homeListFixtures[0],1,items=>items.find(e=>e.id==='6').textBody.paragraphs
    .map(({text,level=0,bullet,marginLeft,indent,spaceBefore})=>({text,level,bullet,marginLeft,indent,spaceBefore})));
  const {tab,wait,tool,nextFrame}=driver;
  const key=async (key,code,modifiers=0)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code,modifiers});
  };
  const inline=async (start,end=start)=>{
    await mouseClick(body);await key('F2',113);
    await wait(slideTextEditor,'edit a list');
    await evaluate(selectSlideText(ui(slideTextEditor),start,end));
    await nextFrame();
  };
  const rows=()=>evaluate(`Array.from(${ui(body)}.querySelectorAll('[data-slide-paragraph]'),p=>{
    const bullet=p.querySelector('.slide-paragraph-marker'),run=p.querySelector('[data-slide-text-offset]');
    const img=bullet?.querySelector('img');
    const box=bullet?.getBoundingClientRect();
    const text=run?.getBoundingClientRect();
    return {label:bullet?.textContent,start:box?.x,left:text?.x,y:text?.y,gap:text?.x-box?.right,loaded:img?.naturalWidth};
  })`);
  const menu=async(label,item)=>{
    const option='[role=menuitem][aria-label="'+item+'"]';
    await tab('开始');await tool(label);await wait(option,'find '+item);
    if (item==='◆'||item==='1) 2) 3)') {
      await driver.move(option);
      assert.deepEqual(await evaluate('Array.from('+ui('.slide-bullet-preview')+'.children,c=>c.textContent)'),
        item==='◆'?['◆','◆','◆']:['1)','2)','3)']);
    }
    await evaluate(ui(option)+'.scrollIntoView({block:"nearest"})');await nextFrame();
    await mouseClick(option);
  };
  await hit('select release order',body);await tab('开始');
  return {...driver,rows,inline,key,menu,commitInline:()=>commitSlideText(context)};
}

export async function checkPptxHomeListDesktop(context) {
  const {evaluate,ui,until,project}=context;
  const {unzipSync}=await import('fflate');
  const bitmap=unzipSync(readFileSync(join(project,homeListFixtures[1])))['ppt/media/image.png'];
  const bitmapPath=join(project,'bullet-test.png');
  writeFileSync(bitmapPath,bitmap);
  const {wait,menu,rows,tool,commit,finish}=await listDriver(context,'homeList');
  await commit('C24-choose',()=>menu('项目符号样式','◆'),async(_,after)=>{
    assert(after.every(p=>p.bullet.character==='◆'));
    const res=await rows();assert(res.every(r=>r.label==='◆'&&r.gap>0));return res;
  });
  const prev=await rows();
  await commit('C15',()=>tool('增加缩进'),async(before,after)=>{
    assert(after.every((p,i)=>p.level===1&&p.marginLeft===before[i].marginLeft+18&&p.indent===before[i].indent));
    const res=await rows();assert(res.every((r,i)=>r.start>prev[i].start&&r.left>prev[i].left&&r.label==='◆'));
    return {prev,res};
  });
  await commit('C24-custom',async()=>{
    await menu('项目符号样式','自定义项目符号');await wait(form,'custom list glyph');
    await fields(context,{'符号字符':'★'});
  },async(_,after)=>{
    assert(after.every(p=>p.bullet.character==='★'&&p.level===1));
    const res=await rows();assert(res.every(r=>r.label==='★'&&r.gap>0));return res;
  });
  await commit('C24-picture',async()=>{
    await menu('项目符号样式','图片项目符号');
    const picker='.path-picker[open]';
    const file=picker+' .path-picker-row[data-path='+JSON.stringify(bitmapPath)+']';
    await wait(file,'pick extracted real image');
    await evaluate(ui(file)+'.click(); '+ui(picker+' button[aria-label="确认"]')+'.click()');
  },async(_,after)=>{
    assert(after.every(p=>p.bullet.kind==='picture'&&p.bullet.resourceId&&p.level===1));
    await until(async()=>(await rows()).every(r=>r.loaded>0),'decoded picture markers');
    return rows();
  });
  await finish(['U-C15','U-C24'],{},(changed,before,after,final)=>{
    const assets=changed.filter(k=>k.startsWith('ppt/media/'));
    assert.deepEqual(assets,[final[0].bullet.resourceId]);
    assert.equal(Buffer.compare(after[assets[0]],bitmap),0);
    assert.equal(Buffer.from(after['ppt/slides/slide1.xml']).toString().match(/<a:buBlip\b/gu)?.length,3);
  });
  await until(async()=>(await rows()).every(r=>r.loaded>0),'reopened image markers');
}

export async function checkPptxHomeIndentDesktop(context) {
  const {until,evaluate,ui}=context;
  const {wait,menu,rows,tool,commit,finish,current,inline,key,commitInline}=await listDriver(context,'homeIndent');
  const labels=async expected=>{const res=await rows();assert.deepEqual(res.map(p=>p.label),expected);return res};
  await labels(['3.','4.','7.']);
  await commit('C25-menu',()=>menu('编号样式','1) 2) 3)'),async()=>labels(['1)','2)','3)']));
  const start=async v=>{
    await menu('编号样式','设置起始编号');await wait(form,'change numbering');
    await fields(context,{'编号样式':'arabicParenR','起始编号（留空续编）':v});
  };
  await commit('C25-all',()=>start(6),async(before,after)=>{
    assert.deepEqual(after.map(p=>p.bullet.explicitStart),[6,undefined,undefined]);
    return labels(['6)','7)','8)']);
  });
  const stable=await rows();
  assert(await evaluate(ui('.document-ribbon:not([hidden]) button[aria-label="减少缩进"]')+'.disabled'));
  const paragraph=(await current())[0].text.length+1;
  await inline(paragraph);
  await commit('C26-tab',async()=>{
    await key('Tab',9);
    await until(async()=>(await rows())[1].left>stable[1].left+3,'indent the second line');
    await commitInline();
  },async(before,after)=>{
    assert.deepEqual(after.map(p=>p.level),[0,1,0]);
    assert.deepEqual(after.map(p=>p.marginLeft),[30,48,30]);
    assert.deepEqual(after.map(p=>p.spaceBefore),before.map(p=>p.spaceBefore));
    return rows();
  });
  await inline(paragraph);
  await commit('C26-back',async()=>{
    await key('Tab',9,8);
    await until(async()=>Math.abs((await rows())[1].left-stable[1].left)<1,'outdent the second line');
    await commitInline();
  },async(before,after)=>{
    assert.deepEqual(after.map(p=>p.level),[0,0,0]);
    assert.deepEqual(after.map(p=>p.marginLeft),[30,30,30]);
    return labels(['6)','7)','8)']);
  });
  await inline(paragraph,paragraph+4);
  await commit('C25-one',()=>start(10),async(before,after)=>{
    assert.deepEqual(after.map(p=>p.bullet.explicitStart),[6,10,undefined]);
    return labels(['6)','10)','11)']);
  });
  const last=(await current()).map(p=>p.text).join('\n').length;
  await inline(last);
  await commit('C26-enter',async()=>{
    await key('Enter',13);
    await context.call('Input.insertText',{text:'Check seal'});
    await commitInline();
  },async(before,after)=>{
    assert.equal(after.at(-1).text,'Check seal');
    assert.deepEqual(after.slice(0,-1),before);
    return labels(['6)','10)','11)','12)']);
  });
  await finish(['U-C25','U-C26']);
}

export async function checkPptxHomeInkDesktop(context) {
  const {mouseClick,evaluate,ui}=context;
  const {step,tool,wait,finish}=await titleDriver(context,'homeInk');
  const action=async name=>{
    await tool('文字颜色选项');
    const button='.office-slide-color-popover button[aria-label="'+name+'"]';
    await wait(button,name);await mouseClick(button);
  };
  await step('C22-none','文字颜色选项',(_,after)=>assert.equal(after.textPaint.kind,'none'),()=>action('无填充'));
  await step('C22-auto','文字颜色选项',(_,after)=>assert.notEqual(after.textPaint?.kind,'none'),()=>action('自动'));
  await step('C22-gradient','文字颜色选项',async(_,after)=>{
    assert.equal(after.textPaint.kind,'gradient');
    assert.equal(after.textPaint.angle,36);
    assert.equal(after.textPaint.stops.length,2);
    assert.match(await evaluate('getComputedStyle('+ui(shape(2)+' [data-slide-glyph-fill="gradient"]')+').backgroundImage'),/gradient/);
  },async()=>{
    await action('文字渐变');
    await wait(form,'native character gradient');
    await fields(context,{'起始颜色':'#eabe20','结束颜色':'#307bb5','角度（度）':36});
  });
  await finish(['U-C22']);
}

export async function checkPptxHomeResetDesktop(context) {
  const {hit,evaluate,ui,until,call}=context;
  const {selectSlideText,slideTextEditor}=await import('./check-pptx-text-input.mjs');
  const file=homeFormatFixtures[0];
  await prepareSession(context,file,d=>{
    const slideId=d.ast().presentation.slides[0].id;
    d.apply({kind:'presentation.formatTextRange',slideId,shapeId:'2',range:{start:2,end:6},
      style:{fontFamily:'Georgia',fontSize:19,bold:false,italic:true,color:'#ae471a'}});
  });
  const {tab,tool,nextFrame,wait,commit,finish}=await tableDriver(context,'homeReset',file,1,items=>{
    const e=items.find(k=>k.id==='2');return e.textBody.paragraphs[0];
  });
  const styles=()=>evaluate(`Array.from(${ui(shape(2))}.querySelectorAll('[data-slide-text-offset]'),e=>{
    const s=getComputedStyle(e);
    return [s.fontFamily,s.fontSize,s.fontStyle,s.fontWeight,s.color];
  })`);
  await hit('select title with explicit mixed styles',shape(2));
  const src=await styles();assert.notDeepEqual(src[0],src[1]);
  await evaluate(ui(shape(2))+'.focus()');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await wait(slideTextEditor,'edit native title');await evaluate(selectSlideText(ui(slideTextEditor),2,6));await nextFrame();
  await tab('开始');
  await commit('C20',()=>tool('清除文字格式'),async(before,after)=>{
    assert.equal(after.text,before.text);
    assert.deepEqual(before.defaultRunProperties,after.defaultRunProperties);
    assert.deepEqual(before.runs[0],after.runs[0]);assert.deepEqual(before.runs[2],after.runs[2]);
    assert.equal(after.runs[1].fontSize,undefined);assert.equal(after.runs[1].italic,undefined);
    const dest=await styles();assert.deepEqual(dest[1],src[0],JSON.stringify({src,dest}));
    return {src,dest};
  });
  await finish(['U-C20']);
}

export async function checkPptxHomeFamiliesDesktop(context) {
  const {evaluate,ui,mouseClick,resize,until,shot,call}=context;
  const file=homeFormatFixtures[0];
  const missing='MokrewMissingFont-8d91827b-SyntheticLongFontFamilyForWidth';
  await prepareSession(context,file,d=>{
    const first=d.ast().presentation.slides[0];
    const end=first.elements.find(s=>s.id==='2').text.length;
    d.apply({kind:'presentation.formatTextRange',slideId:first.id,shapeId:'2',range:{start:0,end},style:{fontFamily:missing}});
  });
  const {tab,commit,finish,wait,move,nextFrame,status}=await tableDriver(context,'homeFamilies',file,1,items=>{
    const t=items.find(k=>k.id==='2');return {text:t.text,bounds:t.bounds,font:t.textBody.paragraphs[0].runs[0].fontFamily};
  });
  await context.hit('select title',shape(2));await tab('开始');
  const field='.document-ribbon [data-slide-format-input][aria-label="字体"]';
  const list='.slide-format-options[aria-label="字体"]';
  const name=x=>list+' [data-value="'+x+'"]';
  const key=async (key,code)=>{
    for (const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
  };
  const font=()=>evaluate('getComputedStyle('+ui(shape(2)+' [data-slide-text-offset="0"]')+').fontFamily');
  const original=await font(),before=await status();
  await mouseClick(field+' + .slide-format-toggle');
  await wait(list,'font list');
  const entries=()=>evaluate('Array.from('+ui(list)+'.querySelectorAll("[role=option]"),e=>[e.dataset.value,e.querySelector("small")?.textContent])');
  const initial=await entries();
  assert.equal(initial[0][0],missing);
  assert(initial.some(([,s])=>s?.includes('主题字体')));
  assert.equal(new Set(initial.map(([f])=>f)).size,initial.length);
  await move(name('Georgia'));
  await until(async()=>(await font()).includes('Georgia'),'hover Georgia');
  await key('Escape',27);
  await until(async()=>await font()===original,'reset before selecting');
  const input=async text=>{
    await evaluate(ui(field)+'.focus();'+ui(field)+'.select()');
    await call('Input.insertText',{text});
  };
  await input('wryh');
  await wait(name('微软雅黑'),'Chinese initials');
  await input('weiruanyahei');
  await wait(name('微软雅黑'),'Chinese pinyin');
  await key('Escape',27);
  await evaluate(ui(field)+'.focus();'+ui(field)+'.select()');
  await call('Input.imeSetComposition',{text:'宋',selectionStart:1,selectionEnd:1});
  assert.equal(await evaluate(ui(field)+'.getAttribute("aria-expanded")'),'false');
  await call('Input.insertText',{text:'宋体'});await wait(name('宋体'),'finish composition');
  await key('Escape',27);
  assert.equal((await status()).revision,before.revision);
  await resize(910,740);await nextFrame();
  const parent=await evaluate(`(()=>{
    const g=${ui(field)}.closest('[data-office-group]');
    return [g.dataset.officeGroup,g.querySelector('.office-tool-group').getAttribute('aria-label')];
  })()`);
  if(parent[0]==='compact')await mouseClick('.document-ribbon .office-group-trigger[aria-label="'+parent[1]+'"]');
  if(parent[0]==='hidden'){
    await mouseClick('.document-ribbon button[aria-label="更多功能组"]:not([hidden])');
    await mouseClick('[role=menuitem][aria-label="'+parent[1]+'"]');
  }
  await mouseClick(':is(.document-ribbon,.office-group-popup) [data-slide-format-input][aria-label="字体"] + .slide-format-toggle');
  await wait(list,'font list at narrow width');
  const geometry=await evaluate(`(()=>{
    const e=${ui(list)},b=e.getBoundingClientRect();
    return {x:b.left,right:b.right,width:innerWidth,scroll:e.scrollWidth,client:e.clientWidth};
  })()`);
  assert(geometry.x>=0&&geometry.right<=geometry.width&&geometry.scroll<=geometry.client+1,JSON.stringify(geometry));
  await shot('pptx-homeFamilies-narrow');
  await commit('C01',()=>mouseClick(name('Georgia')),async(before,after)=>{
    assert.equal(after.font,'Georgia');
    assert.equal(before.font,missing);
    assert.equal(before.text,after.text);
    assert.deepEqual(before.bounds,after.bounds);
    return {geometry,initial};
  });
  await finish(['U-C01']);
}
