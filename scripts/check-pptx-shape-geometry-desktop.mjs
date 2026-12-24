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
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { selectSlideText,slideTextEditor,commitSlideText } from './check-pptx-text-input.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const file='pptx-18-canvas-geometry-and-groups.pptx';
export const pptxShapeAlignmentFixtures=[file];
const ribbon='.document-ribbon:not([hidden])';
const slide='.document-body .slide-surface:not([hidden])[data-document-page="1"]';
const active=slide+' [data-slide-shape].office-active-object';
const node=id=>slide+' [data-slide-shape="'+id+'"]';
const option=label=>'[role=menuitem][aria-label="'+label+'"]';
const control=label=>'button[aria-label="'+label+'"]';
const eq=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
const near=(a,b,limit=1)=>assert.ok(Math.abs(a-b)<=limit,a+' expected '+b);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

export const pptxShapePresetFixtures=['pptx-43-native-contours-and-fills.pptx'];
async function shapeDriver(context,name,file=pptxShapeAlignmentFixtures[0]) {
  const {evaluate,call,ui,hit,mouseClick,mousePoint,shot,resize,project,savedChecklistSamples,openOffice,reopenSavedOffice,saveDocument,until,passed}=context;
  const {deck,status,wait,nextFrame,history,tab,painted}=pptxGuideDesktopDriver(context);
  const visible=selector=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)');
  const path=join(project,file),original=readFileSync(path),archive=unzipSync(original);
  const read=async()=>Object.fromEntries((await deck()).slides[0].elements.map(s=>[s.id,s]));
  const selection=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(active)+'),s=>s.dataset.slideShape).sort()');
  const selected=ids=>until(async()=>eq(await selection(),[...ids].sort()),'select '+ids);
  const rows=[];
  const enter=async()=>{
    await hit('enter drawing editor','.document-mode[aria-label="编辑"]');
    await wait('.document-mode[aria-label="只读"]:not([aria-busy])','ready');
    await painted();
  };
  await resize(1820,1120);
  await openOffice(file,slide);
  await enter();
  const source=await read();
  const tool=async label=>{
    await nextFrame();
    const button=control(label);
    const group=await until(()=>evaluate('(()=>{const node='+ui(ribbon+' '+button)+'||'+ui('.office-group-popup '+button)+
      ';const frame=node?.closest(".office-tool-group");const mode=frame?.closest(".office-group-slot")?.dataset.officeGroup '+
      '|| (node?.closest(".office-group-popup")?"popup":"");return mode && {mode,label:frame.getAttribute("aria-label")}})()'),'find '+label);
    if (group.mode==='compact') await mouseClick(ribbon+' .office-group-trigger[aria-label="'+group.label+'"]');
    if (group.mode==='hidden') {
      await mouseClick(ribbon+' button[aria-label="更多功能组"]:not([hidden])');
      await mouseClick(option(group.label));
    }
    const selector=(group.mode==='inline'?ribbon:'.office-group-popup')+' '+button;
    await wait(selector+':not(:disabled)','activate '+label);
    await mouseClick(selector);
  };
  const choose=async ids=>{
    await tab('视图');
    await tool('选择窗格');
    for (const [index,id] of ids.entries()) {
      const row='.office-properties:not([hidden]) [data-slide-object="'+id+'"] '+control(source[id].name);
      await wait(row,'show object '+id);
      const at=await mousePoint(row);
      for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{type,...at,
        button:'left',clickCount:1,buttons:type==='mousePressed'?1:0,modifiers:index?8:0});
    }
    await selected(ids);
    await mouseClick('.office-properties:not([hidden]) '+control('关闭窗格'));
    await hit('open drawing tools',ribbon+' [role=tab][data-office-tab=shape]');
    await nextFrame();
  };
  const snapshot=async()=>Object.fromEntries(Object.entries(await read()).map(([id,s])=>[id,{
    ...s.bounds,angle:s.rotation,h:s.flipHorizontal,v:s.flipVertical,locked:!!s.locks?.noChangeAspect,
    ...(['shapeSample','shapeThemes','shapeCaret'].includes(name)?{
      fill:[s.fill?.scheme,s.fill?.color?.toUpperCase()].map(x=>x??null),
      line:[s.line?.scheme,s.line?.color?.toUpperCase(),s.line?.width].map(x=>x??null),
    }:{}),
    ...(name.endsWith('EffectGallery')?{
      shapes:s.effects??[], camera:s.appearance3d?.scene?.camera,
      letters:s.textBody?.paragraphs.flatMap(p=>p.runs.map(r=>r.textEffects??[])),
      rotation:s.textBody?.properties?.textRotation3d, warp:s.textBody?.properties?.textWarp?.preset??'textNoShape',
    }:{}),
    ...(name==='shapeTextPaint'?{
      ink:s.textBody?.paragraphs.flatMap(p=>p.runs.map(r=>[r.text,r.textPaint?.kind,r.textPaint?.color?.toUpperCase(),
        r.textOutline?.scheme,r.textOutline?.color?.toUpperCase(),r.textOutline?.width,r.highlight?.toUpperCase()].map(x=>x??null))),
    }:{}),
    ...(name==='shapeWords'?{
      runs:s.textBody?.paragraphs.flatMap(p=>p.runs.map(r=>[r.text,r.textPaint?.color?.toUpperCase(),r.textOutline?.kind,
        r.textOutline?.color?.toUpperCase(),r.textOutline?.width,r.textEffects?.map(e=>e.type).join(' ')||null].map(x=>x??null))),
    }:{}),
    ...(name==='homeShapePaint'?{
      fill:[s.fill?.kind,s.fill?.scheme,s.fill?.color?.toUpperCase()].map(x=>x??null),
      outline:[s.line?.kind,s.line?.scheme,s.line?.color?.toUpperCase(),s.line?.headEnd?.type,s.line?.tailEnd?.type].map(x=>x??null),
      glyph:s.textBody?.paragraphs?.flatMap(p=>p.runs.map(r=>r.textOutline||null)),
    }:{}),
    ...(name==='shapeColors'?{
      fill:[s.fill?.kind,s.fill?.color?.toUpperCase(),s.fill?.preset,s.fill?.angle,s.fill?.stops?.map(x=>x.color.toUpperCase())].map(x=>x??null),
      line:[s.line?.kind,s.line?.color?.toUpperCase(),s.line?.width,s.line?.dash,s.line?.headEnd,s.line?.tailEnd].map(x=>x??null),
    }:{}),
    ...(name==='shapePreset'?{preset:s.geometry?.preset,start:s.startConnection,end:s.endConnection}:{}),
  }]));
  const commit=async(code,run,check,reset=false)=>{
    const before=await snapshot(), {revision,cursor}=await status();
    await run();
    await until(async()=>(await status()).revision!==revision,'apply '+code);
    await painted();
    const after=await snapshot();
    assert.equal((await status()).cursor,cursor+1);
    assert.notDeepEqual(before,after);
    const detail=await check(before,after);
    await shot('pptx-'+name+'-'+code);
    for (const [label,expected] of [['撤销',before],['重做',after],...(reset?[['撤销',before]]:[])]) {
      await history(label);
      await until(async()=>eq(await snapshot(),expected),label+' '+code);
      await painted();
    }
    rows.push({code,changes:Object.entries(after).filter(([id,value])=>!eq(value,before[id])),detail});
  };
  const finish=async(ids,extra)=>{
    const final=await snapshot();
    await saveDocument();
    const saved=readFileSync(path),parts=unzipSync(saved);
    const changed=Object.keys(parts).filter(key=>!archive[key] || !Buffer.from(archive[key]).equals(parts[key]));
    if (name==='shapeThemes') {
      assert.ok(changed.includes('ppt/slides/slide1.xml'));
      assert.ok(changed.some(item=>item.startsWith('ppt/slideMasters/_rels/')));
    } else assert.deepEqual(changed,['ppt/slides/slide1.xml']);
    await reopenSavedOffice(file,slide);
    await enter();
    assert.deepEqual(await snapshot(),final);
    const cold=await read();
    for (const id of Object.keys(source)) assert.equal(cold[id].text,source[id].text);
    await shot('pptx-'+name+'-cold');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(path,join(savedChecklistSamples,name+'.pptx'));
      writeFileSync(join(savedChecklistSamples,name+'.json'),JSON.stringify({source:file,input:sha(original),rows,extra,changed,final,sha256:sha(saved)},null,2));
    }
    passed(...ids.map(id=>typeof id==='string'?id:'U-L'+String(id).padStart(2,'0')));
  };
  return {deck,read,status,selection,selected,choose,visible,tool,commit,finish,rows,painted,nextFrame,tab,wait};
}

export async function checkPptxShapeAlignDesktop(context) {
  const {evaluate,mouseClick,ui,shot,until}=context;
  const {deck,status,selected,choose,tool,commit,finish,nextFrame,wait}=await shapeDriver(context,'shapeAlign');
  const dims=(await deck()).slideSize;
  const modes=[];
  const labels=['左对齐','水平居中','右对齐','顶端对齐','垂直居中','底端对齐'];
  const pick=async(label,page=false)=>{
    await tool('对齐对象');
    if (page) {
      await mouseClick(option('相对于幻灯片'));
      await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(option(label))+').length===2'),'open page reference');
      await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(option(label))+')).at(-1).click()');
    } else await mouseClick(option(label));
  };
  const permissions=async ids=>{
    await choose(ids);
    await tool('对齐对象');
    const labelsToCheck=[...labels,'水平分布','垂直分布','等高','等宽','相对于幻灯片','网格和参考线'];
    const values=await evaluate('['+labelsToCheck.map(label=>ui(option(label))+'.disabled').join(',')+']');
    assert.deepEqual(values,[...labels.map(()=>ids.length<2),ids.length<3,ids.length<3,ids.length<2,ids.length<2,false,false]);
    await shot('pptx-shapeAlign-availability-'+ids.length);
    await mouseClick(option('网格和参考线'));
    const panel='.form-popover[aria-label="网格和参考线"]';
    await wait(panel+' input','open grid dialog');
    const rev=(await status()).revision;
    assert.deepEqual(await evaluate('[...'+ui(panel)+'.querySelectorAll("select")].map(s=>s.getAttribute("aria-label"))'),
      ['吸附到网格','屏幕上显示网格','显示参考线','智能对齐线','对象随参考线移动']);
    await mouseClick(panel+' '+control('取消'));
    await selected(ids);
    assert.equal((await status()).revision,rev);
    modes.push({ids,disabled:labelsToCheck.filter((label,i)=>values[i])});
  };
  const checkEdges=async(ids,page)=>{
    for (const [i,label] of labels.entries()) {
      const axis=i<3?'x':'y',size=i<3?'width':'height',ratio=(i%3)/2;
      await commit('L'+(i+17)+(page?'-slide':'-selection'),()=>pick(label,page),async(before,after)=>{
        const start=page?0:Math.min(...ids.map(id=>before[id][axis]));
        const end=page?dims[size]:Math.max(...ids.map(id=>before[id][axis]+before[id][size]));
        const point=start+(end-start)*ratio;
        for (const id of ids) {
          near(after[id][axis]+after[id][size]*ratio,point);
          assert.deepEqual({...after[id],[axis]:before[id][axis]},before[id]);
        }
        const observed=await evaluate('(()=>{const page='+ui(slide)+'.getBoundingClientRect();return Array.from(document.querySelectorAll('+
          JSON.stringify(active)+'),node=>{const box=node.getBoundingClientRect();return (box.'+axis+'-page.'+axis+'+box.'+size+'*'+ratio+')/page.'+size+'})})()');
        assert.equal(observed.length,ids.length);
        for (const ratio of observed) near(point/dims[size],ratio,.002);
        return {label,page,point,observed};
      });
    }
  };
  await permissions(['7']);
  await checkEdges(['7'],true);
  await permissions(['4','5']);
  await commit('L25-pair',()=>pick('等高'),(before,after)=>{
    assert.deepEqual(after['5'],{...before['5'],height:before['4'].height});
  },true);
  const ids=['6','4','5'];
  await permissions(ids);
  for (const [i,label] of ['水平分布','垂直分布'].entries()) {
    await commit('L'+(23+i),()=>pick(label),(before,after)=>{
      const axis=i?'y':'x',size=i?'height':'width',ordered=['4','5','6'];
      const gaps=ordered.slice(1).map((id,j)=>after[id][axis]-after[ordered[j]][axis]-after[ordered[j]][size]);
      near(gaps[0],gaps[1],2);
      for (const id of ['4','6']) assert.deepEqual(after[id],before[id]);
      return {axis,gaps};
    },true);
  }
  await checkEdges(ids,false);
  for (const [i,label] of ['等高','等宽'].entries()) {
    const dim=i?'width':'height';
    await commit('L'+(25+i),()=>pick(label),(before,after)=>{
      for (const id of ids) assert.deepEqual(after[id],{...before[id],[dim]:before['6'][dim]});
      return {first:6,dim};
    });
  }
  await nextFrame();
  await finish(Array.from({length:12},(_,i)=>i+16),modes);
}

export async function checkPptxShapeTurnsDesktop(context) {
  const {evaluate,call,mouseClick,ui,shot,resize,until}=context;
  const {choose,tool,commit,finish,nextFrame,selected,status}=await shapeDriver(context,'shapeTurns');
  await choose(['4']);
  const groups=()=>evaluate('Array.from('+ui(ribbon)+'.querySelectorAll(".office-group-slot"),slot=>'+
    '[slot.querySelector(".office-tool-group")?.getAttribute("aria-label"),slot.dataset.officeGroup]).filter(a=>a[0])');
  const wide=await groups();
  await resize(840,720);
  await nextFrame();
  const narrow=await groups();
  assert.ok(narrow.some(entry=>['hidden','compact'].includes(entry[1])));
  await shot('pptx-shapeTurns-narrow');
  await selected(['4']);
  const matrix=()=>evaluate('(()=>{ const element='+ui(node('4'))+';const m=new DOMMatrix(getComputedStyle(element).transform);'+
    'const box=element.getBoundingClientRect();return {a:m.a,b:m.b,c:m.c,d:m.d,center:[box.left+box.width/2,box.top+box.height/2],'+
    'handles:element.querySelectorAll("button[data-direction]").length,caption:element.querySelector(".slide-text-box")?.textContent}})()');
  const initial=await matrix();
  for (const [nr,label,angle,h,v] of [
    [12,'向左旋转 90°',270,false,false],[14,'水平翻转',270,true,false],
    [15,'垂直翻转',270,true,true],[13,'向右旋转 90°',0,true,true],
  ]) {
    await commit('L'+nr,()=>tool(label),async (before,after)=>{
      assert.deepEqual(after['4'],{...before['4'],angle,h,v});
      const value=await matrix(),theta=angle*Math.PI/180;
      near(value.a,Math.cos(theta)*(h?-1:1),.001);near(value.b,Math.sin(theta)*(h?-1:1),.001);
      near(value.c,-Math.sin(theta)*(v?-1:1),.001);near(value.d,Math.cos(theta)*(v?-1:1),.001);
      for (const axis of [0,1]) near(value.center[axis],initial.center[axis],1.5);
      assert.equal(value.handles,8);
      assert.ok(value.caption?.includes('Intake gate'));
      return value;
    });
  }
  await resize(1920,1080);
  await nextFrame();
  await selected(['4']);
  const title=' input[aria-label=';
  const field=key=>ribbon+title+JSON.stringify(key+' (厘米)')+']';
  const set=async(name,value)=>{
    const box=ui(field(name));
    await evaluate(box+'.focus();'+box+'.select()');
    await call('Input.insertText',{text:String(value)});
    await evaluate(box+'.blur()');
    await nextFrame();
  };
  const initialHeight=await evaluate(ui(field('高度'))+'.value');
  const rev=(await status()).revision;
  await set('高度',-1);
  assert.equal((await status()).revision,rev);
  assert.equal(await evaluate(ui(field('高度'))+'.value'),initialHeight);
  await commit('L05-height',()=>set('高度',2.84),(before,after)=>assert.deepEqual(after['4'],{...before['4'],height:1022400}));
  await commit('L05-lock',()=>mouseClick(ribbon+' input[aria-label="锁定纵横比"]'),(before,after)=>
    assert.deepEqual(after['4'],{...before['4'],locked:true}));
  await commit('L05-width',()=>set('宽度',6.25),(before,after)=>
    assert.deepEqual(after['4'],{...before['4'],width:2250000,height:Math.round(2250000*before['4'].height/before['4'].width)}));
  await choose(['5','4']);
  await commit('L26-locked',async()=>{await tool('对齐对象'); await mouseClick(option('等宽'))},(before,after)=>{
    assert.deepEqual(after['4'],{...before['4'],width:before['5'].width,
      height:Math.round(before['5'].width*before['4'].height/before['4'].width)});
  });
  await until(async()=>(await status()).dirty,'dirty after changes');
  await finish([1,5,12,13,14,15],{wide,narrow,initial});
}

export async function checkPptxShapeHandlesDesktop(context) {
  const {call,evaluate,ui,shot,mousePoint,until}=context;
  const {choose,status,commit,finish,selected,wait,nextFrame}=await shapeDriver(context,'shapeHandles');
  await choose(['4']);
  const readout='.office-slide-gesture-readout';
  const gesture=async(turn,cancel)=>{
    const handle=node('4')+(turn?' .office-slide-rotate-handle':' [data-direction=se]');
    const grab=await mousePoint(handle), mods=turn?8:0;
    const box=await evaluate(ui(node('4'))+'.getBoundingClientRect().toJSON()');
    const destination=turn?{x:box.left+box.width/2+70,y:box.top+box.height/2}:{x:grab.x+27,y:grab.y+16};
    const state=await status();
    for(const [type,point] of [['mousePressed',grab],['mouseMoved',destination]]) {
      await call('Input.dispatchMouseEvent',{type,...point,buttons:1,button:'left',modifiers:mods,clickCount:1});
    }
    await wait(readout,'preview native shape drag');
    await nextFrame();
    const draft=await evaluate(ui(node('4'))+'.getBoundingClientRect().toJSON()');
    assert.notEqual(draft.width,box.width);
    assert.equal((await status()).revision,state.revision);
    await shot('pptx-shapeHandles-draft-'+(turn?'turn':cancel?'cancel':'resize'));
    if (cancel) await evaluate('window.dispatchEvent(new FocusEvent("blur"))');
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...destination,buttons:0,button:'left',modifiers:mods,clickCount:1});
    await until(()=>evaluate('!'+ui(readout)),'clear preview');
    if (cancel) {
      assert.equal((await status()).revision,state.revision);
      const after=await evaluate(ui(node('4'))+'.getBoundingClientRect().toJSON()');
      assert.deepEqual(after,box);
    }
  };
  await gesture(false,true);
  await selected(['4']);
  await commit('L43',()=>gesture(false,false),(before,after)=>{
    assert.ok(after['4'].width>before['4'].width && after['4'].height>before['4'].height);
    for (const pos of ['x','y']) assert.equal(after['4'][pos],before['4'][pos]);
  });
  await commit('L44',()=>gesture(true,false),(before,after)=>{
    assert.deepEqual(after['4'],{...before['4'],angle:90});
  });
  await finish([43,44]);
}

export async function checkPptxShapePresetDesktop(context) {
  const {evaluate,ui,mouseClick,shot,until}=context;
  const {read,choose,tool,commit,finish,wait,nextFrame}=await shapeDriver(context,'shapePreset',pptxShapePresetFixtures[0]);
  const original=await read();
  await choose(['4']);
  assert.equal(await evaluate(ui(ribbon+' '+control('更改形状'))+'.disabled'),true);
  assert.equal(await evaluate(ui(ribbon+' '+control('编辑顶点'))+'.disabled'),false);
  for (const [id,preset] of [['2','hexagon'],['5','ellipse']]) {
    await choose([id]);
    await commit('03-'+preset,async()=>{
      await tool('更改形状');
      const menu='.office-slide-shape-picker[aria-label="更改形状"]';
      const tile=menu+' [data-slide-shape-preset="'+preset+'"]';
      await wait(tile,'pick replacement '+preset);
      assert.equal(await evaluate('!!'+ui(menu+' [data-slide-shape-preset=freeform]')),false);
      assert.equal(await evaluate('!!'+ui(menu+' [data-slide-shape-preset=bentConnector3]')),false);
      await shot('pptx-shapePreset-'+id+'-options');
      await evaluate(ui(tile)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
      await nextFrame();await nextFrame();await mouseClick(tile);
    },async(before,after)=>{
      const shapes=await read(),shape=shapes[id];
      assert.equal(shape.geometry.preset,preset);
      for (const key of ['bounds','text','fill','rotation','line']) assert.deepEqual(shape[key],original[id][key],key);
      assert.notDeepEqual(shape.geometry.paths,original[id].geometry.paths);
      const selector=node(id)+' > .office-slide-geometry > path';
      await until(()=>evaluate(ui(selector)+'?.getAttribute("d")==='+JSON.stringify(shape.geometry.paths[0].d)),'render '+preset);
      if(id==='5') {
        const endpoint=shapes['8'].endConnection;
        assert.deepEqual(endpoint,{shapeId:'5',index:2});
        const site=shape.geometry.connections[endpoint.index];
        near(site.x,0);near(site.y,shape.bounds.height/2);
        near(after['8'].x+after['8'].width,shape.bounds.x+site.x);
        near(after['8'].y,shape.bounds.y+site.y);
      }
      return {preset,text:shape.text,nativeSiteCount:shape.geometry.connections.length};
    });
  }
  await finish([3]);
}

export async function checkPptxShapeMenusDesktop(context) {
  const {evaluate,ui,mouseClick,shot,until}=context;
  const {read,selected,choose,tool,commit,finish,wait,nextFrame,tab,status}=await shapeDriver(context,'shapeMenus');
  const {cancel}=pptxGuideDesktopDriver(context);
  const before=await status(), sample=await read();
  const probe=async (label,disabled)=>{
    await wait(option(label),'menu has '+label);
    assert.equal(await evaluate(ui(option(label))+'.disabled'),disabled,label);
  };
  const current=await read();
  const all=Object.values(current).filter(item=>!item.inheritedFrom && !item.hidden && !item.locks?.noSelect).map(i=>i.id);
  await choose(['4']);
  await tool('选择');
  for(const label of ['全选','选择音频','选择窗格','鼠标选择模式']) await probe(label,label==='选择音频');
  await shot('pptx-shapeMenus-select');
  await mouseClick(option('全选'));
  await selected(all);
  await choose(['4']);
  await tool('选择');
  await mouseClick(option('鼠标选择模式'));
  await selected(['4']);
  await until(()=>evaluate('document.activeElement==='+ui(node('4'))),'return keyboard focus to the selected drawing');
  await tool('选择');
  await mouseClick(option('选择窗格'));
  await wait('.office-properties:not([hidden]) .office-slide-selection-list','open selection pane');
  await mouseClick('.office-properties:not([hidden]) '+control('关闭窗格'));
  await choose(['4','6']);
  const home=async multi=>{
    await tab('开始');
    await tool('排列');
    for(const label of ['上移一层','下移一层','置于顶层','置于底层','旋转']) await probe(label,multi);
    for(const label of ['组合','左对齐','底端对齐']) await probe(label,!multi);
    await probe('取消组合',true);
    await shot('pptx-shapeMenus-home-'+(multi?'pair':'one'));
  };
  await home(true);
  await cancel();
  await choose(['4']);
  assert.equal((await status()).revision,before.revision);
  await commit('09',async()=>{
    await home(false);
    await mouseClick(option('旋转'));
    await probe('向左旋转 90°',false);
    await probe('向右旋转 90°',false);
    await nextFrame();
    await mouseClick(option('向右旋转 90°'));
  },async(old,next)=>{assert.equal(next['4'].angle,((sample['4'].rotation||0)+90)%360)});
  await finish([9,11],{all});
}

export async function checkPptxShapeColorsDesktop(context) {
  const {evaluate,ui,mouseClick,shot,until,waitForForm}=context;
  const {read,choose,tool,commit,finish,wait,nextFrame,tab}=await shapeDriver(context,'shapeColors',pptxShapePresetFixtures[0]);
  const {cancel}=pptxGuideDesktopDriver(context);
  const swatch='.office-slide-color-popover [data-slide-color-swatch="standard:#0070C0"]';
  const form='.form-popover form';
  const fill=async(label,values)=>{
    await tool(label);
    await wait(form,'open '+label);
    await evaluate('(()=>{const f='+ui(form)+';const inputs=Array.from(f.querySelectorAll("input,select"));'+JSON.stringify(values)+
      '.forEach((v,i)=>inputs[i].value=v);f.requestSubmit()})()');
    await waitForForm();
  };
  const line=async(group,label)=>{
    await tool('轮廓样式');
    await wait(option(group),'open '+group);
    await nextFrame();
    await mouseClick(option(group));
    if(label) {
      await wait(option(label),'choose '+label);
      await nextFrame();
      await mouseClick(option(label));
    }
  };
  const palette=async()=>{
    await tool('形状填充选项');
    await wait(swatch,'open standard color');
    await shot('pptx-shapeColors-palette');
    await mouseClick(swatch);
  };
  await choose(['4']);
  await tool('轮廓样式');
  for (const label of ['起点箭头','终点箭头']) assert.equal(await evaluate(ui(option(label))+'.disabled'),true);
  await shot('pptx-shapeColors-closed-shape');
  await cancel();await nextFrame();
  await commit('08-none',()=>line('无线条'),async(_,after)=>assert.equal(after['4'].line[0],'none'));
  await commit('07-swatch',palette,async(_,after)=>assert.equal(after['4'].fill[1],'#0070C0'));
  await choose(['17']);
  await tab('开始');
  await commit('07-apply',()=>mouseClick(ribbon+' input[aria-label="形状填充"]'),async(_,after)=>assert.equal(after['17'].fill[1],'#0070C0'));
  await choose(['16']);
  await commit('07-empty',()=>tool('无填充'),async(_,after)=>assert.equal(after['16'].fill[0],'none'));
  await choose(['5']);
  await commit('07-gradient',()=>fill('渐变填充',['#123456','#91e6b6','115']),async(_,after)=>assert.equal(after['5'].fill[3],115));
  await choose(['6']);
  await commit('07-pattern',()=>fill('图案填充',['ltUpDiag','#603384','#fff2ed']),async(_,after)=>assert.equal(after['6'].fill[2],'ltUpDiag'));
  await choose(['8']);
  for(const [key,group,label,value] of [['width','粗细','3 磅',3],['dash','虚线','点划线','dashDot'],
    ['headEnd','起点箭头','菱形','diamond'],['tailEnd','终点箭头','燕尾形','stealth']]) {
    await commit('08-'+key,()=>line(group,label),async()=>{
      const paint=(await read())['8'].line;
      assert.equal(key.endsWith('End')?paint[key].type:paint[key],value);
      if(key==='dash') assert.equal(paint.dashPattern,undefined);
    });
  }
  const markers=async()=>evaluate('Array.from('+ui(node('8'))+'.querySelectorAll("marker"),x=>[x.getAttribute("markerWidth"),x.firstElementChild.getAttribute("d")])');
  const live=await markers();
  assert.equal(live.length,2);
  assert.deepEqual(live.map(e=>e[0]),['2','5']);
  assert.ok(live[0][1].includes('1 .5') && live[1][1].includes('.22 .5'));
  await finish([7,8],{live});
  await until(async()=>eq(await markers(),live),'native markers survive reopen');
}

export const pptxShapeThemeFixtures=['pptx-54-theme-gallery-and-font-replacement.pptx'];
export async function checkPptxShapeThemesDesktop(context) {
  const {evaluate,ui,mouseClick,shot,until,waitForForm}=context;
  const {read,choose,tool,commit,finish,wait,nextFrame,tab}=await shapeDriver(context,'shapeThemes',pptxShapeThemeFixtures[0]);
  await choose(['3']);
  const samples=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(ribbon+' [data-slide-style="shape"]')+'),b=>[b.ariaLabel,b.textContent])');
  assert.equal(samples.length,6);
  assert.ok(samples.every(([,content])=>content==='Aa'));
  await commit('06-solid',()=>tool('蓝色形状样式'),async(before,after)=>{
    assert.equal(after['3'].fill[1],'#27679D');
    assert.equal(after['3'].line[1],'#133E67');
  });
  const picker='.menu.office-slide-style-strip';
  await commit('06-scheme',async()=>{
    await tool('主题形状样式');
    const option=picker+' [data-slide-style="accent1"]';
    await wait(option,'show scheme colors');
    await nextFrame();
    assert.equal(await evaluate(ui(picker)+'.querySelectorAll("button").length'),6);
    assert.equal(await evaluate('getComputedStyle('+ui(option+' span')+').backgroundColor'),'rgb(178, 62, 53)');
    await shot('pptx-shapeThemes-choices');
    await mouseClick(option);
  },async(before,after)=>assert.deepEqual(after['3'].fill,['accent1','#B23E35']));
  await tab('设计');
  await commit('06-theme',async()=>{
    await tool('切换演示文稿主题');
    const form='.form-popover form [aria-label="主题"]';
    await wait(form,'change native theme');
    await evaluate('(()=>{const choice='+ui(form)+';choice.value="ppt/theme/theme3.xml";choice.form.requestSubmit()})()');
    await waitForForm();
  },async(before,after)=>{
    assert.deepEqual(after['3'].fill,['accent1','#447D84']);
    assert.equal(after['3'].line[0],'dk1');
    await until(()=>evaluate('getComputedStyle('+ui(node('3')+' svg > path')+').fill==="rgb(68, 125, 132)"'),'theme recolors shape');
  });
  await finish([6],{samples});
}

export async function checkPptxShapeWordsDesktop(context) {
  const {evaluate,ui,waitForForm}=context;
  const {read,choose,tool,commit,finish,wait,nextFrame,tab}=await shapeDriver(context,'shapeWords');
  const original=await read();
  await choose(['4']);await tab('文本工具');
  await commit('29-object',()=>tool('紫色艺术字'),async(before,after)=>{
    const items=after['4'].runs;
    assert.equal(items.map(r=>r[0]).join(''),original['4'].text);
    for (const r of items) assert.deepEqual(r.slice(1),['#9A76C2','solid','#492774',1,'outerShdw']);
  });
  await commit('29-clear',()=>tool('清除艺术字样式'),async(before,after)=>{
    const items=after['4'].runs;
    assert.equal(items.map(r=>r[0]).join(''),original['4'].text);
    assert.ok(items.every(r=>r[1]!=='#9A76C2' && r[2]!=='solid' && !r[5]));
  });
  await choose(['5']);await tab('文本工具');
  const editor=node('5')+' '+slideTextEditor;
  await evaluate('(()=>{const n='+ui(node('5'))+';n.focus();n.dispatchEvent(new KeyboardEvent("keydown",{key:"F2",bubbles:true}))})()');
  await wait(editor,'edit native text');
  await evaluate(selectSlideText(ui(editor),0,7));await nextFrame();
  await commit('29-range',()=>tool('蓝色艺术字'),async(before,after)=>{
    const [first,next]=after['5'].runs;
    assert.equal(first[0],'Process');
    assert.equal(first[3],'#133E67');
    assert.equal(next[0],' check');
    assert.notEqual(next[3],'#133E67');
  });
  if(await evaluate('Boolean('+ui(editor)+')')) await commitSlideText(context);
  await choose(['6']);await tab('文本工具');
  await commit('31-edge',async()=>{
    await tool('文字轮廓');
    const form='.form-popover form';
    await wait(form,'text outline controls');
    await evaluate('(()=>{const f='+ui(form)+';const fields=f.querySelectorAll("input");fields[0].value="#9b188a";fields[1].value="2.5";f.requestSubmit()})()');
    await waitForForm();
  },async(before,after)=>assert.deepEqual(after['6'].runs[0].slice(2,5),['solid','#9B188A',2.5]));
  await commit('31-none',()=>tool('无文字轮廓'),async(before,after)=>assert.equal(after['6'].runs[0][2],'none'));
  await finish([29,31]);
}

export async function checkPptxShapeSampleDesktop(context) {
  const {evaluate,ui,mouseClick,shot,until,valueOf,call}=context;
  const {choose,tool,commit,finish,wait,nextFrame,status}=await shapeDriver(context,'shapeSample',pptxShapeThemeFixtures[0]);
  const {cancel}=pptxGuideDesktopDriver(context);
  const probe='[data-slide-color-probe]';
  const open=async(label)=>{
    await tool(label+'选项');
    const action='.office-slide-color-popover '+control('取色器');
    await wait(action,'available slide eyedropper');
    await mouseClick(action);
    await wait(probe,'current page picker active').catch(async error=>{
      await shot('pptx-shapeSample-debug');
      throw new Error(await evaluate('document.body.innerText.slice(-330)')+' '+error.message);
    });
  };
  const anchor=async()=>evaluate('(()=>{const r='+ui(node('3'))+'.getBoundingClientRect(),page='+ui(slide)+'.getBoundingClientRect();'+
    'return {x:r.left+r.width*.5,y:r.top+r.height*.5,left:page.left,top:page.top,width:page.width,height:page.height}})()');
  const point=async label=>{
    await open(label);
    const info=await anchor();
    const {x,y}=info;
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y,buttons:0});
    await until(()=>evaluate(ui(probe)+'?.textContent==="#B23E35"'),'live sample matches a themed swatch');
    await shot('pptx-shapeSample-'+(label==='形状填充'?'fill':'stroke'));
    for(const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{
      type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,
    });
    records.push(info);
  };
  const records=[];
  await choose(['2']);
  const initial=await status();
  await open('形状填充');await cancel();
  await until(()=>evaluate('!'+ui(probe)),'cancel local eyedropper');
  assert.equal((await status()).revision,initial.revision);
  await commit('07-picker',()=>point('形状填充'),async(_,after)=>assert.equal(after['2'].fill[1],'#B23E35'));
  await valueOf('.slide-status-tools input[data-zoom]','175%');
  await nextFrame();await nextFrame();
  await evaluate(ui(node('3'))+'.scrollIntoView({block:"center",inline:"center"})');
  await nextFrame();
  await commit('08-picker',()=>point('形状轮廓'),async(_,after)=>assert.equal(after['2'].line[1],'#B23E35'));
  assert.ok(records[1].width>records[0].width*1.25);
  assert.ok(Math.abs(records[0].left-records[1].left)>12);
  await finish([7,8],{records});
}

export async function checkPptxShapeTextPaintDesktop(context) {
  const {evaluate,ui,mouseClick,shot,until,valueOf,call,waitForForm}=context;
  const {read,choose,tool,commit,finish,wait,nextFrame,tab}=await shapeDriver(context,'shapeTextPaint',pptxShapeThemeFixtures[0]);
  await choose(['2']);
  const before=(await read())['2'];
  const inspect=async caption=>{
    await tab(caption);await nextFrame();
    const field=label=>ribbon+' [data-slide-format-input][aria-label="'+label+'"]';
    return evaluate('[ '+ui(field('字体'))+'.value,'+ui(field('字号'))+'.value,Array.from('+
      ui(ribbon+' .office-tool-group[aria-label="段落"]')+'.querySelectorAll("[data-office-command]"),c=>c.dataset.officeCommand)]');
  };
  const home=await inspect('开始'),text=await inspect('文本工具');
  assert.deepEqual(text,home);
  assert.deepEqual(text.slice(0,2),['Georgia','34']);
  assert.ok(text[2].length>=3);
  await shot('pptx-shapeTextPaint-text-tools');
  const highlight=()=>valueOf(ribbon+' input[aria-label="文字高亮"]','#ffe188');
  const gradient=async()=>{
    await tool('文字渐变');
    const form='.form-popover form';
    await wait(form,'glyph gradient options');
    await evaluate('(()=>{const f='+ui(form)+';const [a,b]=f.querySelectorAll("input");a.value="#196361";b.value="#d82588";f.requestSubmit()})()');
    await waitForForm();
  };
  await commit('30-highlight',highlight,async(_,next)=>assert.equal(next['2'].ink[0][6],'#FFE188'));
  await commit('30-gradient',gradient,async(_,next)=>{
    assert.equal(next['2'].ink[0][1],'gradient');
    assert.equal(next['2'].ink[0][6],'#FFE188');
  });
  await commit('30-new-highlight',()=>valueOf(ribbon+' input[aria-label="文字高亮"]','#dbf874'),async(_,next)=>{
    assert.equal(next['2'].ink[0][1],'gradient');
    assert.equal(next['2'].ink[0][6],'#DBF874');
  });
  const palette='.office-slide-color-popover ';
  const stroke=async key=>{
    await tool('文字轮廓颜色选项');
    const choice=palette+'[data-slide-color-swatch="'+key+'"]';
    await wait(choice,'outline swatch '+key);
    await nextFrame();
    await mouseClick(choice);
  };
  await commit('31-theme',()=>stroke('theme:accent1'),async(_,next)=>assert.equal(next['2'].ink[0][3],'accent1'));
  await commit('31-standard',()=>stroke('standard:#7030A0'),async(_,next)=>assert.equal(next['2'].ink[0][4],'#7030A0'));
  await commit('31-sample',async()=>{
    await tool('文字轮廓颜色选项');
    await mouseClick(palette+control('取色器'));
    await wait('[data-slide-color-probe]','sample glyph outline from paper');
    const point=await evaluate('(()=>{const r='+ui(node('3'))+'.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2}})()');
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{
      type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,
    });
  },async(_,next)=>{
    const ink=next['2'].ink[0];
    assert.equal(ink[4],'#B23E35');
    assert.equal(ink[1],'gradient');
    assert.equal(ink[6],'#DBF874');
  });
  assert.deepEqual((await read())['2'].fill,before.fill);
  await finish([28,30,31],{home,text});
}

export async function checkPptxShapeCaretDesktop(context) {
  const {evaluate,ui,shot,until}=context;
  const {read,choose,tool,commit,finish,wait,nextFrame,tab}=await shapeDriver(context,'shapeCaret',pptxShapeThemeFixtures[0]);
  const editor=node('2')+' '+slideTextEditor, initial=(await read())['2'];
  const position=()=>evaluate('(()=>{const host='+ui(editor)+';if(!host||document.activeElement!==host)return -1;'+
    'const selection=getSelection();if(!selection.isCollapsed||!host.contains(selection.anchorNode))return -2;'+
    'const r=document.createRange();r.selectNodeContents(host);r.setEnd(selection.anchorNode,selection.anchorOffset);return r.toString().length})()');
  await choose(['2']);
  await tab('文本工具');
  const captions=['蓝色形状样式','形状填充选项','形状轮廓选项','形状阴影'];
  for(const label of captions) assert.ok(await evaluate('!!'+ui(ribbon+' '+control(label)+':not(:disabled)')),label);
  await evaluate('(()=>{const n='+ui(node('2'))+';n.focus();n.dispatchEvent(new KeyboardEvent("keydown",{key:"F2",bubbles:true}))})()');
  await wait(editor,'edit inside title');
  await evaluate(selectSlideText(ui(editor),6,6));
  await nextFrame();
  await until(async()=>await position()===6,'set a precise title caret');
  await shot('pptx-shapeCaret-before');
  await commit('32',()=>tool('蓝色形状样式'),async(_,after)=>{
    assert.equal(after['2'].fill[1],'#27679D');
    assert.equal(after['2'].line[1],'#133E67');
    const current=(await read())['2'];
    assert.deepEqual(current.textBody,initial.textBody);
    await until(async()=>await position()===6,'preserve the insertion point after changing the enclosing box');
    return {caret:await position(),captions};
  });
  await finish([32]);
  assert.deepEqual((await read())['2'].textBody,initial.textBody);
}

async function testEffectGallery(context,glyph) {
  const {evaluate,ui,shot,mouseClick,mousePoint,call,until}=context;
  const name=glyph?'textEffectGallery':'shapeEffectGallery';
  const {choose,tool,commit,finish,wait,nextFrame,status,tab}=await shapeDriver(context,name);
  const rows=glyph?[
    [38,'阴影','右侧内阴影','innerShdw','[data-slide-text-effects~="innerShdw"]',{distance:4,direction:180,radius:2}],
    [39,'倒影','间隔浅倒影','reflection','[data-slide-text-effects~="reflection"]',{distance:4,startOpacity:38,endPosition:35}],
    [40,'发光','紫色大光晕','glow','[data-slide-text-effects~="glow"]',{color:'#9644CE',radius:14}],
    [41,'三维旋转','左上透视','rotation','[data-slide-text-rotation="22,32,0"]',{camera:'perspectiveFront',x:22,y:32}],
    ['42-arch','转换','跟随上弧','warp','[data-slide-word-art="textArchUp"]',{warp:'textArchUp'}],
    ['42-plain','转换','无转换','warp','',{warp:'textNoShape'}],
    ['42-wave','转换','波浪弯曲','warp','[data-slide-word-art="textWave1"]',{warp:'textWave1'}],
  ]:[
    [33,'阴影','上侧内阴影','innerShdw','[data-shape-inner-shadow]',{distance:3,direction:90,radius:3}],
    [34,'倒影','完整倒影','reflection','[data-shape-reflection]',{distance:8,startOpacity:75,endPosition:96}],
    [35,'发光','琥珀色光晕','glow','[data-shape-glow]',{color:'#ED8E16',radius:8}],
    [36,'柔化边缘','6 磅','softEdge','[data-shape-soft-edge]',{radius:6}],
    [37,'三维旋转','正交左转','rotation','[data-slide-three-dimensional="orthographicFront"]',{preset:'orthographicFront'}],
  ];
  const panel='.pptx-effect-presets';
  const preview=slide+' [data-slide-effect-preview="4"]';
  const move=async selector=>{
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(selector),buttons:0});
    await nextFrame();
  };
  const painted=(base,selector)=>evaluate('(()=>{const n='+ui(base)+';if(!n)return false;const q='+JSON.stringify(selector)+
    ';return q?n.matches(q)||!!n.querySelector(q):!n.querySelector("[data-slide-word-art]")})()');
  await choose(['4']);
  if(glyph) await tab('文本工具');
  for(const [code,category,label,kind,selector,expected] of rows) {
    const before=await status();
    await tool(glyph?'文字效果预设':'形状效果预设');
    const group=panel+' .pptx-effect-tab[aria-label="'+category+'"]';
    await wait(group,'open '+category);
    await move(group);
    const cell=panel+' .pptx-effect-tile[aria-label="'+label+'"]:not(:disabled)';
    await wait(cell,'present '+label);
    const choices=await evaluate('Array.from(document.querySelectorAll("'+panel+' .pptx-effect-tile"),'+
      'button=>({label:button.ariaLabel,width:button.querySelector(".pptx-effect-sample").offsetWidth}))');
    const count=choices.length;
    assert.ok(count>=3);
    assert.ok(choices.every(choice=>choice.width>=40));
    if(!['42-plain','42-wave'].includes(code)) {
      for(const alternative of choices.filter(item=>item.label!==label)) {
        await move(panel+' .pptx-effect-tile[aria-label="'+alternative.label+'"]');
        await wait(preview,'live alternative '+alternative.label);
        assert.equal(await evaluate(ui(node('4'))+'.style.opacity'),'0');
        await move(group);
        assert.equal(await evaluate('!!'+ui(preview)),false);
      }
    }
    await move(cell);
    await until(()=>painted(preview,selector),'hover '+label);
    assert.equal(await evaluate(ui(node('4'))+'.style.opacity'),'0');
    await shot('pptx-'+name+'-'+code+'-preview');
    await move(group);
    assert.equal(await evaluate('!!'+ui(preview)),false);
    assert.notEqual(await evaluate(ui(node('4'))+'.style.opacity'),'0');
    assert.equal((await status()).revision,before.revision);
    assert.equal((await status()).cursor,before.cursor);
    await commit(code,()=>mouseClick(cell),async(before,after)=>{
      const shape=after['4'],prev=before['4'];
      const source=kind==='rotation'?glyph?shape.rotation:shape.camera:kind==='warp'?shape:
        (glyph?shape.letters[0]:shape.shapes).find(item=>item.type===kind);
      assert.ok(source,JSON.stringify(shape));
      for(const [k,v] of Object.entries(expected)) assert.deepEqual(source[k],v);
      for(const key of ['width','height','left','top',...(glyph?['shapes','camera']:['letters','rotation','warp'])]) assert.deepEqual(shape[key],prev[key]);
      await until(()=>painted(node('4'),selector),'persist '+label+' on screen');
      assert.equal(await evaluate('!!'+ui(preview)),false);
      return {category,label,count,choices};
    });
  }
  await finish(glyph?[38,39,40,41,42]:[33,34,35,36,37]);
}
export const checkPptxShapeEffectGalleryDesktop=context=>testEffectGallery(context,false);
export const checkPptxTextEffectGalleryDesktop=context=>testEffectGallery(context,true);

export async function checkPptxGraphicInsertDesktop(context) {
  const {call,ui,hit,mouseClick,evaluate,shot,valueOf,waitForForm,until,project,saveDocument,reopenSavedOffice,savedChecklistSamples,passed}=context;
  const {deck,tool,tab,painted,wait,nextFrame,status}=await shapeDriver(context,'graphicInsert');
  const {history}=pptxGuideDesktopDriver(context);
  const path=join(project,file),original=readFileSync(path);
  const source=async()=>(await deck()).slides[0].elements;
  const object=async label=>(await source()).find(s=>s.name===label);
  const ink=async(id)=>{
    const picture=node(id)+' .slide-picture-frame img';
    return until(()=>evaluate('(()=>{const img='+ui(picture)+';if(!img?.complete || !img.naturalWidth)return;'+
      'const c=document.createElement("canvas"); c.width=c.height=128;const g=c.getContext("2d",{willReadFrequently:true});'+
      'g.drawImage(img,0,0,128,128);return Array.from(g.getImageData(64,64,1,1).data)})()'),'decode icon '+id);
  };
  const snapshot=async()=>{
    const shapes=await source();
    const icon=shapes.find(s=>s.name==='星形');
    const art=shapes.find(s=>s.name==='艺术字');
    const format=art?.textBody?.paragraphs[0].runs[0];
    return {order:shapes.map(s=>s.id),
      icon:icon && {type:icon.type,id:icon.id,vector:!!icon.pictureSources?.vector?.resourceId,bounds:icon.bounds,color:await ink(icon.id)},
      art:art && {type:art.type,id:art.id,warp:art.textBody.properties.textWarp.preset,text:art.text,
        color:format.color?.toUpperCase(),stroke:format.textOutline?.color?.toUpperCase(),shadow:format.textEffects?.find(item=>item.type==='outerShdw')},
    };
  };
  const commit=async(code,act,test)=>{
    const before=await snapshot(),prev=await status();
    await act();
    await until(async()=>(await status()).revision!==prev.revision,'apply '+code);
    await painted();
    assert.equal((await status()).cursor,prev.cursor+1);
    const after=await snapshot();
    await test(before,after);
    await shot('pptx-graphicInsert-'+code);
    for (const [label,expected] of [['撤销',before],['重做',after]]) {
      await history(label);
      await until(async()=>eq(await snapshot(),expected),label+' '+code);
      await painted();
    }
    steps.push({code,after});
  };
  const steps=[];
  const menu='.pptx-local-icons ';
  const tiles=()=>evaluate('Array.from(document.querySelectorAll("'+menu+'[role=menuitem]"),n=>n.ariaLabel)');
  await tab('插入');await tool('图标');
  await wait(menu+'input','search local vector icons');
  assert.equal((await tiles()).length,12);
  await mouseClick(menu+control('办公'));
  assert.deepEqual(await tiles(),['时钟','日历','文件夹','信封']);
  await mouseClick(menu+control('常用'));
  const search=menu+'input';
  await mouseClick(search);
  await call('Input.insertText',{text:'star'});
  assert.deepEqual(await tiles(),['星形']);
  await shot('pptx-graphicInsert-icon-picker');
  await commit('07-star',()=>mouseClick(menu+option('星形')),async(_,after)=>{
    assert.equal(after.icon.type,'image');assert.equal(after.icon.vector,true);
    assert.equal(after.icon.bounds.width,after.icon.bounds.height);
    assert.deepEqual(after.icon.color,[39,103,157,255]);
  });
  const star=(await object('星形')).id;
  const select=async label=>{
    if(!await evaluate('!!'+ui(node(star)+'.office-active-object'))) await hit('select svg',node(star));
    await tab(label);await nextFrame();
  };
  await select('图片工具');
  await commit('07-ink',async()=>{
    await tool('图标填充');
    const form='.form-popover form';
    await wait(form,'vector fill');
    await evaluate('(()=>{const f='+ui(form)+';f.querySelector("input").value="#e05c4f";f.requestSubmit()})()');
    await waitForForm();
  },async(_,after)=>assert.deepEqual(after.icon.color,[224,92,79,255]));
  await select('图片工具');
  await commit('07-width',()=>valueOf(ribbon+' input[aria-label="宽度 (厘米)"]','3.75'),
    async(_,after)=>assert.equal(after.icon.bounds.width,1350000));
  await select('对象格式');
  await commit('07-order',async()=>{
    await tool('图层顺序');
    await mouseClick(option('置于底层'));
  },async(_,after)=>assert.equal(after.order[0],star));
  await tab('插入');await tool('插入艺术字');
  const popup='.pptx-word-art-picker ';
  await wait(popup+'form','word art styles');
  assert.equal(await evaluate('document.querySelectorAll("'+popup+'.slide-style-text").length'),6);
  await mouseClick(popup+control('紫色艺术字'));
  await evaluate(ui(popup+'input[type=text]')+'.value="Flow control"');
  await valueOf(popup+'select','textArchDown');
  await shot('pptx-graphicInsert-art-picker');
  await commit('12-art',async()=>{
    await mouseClick(popup+'button[type=submit]');
    await waitForForm();
  },async(_,after)=>{
    assert.equal(after.art.warp,'textArchDown');
    assert.equal(after.art.text,'Flow control');
    assert.equal(after.art.stroke,'#492774');
    assert.equal(after.art.color,'#9A76C2');
    assert.equal(after.art.shadow.direction,45);
  });
  const art=(await object('艺术字')).id;
  await commit('12-rename',async()=>{
    await evaluate(ui(node(art))+'.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
    const editor=node(art)+' .document-inline-input';
    await wait(editor,'edit warped title');
    await evaluate('(()=>{const input='+ui(editor)+';input.value="Check flow";input.dispatchEvent(new KeyboardEvent("keydown",{key:"Enter",bubbles:true}))})()');
  },async(before,after)=>assert.deepEqual(after.art,{...before.art,text:'Check flow'}));
  const final=await snapshot();
  await saveDocument();
  const saved=readFileSync(path),archive=unzipSync(saved);
  assert.ok(Object.keys(archive).some(part=>part.endsWith('.svg')));
  assert.ok(Object.keys(archive).some(part=>part.endsWith('.png')));
  await reopenSavedOffice(file,slide);
  await hit('review the authored graphic and glyphs','.document-mode[aria-label="编辑"]');
  await painted();
  assert.deepEqual(await snapshot(),final);
  await shot('pptx-graphicInsert-cold');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'graphicInsert.pptx'));
    writeFileSync(join(savedChecklistSamples,'graphicInsert.json'),JSON.stringify({source:file,input:sha(original),steps,sha256:sha(saved)},null,2));
  }
  passed('U-D07','U-D12');
}

export const pptxHomeShapeFixtures=['pptx-19-object-clipboard-and-trigger.pptx'];
export async function checkPptxHomeShapePaintDesktop(context) {
  const {evaluate,ui,mouseClick,shot}=context;
  const {read,choose,tab,tool,wait,nextFrame,commit,finish}=await shapeDriver(context,'homeShapePaint',pptxHomeShapeFixtures[0]);
  const {cancel}=pptxGuideDesktopDriver(context);
  const initial=await read(),picker='.office-slide-color-popover ';
  const open=async(label)=>{
    await tool(label+'选项');
    await wait(picker+control('取色器'),'sample from actual slide');
    if(label==='形状填充') for(const more of ['渐变填充','图案填充','形状图片填充']) await wait(picker+control(more),more);
    await nextFrame();
  };
  const color=async key=>{
    const choice=picker+'[data-slide-color-swatch="'+key+'"]';
    await wait(choice,key);
    await mouseClick(choice);
  };
  await choose(['4']);await tab('开始');
  await open('形状填充');await shot('pptx-homeShapePaint-home');
  await commit('22-standard',()=>color('standard:#0070C0'),async(_,after)=>assert.equal(after['4'].fill[2],'#0070C0'));
  await choose(['5']);
  await open('形状填充');
  await commit('22-recent',()=>color('recent:#0070C0'),async(_,after)=>assert.equal(after['5'].fill[2],'#0070C0'));
  await open('形状填充');
  await commit('22-theme',()=>color('theme:accent2'),async(_,after)=>assert.deepEqual(after['5'].fill,['solid','accent2','#E97132']));
  await choose(['6']);await tab('开始');
  await commit('22-reuse',()=>mouseClick(ribbon+' input[aria-label="形状填充"]'),async(_,after)=>assert.equal(after['6'].fill[1],'accent2'));
  const arrows=async(ids,enabled,code)=>{
    await choose(ids);await tab('开始');
    await open('形状轮廓');
    await mouseClick(picker+control('轮廓样式'));
    for(const name of ['无线条','粗细','虚线','起点箭头','终点箭头']) await wait(option(name),name);
    for(const name of ['起点箭头','终点箭头']) assert.equal(await evaluate(ui(option(name))+'.disabled'),!enabled);
    await shot('pptx-homeShapePaint-'+code);
    if(!enabled){await cancel();await nextFrame()}
  };
  await arrows(['4'],false,'closed');
  await open('形状轮廓');
  await commit('23-line',()=>color('theme:accent3'),async(before,after)=>{
    assert.deepEqual(after['4'].outline.slice(1,3),['accent3','#196B24']);
    assert.deepEqual(after['4'].glyph,before['4'].glyph);
  });
  await arrows(['4','8'],false,'mixed');
  await arrows(['8'],true,'straight');
  await commit('23-end',async()=>{
    await mouseClick(option('终点箭头'));
    await wait(option('燕尾形'),'open arrow submenu');
    await mouseClick(option('燕尾形'));
  },async(_,after)=>assert.equal(after['8'].outline[4],'stealth'));
  await finish(['U-B22','U-B23']);
  assert.deepEqual((await read())['4'].textBody,initial['4'].textBody);
}
