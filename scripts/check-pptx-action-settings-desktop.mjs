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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {tableDriver} from './check-pptx-table-menu-desktop.mjs';

const name='pptx-104-authored-click-actions.pptx',snd='ppt/media/hyperlink-cue.wav';
export const drawingActionSettingsFixtures=['regressions/'+name];
const page='.document-body .slide-surface:not([hidden])[data-document-page="1"]';
const show='.office-slideshow[open]',stage=show+' .office-slideshow-stage';
const form='.form-popover form';
const ribbon='.document-ribbon:not([hidden]) ';
const button=name=>'button[aria-label="'+name+'"]';
const control=event=>form+' [data-action-trigger="'+event+'"]';
const audio=event=>form+' [data-action-sound="'+event+'"]';
const address=event=>form+' input[aria-label="'+(event==='click'?'单击时':'鼠标悬停时')+'地址"]';
const preview=id=>stage+' [data-presentation-shape="'+id+'"]';
const shape=id=>page+' [data-slide-shape="'+id+'"]';

function actionWitnesses(file){
  const parts=unzipSync(readFileSync(file)),slide='ppt/slides/slide1.xml';
  let xml=strFromU8(parts[slide]);
  for(const [id,value] of [['3','macro?name=ArchivedAction'],['5','ole?verb=0']]){
    const pattern=new RegExp('(<p:cNvPr id="'+id+'" [^>]+>)','u');
    assert.match(xml,pattern);
    xml=xml.replace(pattern,'$1<a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" action="ppaction://'+value+'"/>');
  }
  parts[slide]=strToU8(xml);writeFileSync(file,zipSync(parts));
}
const brief=action=>action?[action.kind,action.jump??action.target??action.relationshipTarget??null,action.rawAction??null,
  action.tooltip??null,action.sound?.resourceId??null]:null;
const state=shapes=>Object.fromEntries(shapes.map(s=>[s.id,[brief(s.clickAction),brief(s.hoverAction)]]));

export async function checkPptxDrawingActionSettingsDesktop(context){
  const {project,ui,evaluate,mouseClick,until,waitForForm,shot,call,valueOf,mousePoint}=context;
  actionWitnesses(join(project,name));
  const {wait,tab,tool,commit,finish,status,current,nextFrame}=await tableDriver(context,'drawingSettings',name,1,state);
  const original=await current(),inert={};
  const select=async id=>{
    const target=ui(shape(id));
    await evaluate('void '+target+'.scrollIntoView({block:"center"})');
    await nextFrame();
    const point=await evaluate('(()=>{const e='+target+',b=e.getBoundingClientRect();'+
      'for(const px of [.04,.1,.2,.3,.4,.5,.65,.8])for(const py of [.48,.26,.76]){const x=b.x+px*b.width,y=b.y+py*b.height;'+
      'if(e.contains(document.elementFromPoint(x,y)))return {x,y}}})()');
    if(point){
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    }else await context.hit('choose '+id,shape(id));
    await wait(shape(id)+'.office-active-object','choose '+id);
    await tab('插入');await nextFrame();
  };
  const start=async()=>{
    await tool('动作设置');await wait(control('click'),'choose click operation');
  };
  const dismiss=async()=>{
    await mouseClick(form+' '+button('取消'));await until(()=>evaluate('!'+ui(form)),'dismiss settings');
  };
  const submit=async()=>{
    await mouseClick(form+' button[type="submit"]');await waitForForm();
  };
  await tab('插入');
  for(const label of ['动作设置','对象超链接'])assert.equal(await evaluate(ui(ribbon+button(label))+'.disabled'),true,label);
  const first=await status();
  for(const [id,kind,expected] of [['7','program','https://example.invalid'],['3','macro','ArchivedAction'],['5','ole','ppaction://ole']]){
    await select(id);await start();
    const witness=await evaluate('(()=>{const s='+ui(control('click'))+',f='+ui(form)+';return {selection:s.value,'+
      'forbidden:Array.from(s.options,o=>o.disabled?o.value:null).filter(Boolean),address:f.querySelector("input[disabled]:not([aria-label$=地址])")?.value}})()');
    assert.equal(witness.selection,'keep');
    assert.deepEqual(witness.forbidden,['program','macro','ole']);
    assert.ok(witness.address.includes(expected),JSON.stringify(witness));
    inert[kind]=witness;
    await shot('pptx-drawingSettings-'+kind);await dismiss();
  }
  assert.deepEqual(await current(),original);assert.equal((await status()).revision,first.revision);
  await select('6');await start();
  assert.equal(await evaluate(ui(audio('click'))+'.value'),snd);
  assert.equal(await evaluate(ui(control('hover'))+'.value'),'lastSlide');
  await shot('pptx-drawingSettings-imported');await dismiss();
  await select('2');
  await commit('D27-both',async()=>{
    await start();
    assert.equal(await evaluate(ui(control('click'))+'.value'),'257');
    assert.equal(await evaluate(ui(control('hover'))+'.value'),'');
    await valueOf(control('hover'),'nextSlide');
    await submit();
  },async(before,after)=>{
    assert.deepEqual(after['2'][0],before['2'][0]);assert.equal(after['2'][1][1],'nextSlide');
    return after['2'];
  });
  await commit('D26-clear',async()=>{
    await start();await valueOf(control('click'),'');
    assert.equal(await evaluate(ui(audio('click'))+'.disabled'),true);
    await submit();
  },async(before,after)=>{
    assert.equal(after['2'][0],null);assert.deepEqual(after['2'][1],before['2'][1]);
    return after['2'];
  });
  await commit('D31-cue',async()=>{
    await start();
    await valueOf(control('hover'),'');await valueOf(control('click'),'nextSlide');
    await valueOf(audio('click'),snd);await submit();
  },async(_,after)=>{
    assert.deepEqual(after['2'],[['relative','nextSlide','ppaction://hlinkshowjump?jump=nextslide',null,snd],null]);
    return after['2'];
  });
  await select('4');
  await commit('D27-url',async()=>{
    await start();await valueOf(control('click'),'address');await wait(address('click'),'enter address');
    await valueOf(address('click'),'https://example.invalid/links#entry');await submit();
  },async(_,after)=>{
    assert.equal(after['4'][0][1],'https://example.invalid/links#entry');return after['4'];
  });
  await commit('D20-bookmark',async()=>{
    await tool('对象超链接');await wait(form+' select','change the URL to a slide bookmark');
    await valueOf(form+' select','257');await submit();
  },async(_,after)=>{
    assert.deepEqual(after['4'][0].slice(0,2),['slide','ppt/slides/slide2.xml']);return after['4'];
  });
  await commit('D20-file',async()=>{
    await tool('对象超链接');await wait(form+' input','edit object hyperlink');
    assert.equal(await evaluate(ui(form+' select')+'.value'),'257');
    await valueOf(form+' select','');
    await valueOf(form+' input','/tmp/report copy.pdf');
    await submit();
  },async(_,after)=>{
    assert.equal(after['4'][0][1],'file:///tmp/report%20copy.pdf');return after['4'];
  });
  const play=async label=>{
    await tab('放映');await tool('从头放映');
    await wait(preview('7'),'action preview');
    for(const id of ['7','3','5','4'])assert.equal(await evaluate(ui(preview(id))+'.getAttribute("role")'),null);
    const target=label==='hover'?'6':'2';
    await evaluate('(()=>{window.actionPlayed=0;'+ui(show+' .office-slideshow-action-audio')+'.addEventListener("playing",()=>window.actionPlayed++)})()');
    if(label==='hover')await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(preview(target))});
    else await mouseClick(preview(target));
    await until(()=>evaluate(ui(stage)+'.dataset.slideId==="257"'),'show action target');
    if(label!=='hover')await until(()=>evaluate('window.actionPlayed===1'),'play one WAV cue');
    await shot('pptx-drawingSettings-'+label);
    await mouseClick(show+' '+button('关闭'));await until(()=>evaluate('!'+ui(show)),'close show');
    await mouseClick('.office-nav [data-slide-number="1"]');await wait(shape('2'),'return to editor');
  };
  await play('click');await play('hover');
  await finish([],inert,(changed,before,after)=>{
    assert.deepEqual(changed.sort(),['ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide1.xml']);
    assert.equal(Buffer.compare(before[snd],after[snd]),0);
    const xml=strFromU8(after['ppt/slides/slide1.xml']);
    assert.equal(xml.match(/<a:snd\b/gu)?.length,2);
    for(const value of ['macro?name=ArchivedAction','program','ole?verb=0','hlinkfile'])assert.ok(xml.includes('ppaction://'+value));
    assert.ok(strFromU8(after['ppt/slides/_rels/slide1.xml.rels']).includes('file:///tmp/report%20copy.pdf'));
  });
  await play('cold');
  await select('4');await start();assert.equal(await evaluate(ui(address('click'))+'.value'),'file:///tmp/report%20copy.pdf');await dismiss();
  context.passed('U-D19','U-D26','U-D27','U-D28','U-D29','U-D30','U-D31');
}
