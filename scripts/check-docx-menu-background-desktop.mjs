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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {characters,handbook} from './check-docx-character-width-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {chooseWorkbenchTheme} from './check-docx-visual-desktop.mjs';
export {handbook};

const modal='dialog.word-settings[open]';
const sample=modal+' .word-background-sample';
const paper='.document-body .office-page[data-document-page]';
const tab=name=>'.document-ribbon:not([hidden]) [data-office-tab="'+name+'"]';
const menu='.word-font-palette[role=dialog] ';
const printed='dialog.word-print-preview[open] .word-print-sheets .word-print-paper[data-word-print-page]';
const labels=['其他填充颜色…','取色器','渐变…','纹理…','图案…','图片…'];
const cases=['Solid','Drop','Gradient','Texture','Pattern','Photo'];

export async function checkPaperInk(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,mode=key.slice('nativeInsertPaper'.length);
  const {d,t,select,read,id,selector,note,relax}=await characters(c,key);
  const file=join(c.project,handbook[0]),input=readFileSync(file);
  const model=async()=>{
    const {pageBackground:color,pageBackgroundGradient:gradient,pageBackgroundImage:image}=await t.read({scope:'overview'});
    return {color,gradient,image,paragraph:await read()};
  };
  const theme=()=>c.evaluate('document.documentElement.dataset.theme');
  const original=await theme();
  let current=await model(),depth=(await d.status()).cursor;
  const wait=target=>c.until(async()=>(await d.status()).cursor===target,'paper history '+target);
  const action=async(tag,run)=>{
    const before=current;
    await run();await wait(depth+1);await relax();
    const after=await model();note(tag,{after});await c.shot(tag+'-paper');
    await d.history('撤销');await wait(depth);assert.deepEqual(await model(),before);
    await d.history('重做');await wait(++depth);assert.deepEqual(await model(),after);
    current=after;await relax();return after;
  };
  const escape=async()=>{
    await d.press('Escape','Escape',27);await relax();
    assert.equal((await d.status()).cursor,depth);
    assert.deepEqual(await model(),current);assert.deepEqual(readFileSync(file),input);
  };
  const paperStyles=()=>c.evaluate(`Array.from(document.querySelectorAll('${paper}'),p=>{
    const s=getComputedStyle(p),image=p.querySelector(':scope > .word-page-background-image');
    return {color:s.backgroundColor,gradient:s.backgroundImage,image:image&&{
      width:image.offsetWidth,height:image.offsetHeight,page:[p.clientWidth,p.clientHeight],
      loaded:image.tagName==='IMG'?image.complete&&image.naturalWidth>0:getComputedStyle(image).backgroundImage.startsWith("url("),
      repeat:getComputedStyle(image).backgroundRepeat,kind:image.tagName}};
  })`);
  const mounted=async tag=>{
    const styles=await c.until(async()=>{
      const rows=await paperStyles();
      return rows.length&&rows.every(r=>r.image?.loaded)&&rows;
    },'page pictures '+tag);
    note(tag+'-paint',{styles});await c.shot(tag+'-loaded');
    for(const {image}of styles){
      assert.ok(Math.abs(image.width-image.page[0])<2&&Math.abs(image.height-image.page[1])<2);
      assert.equal(image.kind,current.image.tile?'SPAN':'IMG');
      if(current.image.tile)assert.equal(image.repeat,'repeat');
    }
  };
  const index=cases.indexOf(mode);
  await select(2,5);
  if(index===1||index===3||index===4){
    const commands=[{kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{shading:{pattern:'clear',fill:'#FCF2D5'}}}];
    if(index===1)commands.push({kind:'word.setPageBackground',color:'#5C77B9'});
    await action('known-fill',()=>t.edit({kind:'document.batch',commands}));
  }
  const constant=current.paragraph;
  await runNativeMenu(c,key,async(press,rows,send)=>{
    const open=async()=>{
      await select(2,5);
      await press('背景',labels[index]);
      assert.deepEqual(rows('背景').map(r=>r.route.at(-1)),labels);
      if(index!==1&&index!==5)await d.observe(sample);
    };
    if(mode==='Drop'){
      await eyedropper(c,{d,open,select,selector,escape,action,note,relax,t,constant});
    }else if(mode==='Solid'){
      for(const phase of ['cancel','accept']){
        await open();await d.fill('color','#c8d9fa');await relax();
        assert.equal(await d.node(sample,'getComputedStyle(n).backgroundColor'),'rgb(200, 217, 250)');
        await c.shot('fill-'+phase);
        if(phase==='cancel')await escape();else await action('solid',d.submit);
      }
      assert.equal(current.color,'C8D9FA');
      const every=async()=>{
        const styles=await paperStyles();
        assert.ok(styles.length&&styles.every(row=>row.color==='rgb(200, 217, 250)'));return styles;
      };
      const base=await every();
      const alt=original==='light'?'dark':'light';
      await chooseWorkbenchTheme(c,alt);await relax();
      note('switch-theme',{original,alt,styles:await every()});await c.shot('other-theme');
      await chooseWorkbenchTheme(c,original);await relax();
      await send('文件/打印预览');await d.observe(printed);
      const control='dialog.word-print-preview[open] [data-word-print-option=background]';
      const colors=()=>c.evaluate(`Array.from(document.querySelectorAll('${printed}'),n=>getComputedStyle(n).backgroundColor)`);
      const white=await colors();assert.equal(white.length,base.length);
      assert.ok(white.every(x=>x==='rgb(255, 255, 255)'));
      await c.shot('print-off');await d.click(control);await relax();
      const filled=await colors();assert.deepEqual(filled,base.map(row=>row.color));
      note('print',{white,filled});await c.shot('print-on');await escape();
    }else if(mode==='Gradient'){
      await open();
      await d.fill('start','#e5dff1');await d.fill('end','#a4d5e3');
      const css=()=>d.node(sample,'getComputedStyle(n).backgroundImage');
      await d.fill('angle',45);const tilted=await css();
      await d.fill('angle',90);const horizontal=await css();
      assert.notEqual(tilted,horizontal);await c.shot('gradient-preview');
      await action('gradient',d.submit);
      assert.equal(current.color,'E5DFF1');assert.deepEqual(current.gradient,{angle:90,endColor:'A4D5E3'});
      const styles=await paperStyles();note('gradient-paint',{tilted,horizontal,styles});
      assert.ok(styles.length&&styles.every(row=>row.gradient===horizontal));
    }
    else if(mode==='Pattern'||mode==='Texture'){
      const pattern=mode==='Pattern';
      const image=async()=>d.node(sample,`(async()=>{
        const style=getComputedStyle(n),pic=new Image();
        pic.src=style.backgroundImage.slice(5,-2);await pic.decode();
        const canvas=document.createElement('canvas');canvas.width=canvas.height=pic.width;
        const g=canvas.getContext('2d');g.drawImage(pic,0,0);
        return {width:pic.width,points:[[0,0],[0,4],[4,4],[0,pic.height-1]].map(([x,y])=>[...g.getImageData(x,y,1,1).data])};
      })()`);
      await open();await d.fill('color','#faf6fb');await d.fill('ink','#abc2d3');
      await d.fill('tile',pattern?'lines':'weave');await d.fill('scale','50');
      const first=await image();await c.shot('small');
      await d.fill('tile',pattern?'grid':'paper');await d.fill('scale','200');
      const final=await image();await c.shot('larger');note('swatches',{first,final});
      assert.equal(final.width,first.width*4);assert.notDeepEqual(final.points,first.points);
      await action('tile',d.submit);assert.equal(current.image.tile,true);await mounted('tile');
      assert.equal(current.paragraph.paragraphFormat.shading.fill,'#FCF2D5');
    }else if(mode==='Photo'){
      const name='docx-72-berth-route.png',dir=join(c.project,'files'),path=join(dir,name);
      copyFileSync(join(c.mediaFixture,'__echoink_document_fixtures__','docx',name),path);
      const choose=async cancel=>{
        await open();await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'image file chooser');
        await c.evaluate('(()=>{const t='+c.pickerAddress+';t.value='+JSON.stringify(dir)+';t.form.requestSubmit()})()');
        await c.waitForFolder(dir);if(cancel){await escape();return}
        await c.evaluate(c.pickerRow(path)+'.click();'+c.pathPicker+'.querySelector(".path-picker-accept").click()');
        await d.observe(sample);
      };
      await choose(true);
      for(const mode of ['tile','frame']){
        await choose(false);
        await d.fill('backgroundMode',mode);
        const css=await d.node(sample,'n.style.backgroundSize');
        note('photo-'+mode,{css});await c.shot(mode+'-preview');
        await action('photo-'+mode,d.submit);assert.equal(current.image.tile,mode==='tile');await mounted(mode);
      }
    }
  });
  if(mode!=='Drop')assert.deepEqual(current.paragraph,constant);
  await t.pages('before-save');await t.reopen();await t.pages('reopened');
  assert.deepEqual(await model(),current);assert.equal(await theme(),original);
  if(current.image)await mounted('reopened');
  else note('reopened',{styles:await paperStyles()});
  const saved=unzipSync(readFileSync(file));
  if(mode==='Pattern'||mode==='Texture'){
    const resource=await loadImage(saved[current.image.resourceId]);
    assert.equal(resource.width,mode==='Texture'?80:24);
    const canvas=createCanvas(resource.width,resource.height),g=canvas.getContext('2d');g.drawImage(resource,0,0);
    const rgb=(x,y)=>[...g.getImageData(x,y,1,1).data];
    const points=[rgb(0,3),rgb(3,0),rgb(3,3),rgb(3,7)];note('saved-tile',{points,size:resource.width});
    if(mode==='Pattern'){
      assert.deepEqual(points[0],[171,194,211,255]);assert.deepEqual(points[0],points[1]);
      assert.deepEqual(points[2],[250,246,251,255]);
    }else assert.notDeepEqual(points[1],points[3]);
  }else if(mode==='Photo')assert.deepEqual(Buffer.from(saved[current.image.resourceId]),readFileSync(join(c.project,'files','docx-72-berth-route.png')));
  await c.shot('reopened');
  c.passed('UI-N'+(211+index),...(mode==='Drop'?['UI-H032','UI-L038']:[]));
}

async function eyedropper(c,{d,open,select,selector,escape,action,note,relax,t,constant}){
  await c.call('Emulation.clearDeviceMetricsOverride');await relax();
  const known='#5C77B9',shading='#FCF2D5';
  const start=async(mode,stage)=>{
    const font=mode==='font';
    if(mode==='native')await open();
    else{
      assert.equal(await select(2,5),'观测站');
      if(!font)await d.click(tab('layout'));
      await d.tool(font?'字体颜色选项':'背景');
      const drop=menu+'button[aria-label="取色器"]';
      await d.observe(drop+' .icon');
      assert.match(await d.node(drop+' .icon','n.style.getPropertyValue("--icon")'),/pipette.svg/);
      await d.node(drop,'n.scrollIntoView({block:"nearest",behavior:"instant"})');await relax();
      await c.shot(mode+'-menu-'+stage);await d.click(drop);
    }
    await d.observe('.document-body[data-word-clipping=color]');
    const point=await d.node(selector,`(()=>{
      const r=n.getBoundingClientRect(),page=n.closest('.office-page'),p=page.getBoundingClientRect();
      return {x:Math.round(${font?'p.left+23':'r.right-21'}),y:Math.round((r.top+r.bottom)/2),cursor:getComputedStyle(page).cursor};
    })()`);
    assert.equal(point.cursor,'crosshair');
    const {x,y}=point;
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
    const color=await c.until(async()=>{
      const value=await d.node('.word-color-sample','n?.textContent');
      return /^#[0-9A-F]{6}$/u.test(value)&&value;
    },'color preview');
    note(mode+'-preview-'+stage,{color,point});await c.shot(mode+'-preview-'+stage);
    assert.equal(color,font?known:shading);return {x,y};
  };
  const ended=async()=>{
    assert.ok(!await c.evaluate('Boolean(document.querySelector(".word-color-sample,[data-word-clipping]"))'));
    assert.notEqual(await d.node(paper,'getComputedStyle(n).cursor'),'crosshair');
  };
  for(const mode of ['font','paper','native']){
    if(mode==='native')await action('reset-page',()=>t.edit({kind:'word.setPageBackground',color:known}));
    await start(mode,'cancel');await escape();await ended();
    const at=await start(mode,'apply');
    const after=await action(mode,async()=>{
      for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
        {type,...at,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    });
    await ended();
    assert.equal(after.color,mode==='font'?known.slice(1):shading.slice(1));
    assert.deepEqual(after.paragraph.paragraphFormat,constant.paragraphFormat);
    assert.equal(after.paragraph.text,constant.text);
    const runs=after.paragraph.runs;
    assert.deepEqual(runs.map(r=>r.text),['北湾','观测站','运行手册']);
    assert.deepEqual(runs.map(r=>r.color),[constant.runs[0].color,known,constant.runs[0].color]);
  }
}
