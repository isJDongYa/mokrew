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
import { benchTab, hash, prepare, press, taggedGrid } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action,stage} from './check-pdf-core-metrics-desktop.mjs';
import {key,gesture,historyStep,exposePdfRibbonCommand as expose} from './check-pdf-local-desktop.mjs';
export {taggedGrid};

const file='pdf-ui-visual-native-backgrounds-20261210.pdf';
export const fixtures=[file];
const ribbon='.document-ribbon:not([hidden]) ';
const groupSlot=ribbon+'.office-group-slot';
const popup='.office-group-popup';
const noPromotion=value=>assert.doesNotMatch(JSON.stringify(value),/购买|订阅|会员|皇冠|限免|到期|试用|升级|解锁更多|👑|\b(?:trial|premium|subscribe|purchase|crown)\b/iu);
const attrs=`n=>({
  name:n.getAttribute('aria-label')||n.innerText||n.placeholder,
  command:n.dataset.officeCommand, title:n.getAttribute('title'),hint:n.dataset.hint??n.closest('[data-hint]')?.dataset.hint,
  keys:n.getAttribute('aria-keyshortcuts'),disabled:n.matches(':disabled,[aria-disabled="true"]'),
  hidden:!n.offsetWidth,role:n.getAttribute('role')||n.tagName
})`;
async function inspect(ctx,compact){
  const {ui,until,evaluate,call,savedChecklistSamples}=ctx;
  const {record,path,source,status}=await prepare(ctx,compact,file);
  const before=await status(),results=[];
  const frame=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const controls=selector=>evaluate(`Array.from(${ui(selector)}.querySelectorAll('button,select,input,textarea,[role=button]'),${attrs})`);
  const snapshot=async selector=>{
    const items=await controls(selector);
    const links=await evaluate(`Array.from(${ui(selector)}.querySelectorAll('a[href],.badge,[class*=crown],[data-promoted]'),n=>n.outerHTML)`);
    assert.deepEqual(links,[]);
    noPromotion(items);
    const {nodes}=await call('Accessibility.getFullAXTree');
    const names=new Set(nodes.filter(n=>!n.ignored).map(n=>n.name?.value));
    for(const item of items)if(!item.hidden) {
      item.accessible=names.has(item.name);
      if(!item.name||!item.accessible)console.log('missing name',selector,item);
    }
    return items;
  };
  const tabs=['开始','编辑','页面','批注','工具','填写并签名','保护','转换'];
  await record('ribbon-before');
  await call('Accessibility.enable');
  try{
    for(const [t,tab] of tabs.entries()){
      await benchTab(ctx,tab);
      await frame();
      const groups=await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(groupSlot)}),slot=>({
        title:slot.querySelector('[role=group]').getAttribute('aria-label'),mode:slot.dataset.officeGroup
      }))`);
      console.log('ribbon',tab,groups);
      assert.ok(groups.length);
      if(t===0)assert.ok(groups.some(g=>g.title==='插入'));
      const header=(await controls(ribbon.trim())).filter(item=>!item.hidden);
      noPromotion([groups,header]);
      await record('ribbon-tab-'+t,undefined,{tab,groups,header});
      for(const [g,{title,mode}] of groups.entries()){
        const slot=groupSlot+':nth-child('+(g+1)+') .office-tool-group';
        const expected=await controls(slot);
        if(mode==='hidden'){
          await press(ctx,ribbon+'.office-group-overflow');
          await press(ctx,'[role=menuitem][aria-label='+JSON.stringify(title)+']');
        }else if(mode==='compact'){
          await press(ctx,ribbon+'.office-group-trigger[aria-label='+JSON.stringify(title)+']');
        }else assert.equal(mode,'inline');
        const selector=mode==='inline'?slot:popup+' .office-tool-group';
        await until(()=>evaluate('!!'+ui(selector)+'?.offsetWidth'),'mounted '+title);
        const actual=await snapshot(selector);
        const identity=items=>items.map(({name,command,disabled})=>[name,command,disabled]);
        assert.deepEqual(identity(actual),identity(expected));
        const group={tab,title,mode,actual};
        results.push(group);
        writeFileSync(join(savedChecklistSamples,'ribbon.json'),JSON.stringify(results,null,2));
        if(mode!=='inline'){
          await record('ribbon-group-'+t+'-'+g,undefined,group);
          await key(ctx,'Escape',27);
          await until(()=>evaluate('!'+ui(popup)),'back to ribbon from '+title);
        }
      }
    }
  }finally{await call('Accessibility.disable')}
  const commands=results.flatMap(g=>g.actual.filter(n=>!n.hidden));
  assert.ok(commands.length>100,commands.length+' controls');
  if(compact)assert.ok(results.some(g=>g.mode==='hidden'));
  assert.deepEqual(commands.filter(n=>!n.name||!n.accessible),[]);
  await record('ribbon-after',undefined,{count:commands.length});
  assert.deepEqual(await status(),before);
  assert.equal(hash(readFileSync(path)),source);
}
export const ribbonWide=ctx=>inspect(ctx,false);
export const ribbonCompact=ctx=>inspect(ctx,true);

async function search(ctx,compact){
  const {ui,evaluate,until,call}=ctx;
  const {record,path,source,status}=await prepare(ctx,compact,file);
  const before=await status();
  await record('find-before');
  for(const [term,title,target] of [
    ['水印','添加文字水印','.pdf-decoration-form'],
    ['拼版','页面拼版','dialog.pdf-print-preview[open] [aria-label="页面拼版"]'],
    ['转换','批量转换','.pdf-office-batch[open]'],
    ['识别','扫描识别','.pdf-ocr-panel select[aria-label="识别语言"]'],
  ]){
    await press(ctx,ribbon+action('查找命令'));
    const field='.office-command-search input[type=search]';
    await until(()=>evaluate('document.activeElement === '+ui(field)),'focus command search');
    await call('Input.insertText',{text:term});
    const match='.office-command-result[aria-label='+JSON.stringify(title)+']:enabled';
    await until(()=>evaluate('!!'+ui(match)),title+' command found');
    const matches=await evaluate(`Array.from(document.querySelectorAll('.office-command-result'),${attrs})`);
    noPromotion(matches);
    assert.equal(await evaluate("document.querySelectorAll('.office-command-search a[href]').length"),0);
    await record('find-'+term,undefined,{term,title,matches});
    await press(ctx,match);
    await until(()=>evaluate('!!'+ui(target)+'?.offsetWidth'),'open '+title);
    assert.equal(await evaluate('!!'+ui('.office-group-popup')),false,'search result left a folded group over '+title);
    await record('opened-'+term,undefined,{term,title,target});
    if(term==='识别')await press(ctx,'.office-properties .office-side-title '+action('关闭窗格'));
    else await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(target)+'?.offsetWidth'),'dismiss '+title);
    assert.deepEqual(await status(),before);
  }
  await record('find-after');
  assert.equal(hash(readFileSync(path)),source);
}
export const searchWide=ctx=>search(ctx,false);
export const searchCompact=ctx=>search(ctx,true);

async function point(ctx,x,y){
  const {ui,evaluate}=ctx;
  const r=await evaluate(ui(stage(1)+' .pdf-surface')+'.getBoundingClientRect().toJSON()');
  return {x:r.left+r.width*x,y:r.top+r.height*y};
}
async function menu(ctx,location){
  const {call,until,ui,evaluate}=ctx;
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
    type,...location,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1,
  });
  await until(()=>evaluate('!!'+ui('[role=menuitem]')),'right-click menu').catch(async error=>{
    await ctx.shot('pdf-missing-right-click');
    console.log(await evaluate('document.elementFromPoint('+location.x+','+location.y+')?.outerHTML.slice(0,320)'));throw error;
  });
  const options=await evaluate("Array.from(document.querySelectorAll('[role=menuitem]'),node=>node.getAttribute('aria-label'))");
  noPromotion(options);
  return options;
}
const entry=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']:enabled';
const escape=async ctx=>{
  await key(ctx,'Escape',27);
  if(await ctx.evaluate('!!'+ctx.ui(popup)))await key(ctx,'Escape',27);
};
async function book(ctx,compact){
  const {evaluate,until,ui}=ctx;
  const {record,status,path,source}=await prepare(ctx,compact,taggedGrid[0]);
  const before=await status();
  const size='页面尺寸',table='识别并编辑表格';
  const close=async selector=>{
    await escape(ctx);
    await until(()=>evaluate('!'+ui(selector)),'leave '+selector);
  };
  const review='dialog.pdf-table-review[open]';
  const sizeForm='.form-popover input[aria-label="宽度（页面单位）"]';
  const measure=async()=>{
    await until(()=>evaluate('!!'+ui(sizeForm)),'size of selected page');
    return evaluate("Array.from(document.querySelectorAll('.form-popover input'),n=>[n.getAttribute('aria-label'),n.value])");
  };
  const overlay=async()=>{
    await until(()=>evaluate(ui(review+' img')+'?.naturalWidth>0'),'real table proof image');
    await press(ctx,review+' .pdf-review-cell[data-table="1"][data-row="3"][data-column="2"]');
    return evaluate(`(()=>{
      const dlg=${ui(review)};
      return {title:dlg.getAttribute('aria-label'),grid:dlg.querySelector('.pdf-review-summary').innerText,
        selected:dlg.querySelector('.pdf-review-chosen').innerText,fields:Array.from(dlg.querySelectorAll('input,select'),n=>[n.getAttribute('aria-label'),n.value,n.disabled])};
    })()`);
  };
  await record('page-menu-before');
  await benchTab(ctx,'页面');
  await press(ctx,await expose(ctx,size));
  const dimension=await measure();
  await record('ribbon-dimensions',undefined,{dimension});
  await close(sizeForm);
  const blank=await point(ctx,.90,.92);
  await gesture(ctx,blank);
  const options=await menu(ctx,blank);
  assert.ok(options.includes(size)&&options.includes(table));
  await record('page-selected-menu',blank,{options});
  await press(ctx,entry(size));
  assert.deepEqual(await measure(),dimension);
  await record('menu-dimensions',undefined,{dimension});
  await close(sizeForm);
  await benchTab(ctx,'编辑');
  await press(ctx,await expose(ctx,table));
  const overlayState=await overlay();
  assert.match(overlayState.selected,/24/u);
  await record('ribbon-grid',undefined,{overlayState});
  await close(review);
  const cell=await until(()=>evaluate(`(()=>{
    const node=Array.from(document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]')).find(n=>n.textContent.trim()==='24');
    const box=node?.getBoundingClientRect();
    if(box?.width)return {x:box.left+box.width/2,y:box.top+box.height/2};
  })()`),'original numeric table cell');
  await gesture(ctx,cell);
  const choices=await menu(ctx,cell);
  assert.ok(choices.includes(table)&&choices.includes('预览表格转 Excel'));
  const editors=await evaluate('Object.keys(JSON.parse(document.documentElement.dataset.documentEditors))');
  const canConvert=await evaluate('Boolean('+ui(entry('预览表格转 Excel'))+')');
  assert.equal(canConvert,editors.includes('xlsx'));
  await record('table-selected-menu',cell,{choices,editors,canConvert});
  await press(ctx,entry(table));
  assert.deepEqual(await overlay(),overlayState);
  await record('menu-grid',undefined,{overlayState});
  await close(review);
  assert.deepEqual(await status(),before);
  assert.equal(hash(readFileSync(path)),source);
  await record('page-menu-after');
  await benchTab(ctx,'转换');
  const disabled=await until(()=>evaluate('('+ui(ribbon+action('批量转换'))+' ? {value:'+ui(ribbon+action('批量转换'))+'.disabled} : null)'),
    'check installed Office targets for batch conversion');
  assert.equal(disabled.value,!editors.some(name=>['docx','xlsx','pptx'].includes(name)));
  await record('batch-availability',undefined,{editors,disabled:disabled.value});
}
export const pageWide=ctx=>book(ctx,false);
export const pageCompact=ctx=>book(ctx,true);

const canal='pdf-57-canal-shared-image-occurrences.pdf';
export const imageFixtures=[canal];
async function image(ctx,compact){
  const {ui,evaluate,until}=ctx;
  const {record,status,path,source,query}=await prepare(ctx,compact,canal);
  const before=await status();
  const objects=await query('objects',{page:1});
  const crop='在页上裁剪图片';
  const where=await point(ctx,287/520,1-206/370);
  const layer=stage(1)+' .pdf-image-crop-editor';
  const read=async()=>{
    const area=await until(()=>evaluate(`(()=>{
      const frame=${ui(layer)};
      const b=frame?.querySelector('.pdf-image-crop-window')?.getAttribute('points');
      if(!b)return;
      return {points:b,grips:Array.from(frame.querySelectorAll('[data-pdf-crop-grip]'),n=>n.dataset.pdfCropGrip)};
    })()`),'actual image crop controls');
    assert.ok(area.grips.length>=8);
    return area;
  };
  await record('image-menu-before');
  await gesture(ctx,where);
  await until(()=>evaluate('!!'+ui('.pdf-image-transform')),'select known image');
  const items=await menu(ctx,where);
  assert.ok(items.includes(crop)&&items.includes('替换图片'));
  await record('image-menu',where,{items});
  await press(ctx,entry(crop));
  const expected=await read();
  await record('menu-crop',where,{expected});
  await escape(ctx);
  await until(()=>evaluate('!'+ui(layer)),'exit crop');
  await gesture(ctx,where);
  await benchTab(ctx,'图片格式');
  await press(ctx,await expose(ctx,crop));
  assert.deepEqual(await read(),expected);
  await record('ribbon-crop',where,{expected});
  await escape(ctx);
  await until(()=>evaluate('!'+ui(layer)),'exit image crop');
  assert.deepEqual(await status(),before);
  assert.deepEqual(await query('objects',{page:1}),objects);
  assert.equal(hash(readFileSync(path)),source);
  await record('image-menu-after');
}
export const imageWide=ctx=>image(ctx,false);
export const imageCompact=ctx=>image(ctx,true);

const sourceText='UPPER RED TIDE LOWER';
const sample='pdf-50-canal-native-links-bookmarks-and-text.pdf';
export const textFixtures=[sample];
async function text(ctx,compact) {
  const {ui,evaluate,until,host,activeDocument,hit}=ctx;
  const {record,status,persist}=await prepare(ctx,compact,sample);
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].textItems;
  const current=async()=> (await read()).find(n=>n.text===sourceText);
  const from=sourceText.indexOf('RED'),to=from+3;
  const range=async()=>{
    const spot=await until(()=>evaluate(`(()=>{
      const run=Array.from(document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]')).find(n=>n.textContent===${JSON.stringify(sourceText)});
      if(!run?.offsetWidth)return;
      const r=document.createRange();r.setStart(run.firstChild,${from});r.setEnd(run.firstChild,${to});
      const box=r.getBoundingClientRect();
      return {x:box.left+box.width/2,y:box.top+box.height/2,start:box.left+.3,end:box.right-.3};
    })()`),'source RED');
    await gesture(ctx,{x:spot.start,y:spot.y},{x:spot.end,y:spot.y},true);
    await until(()=>evaluate("getSelection().toString()==='RED'"),'native three-glyph range').catch(async e=>{
      console.log('selected range',await evaluate('getSelection().toString()'));await ctx.shot('menu-range-missing');throw e;
    });
    return {x:spot.x,y:spot.y};
  };
  const compare=async()=>{
    const row=await until(async()=>(await read()).find(n=>n.text==='RED' && n.editorAppearance?.bold),'only RED receives bold');
    assert.ok((await read()).some(n=>n.text.includes('UPPER')&&!n.editorAppearance.bold));
    return [row.text,row.fontSize,row.editorAppearance.bold,row.editorAppearance.italic];
  };
  const before=await current();
  assert.ok(before&&!before.editorAppearance.bold);
  await record('text-menu-before');
  const where=await range();
  const labels=await menu(ctx,where);
  assert.ok(labels.includes('剪切原生文字')&&labels.includes('粘贴纯文本'));
  const mini='.pdf-quick-text-format ';
  const statusOf=async selector=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(selector)}),n=>[n.getAttribute('aria-label'),n.getAttribute('aria-pressed'),n.disabled,n.title])`);
  const commands=await statusOf(mini+'button');
  assert.equal(commands.length,4);
  const ribbonControls=await statusOf(ribbon+'button');
  for(const state of commands)assert.ok(ribbonControls.some(x=>JSON.stringify(x)===JSON.stringify(state)),JSON.stringify(state));
  await record('text-context',where,{labels,commands});
  await press(ctx,mini+action('切换粗体'));
  const target=await compare();
  await record('menu-bold',where,{target});
  await historyStep(ctx,'撤销',0);
  assert.equal((await current()).text,sourceText);
  await historyStep(ctx,'重做',1);
  assert.deepEqual(await compare(),target);
  await historyStep(ctx,'撤销',0);
  await range();
  await press(ctx,await expose(ctx,'切换粗体'));
  assert.deepEqual(await compare(),target);
  if(await evaluate('!!'+ui(popup)))await key(ctx,'Escape',27);
  await record('ribbon-bold',where,{target});
  await historyStep(ctx,'撤销',0);
  assert.equal((await current()).text,sourceText);
  await historyStep(ctx,'重做',1);
  assert.deepEqual(await compare(),target);
  const saved=await persist('red-bold');
  assert.deepEqual(await compare(),target);
  await record('menu-saved',undefined,{saved,target});
  await hit('resume editing','button.document-mode[aria-label="编辑"]');
  await benchTab(ctx,'编辑');
  const [red]=[...(await read()).filter(n=>n.text==='RED')];
  assert.ok(red.editorAppearance.bold);
  assert.equal((await status()).dirty,false);
}
export const textWide=ctx=>text(ctx,false);
export const textCompact=ctx=>text(ctx,true);
