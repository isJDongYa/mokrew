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
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import assert from 'node:assert/strict';
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {chooseWorkbenchTheme} from './check-docx-visual-desktop.mjs';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const normal=['docx-01-operations-handbook.docx'];
export const multi=['docx-77-south-reach-header-watermarks.docx'];
const read=(c,f,...args)=>c.evaluate('('+f+')('+args.map(x=>JSON.stringify(x)).join(',')+')');
const paper='.document-body .office-page[data-document-page]';
const menu='.menu.word-background-palette';
const marks='.menu.word-watermark-menu';
const form='dialog.word-settings[open]';
const q=JSON.stringify;
const btn=label=>' button[aria-label='+q(label)+']';
const colors=s=>[...document.querySelectorAll(s)].map(n=>getComputedStyle(n).backgroundColor);
const rgb=color=>'rgb('+[0,2,4].map(n=>parseInt(color.slice(n,n+2),16)).join(', ')+')';
const capture=w=>JSON.parse(JSON.stringify({
  sections:w.sections.map(s=>s.headers?.map(h=>[h.type,h.text,h.blocks?.map(b=>[b.type,b.text,b.runs?.map(r=>Object.keys(r).sort())]),h.watermarks?.map(m=>[m.text,m.rotation,m.opacity,m.width,m.height,m.resourceId,m.washout])])),
  background:[w.pageBackground,w.pageBackgroundTheme,w.pageBackgroundGradient,w.pageBackgroundImage],
  first:w.blocks[0]?.shading??w.blocks[0]?.paragraphFormat?.shading,
  colors:w.themePalette?.palette,
}));
const watermark=w=>w.sections.flatMap(s=>s.headers?.flatMap(h=>h.watermarks??[])??[]);
async function surface(c,key,source=normal[0]){
  const d=await layoutRibbonScenario(c,key,source,capture);
  const click=async s=>{
    await d.observe(s);
    await read(c,s=>document.querySelector(s).scrollIntoView({block:'nearest'}),s);
    await d.click(s);
  };
  const paint=async()=>{
    await d.tab('layout');await d.button('背景');await d.observe(menu);
  };
  const water=async fromBackground=>{
    if(fromBackground){await paint();await click(menu+btn('水印'))}
    else{await d.tab('layout');await d.button('水印')}
    await d.observe(marks);
  };
  const save=async tag=>{
    const state=await d.cold(tag,true);
    copyFileSync(join(c.project,source),join(c.savedChecklistSamples,key+'-'+tag+'.docx'));
    return state;
  };
  const file='docx-72-berth-route.png',from=join(c.mediaFixture,'__echoink_document_fixtures__','docx',file);
  const directory=join(c.project,'files'),path=join(directory,file);
  const picker=async (cancel,dialog=true)=>{
    copyFileSync(from,path);
    await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'image file chooser');
    await c.evaluate('(()=>{const t='+c.pickerAddress+';t.value='+q(directory)+';t.form.requestSubmit()})()');
    await c.waitForFolder(directory);
    if(cancel)await d.press('Escape','Escape',27);
    else await c.evaluate(c.pickerRow(path)+'.click();'+c.pathPicker+'.querySelector(".path-picker-accept").click()');
    await c.until(()=>c.evaluate('!'+c.pathPicker),'file chosen');
    if(!cancel&&dialog)await d.observe(form);
  };
  const cancel=async s=>{
    const before=await d.status();await click(s+btn('取消'));
    await c.until(()=>c.evaluate('!document.querySelector('+q(s)+')'),'cancel without command');
    assert.equal((await d.status()).revision,before.revision);
  };
  const run=async command=>{
    const id=await c.activeDocument(),revision=(await d.status()).revision;
    const r=await c.host.runtime.dispatch('tool.invoke',{workspace:c.workspace.id,name:'document_edit',input:{id,revision,command}});
    assert.ok(r.ok,r.text);
  };
  const verify=async tag=>{
    const w=await d.word(),values=await read(c,colors,paper);
    d.note(tag+'-color',{values,color:w.pageBackground,theme:w.pageBackgroundTheme});
    assert.ok(values.length);
    assert.deepEqual([...new Set(values)],[rgb(w.pageBackground||'FFFFFF')]);
    return values;
  };
  return {...d,paint,water,save,picker,cancel,run,verify,hit:click};
}
export async function gradients(c){
  const key='page-gradients',d=await surface(c,key);
  await d.paint();
  const items=await read(c,s=>[...document.querySelectorAll(s+' [data-word-gradient]')].map(n=>{
    const {wordGradient:id,wordAngle,wordGradientStart:start,wordGradientEnd:endColor}=n.dataset;
    return {id,angle:Number(wordAngle),start,endColor,style:n.style.backgroundImage,x:n.offsetLeft,y:n.offsetTop};
  }),menu);
  d.note('presets',{items});
  assert.equal(items.length,36);
  assert.equal(new Set(items.map(x=>x.x)).size,9);assert.equal(new Set(items.map(x=>x.y)).size,4);
  assert.equal(new Set(items.map(x=>x.style)).size,36);
  await c.shot(key+'-options');
  for(const [i,index] of [0,9,18,27].entries()){
    if(i)await d.paint();
    const {id,start,endColor,angle,style}=items[index],tag='gradient-'+i;
    assert.equal(angle,45*i);assert.ok(style.includes(rgb(start))&&style.includes(rgb(endColor)));
    const {after}=await d.edit(tag,()=>d.hit(menu+' [data-word-gradient='+q(id)+']'));
    assert.equal(after.pageBackground,start);
    assert.deepEqual(after.pageBackgroundGradient,{endColor,angle});
    const {xml}=await d.save(tag);
    assert.ok(xml.includes('type="gradient"')&&xml.includes('color2="#'+endColor+'"'));
    const gradients=await read(c,s=>[...document.querySelectorAll(s)].map(n=>n.style.backgroundImage),paper);
    d.note(tag+'-surface',{gradients});assert.deepEqual([...new Set(gradients)],[style]);
  }
  d.finish('L035');
}
export async function standard(c){
  const key='page-standard',d=await surface(c,key);
  for(const [i,expected] of [[0,'C00000'],[4,'92D050'],[9,'7030A0']]){
    await d.paint();
    const values=await read(c,s=>[...document.querySelector(s).querySelectorAll('fieldset')].find(n=>n.querySelector('legend').textContent==='标准色')?.querySelectorAll('button').length,menu);
    assert.equal(values,10);
    const tag='standard-'+i;
    const {after}=await d.edit(tag,()=>d.hit(menu+btn('#'+expected)));
    assert.equal(after.pageBackground,expected);assert.ok(!after.pageBackgroundTheme);
    await d.save(tag);await d.verify(tag);
  }
  const prior=await c.evaluate('document.documentElement.dataset.theme'),depth=(await d.status()).cursor;
  for(const theme of [prior==='light'?'dark':'light',prior]){
    await chooseWorkbenchTheme(c,theme);await d.idle();
    await d.verify(theme);await c.shot(key+'-'+theme);assert.equal((await d.status()).cursor,depth);
  }
  d.finish('L034');
}
export async function theme(c){
  const key='page-theme',d=await surface(c,key);
  await d.paint();
  const slots=await read(c,s=>[...document.querySelectorAll(s+' [data-word-theme-color]')].map(n=>({...n.dataset,x:n.offsetLeft,y:n.offsetTop,enabled:!n.disabled})),menu);
  d.note('palette',{slots});assert.equal(slots.length,60);
  assert.equal(new Set(slots.map(x=>x.x)).size,10);assert.equal(new Set(slots.map(x=>x.y)).size,6);
  for(const name of new Set(slots.map(x=>x.wordThemeColor))){
    const group=slots.filter(x=>x.wordThemeColor===name);
    assert.equal(group.length,6);assert.ok(group.every(x=>x.enabled));assert.ok(!group[0].wordShade&&!group[0].wordTint);
    assert.ok(group.slice(1).every(x=>x.wordShade||x.wordTint));
  }
  const {after}=await d.edit('tone',()=>d.hit(menu+' [data-word-theme-color=accent1][data-word-tint]'));
  assert.equal(after.pageBackgroundTheme,'accent1');await d.verify('tone');
  const {xml}=await d.save('tone');assert.match(xml,/w:themeTint="[0-9A-Fa-f]{2}"/u);
  await d.tab('layout');await d.button('文档主题');
  const changed=(await d.edit('harbor',()=>d.hit('.menu'+btn('海港')))).after;
  assert.equal(changed.themePalette?.palette?.accent1,'14637D');
  assert.equal(changed.pageBackgroundTheme,'accent1');assert.notEqual(changed.pageBackground,after.pageBackground);
  await d.save('harbor');await d.verify('harbor');d.finish('L033');
}
export async function more(c){
  const key='page-more',d=await surface(c,key);
  const initial=await d.verify('initial'),revision=(await d.status()).revision;
  await d.paint();
  await d.hit(menu+btn('更多填充色'));
  const sel=menu+' .word-extra-fills button';
  const swatches=await read(c,s=>[...document.querySelectorAll(s)].map(n=>n.getAttribute('aria-label')),sel);
  assert.equal(swatches.length,72);assert.equal(new Set(swatches).size,72);
  const target=await read(c,s=>{
    const n=document.querySelector(s);n.scrollIntoView({block:'center'});const r=n.getBoundingClientRect();
    return {x:r.left+r.width/2,y:r.top+r.height/2};
  },sel);
  const move=p=>c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...p});
  await move(target);await d.idle();const inside=await read(c,colors,paper);
  await c.shot(key+'-hover');
  await move({x:7,y:15});await d.idle();const outside=await read(c,colors,paper);
  d.note('extra',{swatches,inside,outside,revision});
  assert.deepEqual([...new Set(inside)],[rgb(swatches[0].slice(1))]);assert.deepEqual(outside,initial);
  await d.press('Escape','Escape',27);await d.idle();assert.equal((await d.status()).revision,revision);
  await d.paint();await d.hit(menu+btn('更多填充色'));
  const {after}=await d.edit('last',()=>d.hit(menu+' .word-extra-fills'+btn(swatches.at(-1))));
  assert.equal(after.pageBackground,swatches.at(-1).slice(1).toUpperCase());
  await d.save('last');await d.verify('last');
  const custom=async()=>{
    await d.paint();await d.hit(menu+btn('其他填充颜色…'));
    const sel=menu+' input[aria-label=十六进制颜色]';
    await d.observe(sel);return read(c,s=>document.querySelector(s).value,sel);
  };
  assert.equal((await custom()).toUpperCase(),'#'+after.pageBackground);
  await c.call('Input.insertText',{text:'#afd2c7'});
  await d.cancel(menu);await d.verify('cancelled');
  assert.equal((await custom()).toUpperCase(),'#'+after.pageBackground);
  await c.call('Input.insertText',{text:'#afd2c7'});
  await c.shot(key+'-draft');
  const changed=await d.edit('exact',()=>d.hit(menu+btn('确定')));
  assert.equal(changed.after.pageBackground,'AFD2C7');await d.save('exact');await d.verify('exact');
  const exact=await custom();assert.equal(exact.toLowerCase(),'#afd2c7');
  d.note('reopened',{exact});await d.cancel(menu);
  d.finish('L036','L037');
}
export async function picture(c){
  const key='page-picture',d=await surface(c,key);
  await d.paint();await d.hit(menu+btn('图片背景…'));
  await d.picker(true);assert.deepEqual(capture(await d.word()),capture(d.original));
  for(const mode of ['frame','tile']){
    await d.paint();
    if(mode==='tile'){
      await d.hit(menu+btn('图片背景选项'));await c.shot(key+'-split');
      await d.hit(menu+btn('平铺'));
    }else await d.hit(menu+btn('图片背景…'));
    await d.picker(false);
    assert.equal(await read(c,s=>document.querySelector(s+' select[name=backgroundMode]').value,form),mode);
    await c.shot(key+'-'+mode+'-preview');
    const {after}=await d.edit(mode,d.submit);
    assert.equal(after.pageBackgroundImage.tile,mode==='tile');
    const {xml}=await d.save(mode);assert.ok(xml.includes('type="'+mode+'"'));
    const data=await read(c,s=>[...document.querySelectorAll(s+' > .word-page-background-image')].map(n=>{
      const cs=getComputedStyle(n);
      return {img:n.tagName,width:n.offsetWidth,expected:n.parentElement.clientWidth,ready:n.tagName==='IMG'?
        n.complete&&n.naturalWidth>0:cs.backgroundImage.startsWith('url('),repeat:cs.backgroundRepeat};
    }),paper);
    d.note(mode+'-surface',{data});assert.equal(data.length,(await d.pageState()).length);
    for(const x of data){
      assert.ok(x.ready);assert.equal(x.img,mode==='tile'?'SPAN':'IMG');
      if(mode==='tile')assert.equal(x.repeat,'repeat');
      assert.ok(Math.abs(x.width-x.expected)<2);
    }
  }
  await d.paint();
  const {after}=await d.edit('remove',()=>d.hit(menu+btn('删除页面背景')));
  assert.ok(!after.pageBackgroundImage&&!after.pageBackground);
  const {xml}=await d.save('remove');assert.ok(!xml.includes('_mokrew_page_picture'));
  d.finish('L039');
}
export async function other(c){
  const key='page-other',d=await surface(c,key);
  const open=async()=>{
    await d.paint();await d.hit(menu+' summary');
    const list=await read(c,s=>[...document.querySelectorAll(s+' details[open] button')].map(n=>n.ariaLabel),menu);
    assert.deepEqual(list,['自定义渐变…','平铺图片…','拉伸图片…']);
    await d.hit(menu+btn('自定义渐变…'));await d.observe(form);
    await d.fill('start','#ffeecc');await d.fill('end','#ccedee');await d.fill('angle','135');
  };
  await open();await c.shot(key+'-preview');await d.cancel(form);
  assert.deepEqual(capture(await d.word()),capture(d.original));
  await open();
  const {after}=await d.edit('custom',d.submit);
  assert.equal(after.pageBackground,'FFEECC');assert.deepEqual(after.pageBackgroundGradient,{angle:135,endColor:'CCEDEE'});
  await d.save('custom');
  assert.deepEqual(capture(after).first,capture(d.original).first);
  d.finish('L040');
}
const printed='dialog.word-print-preview[open] .word-print-sheets .word-print-paper[data-word-print-page]';
const painted=(c,s=paper)=>read(c,s=>[...document.querySelectorAll(s)].map(p=>{
  const items=p.querySelectorAll('[data-word-watermark]'),n=items[0],img=n?.querySelector('img'),sty=n&&getComputedStyle(n);
  const hdr=p.querySelector('header.word-page-story'),text=n?.querySelector('.word-watermark-text'),b=n?.getBoundingClientRect(),page=p.getBoundingClientRect();
  return {header:hdr?.textContent,images:hdr?.querySelectorAll('img').length,count:items.length,
    kind:n?.dataset.wordWatermark,opacity:sty?.opacity,text:n?.textContent,transform:n?.style.transform,
    layer:sty?.zIndex,pointer:sty?.pointerEvents,width:sty?.width,filter:img?.style.filter,loaded:img?.naturalWidth,
    x:b&&(b.x+b.width/2-page.x)/page.width,y:b&&(b.y+b.height/2-page.y)/page.height,
    widthRatio:b&&b.width/page.width,letterSpacing:text&&getComputedStyle(text).letterSpacing,
    mode:text&&getComputedStyle(text).whiteSpace};
}),s);
const inventory=(c)=>read(c,s=>[...document.querySelectorAll(s+' button')].map(n=>[n.ariaLabel,n.disabled,n.querySelector('span')?.style.transform]),marks);
const set=['保密','严禁复制','原件','样本','绝密','紧急'];
const getMark=async(c,d,tag,label,angle,opacity=.28)=>{
  const perPage=await painted(c);
  d.note(tag+'-marks',{perPage});
  assert.ok(perPage.length>=2);
  for(const x of perPage){
    assert.equal(x.count,1);assert.equal(x.text,label);assert.equal(x.kind,'text');assert.equal(x.layer,'-1');
    assert.equal(x.pointer,'none');assert.equal(+x.opacity,opacity);
    assert.ok(x.transform.includes('rotate('+angle+'deg)'));assert.ok(Math.abs(x.x-.5)<.003&&Math.abs(x.y-.5)<.003);
  }
  return perPage;
};
export async function gallery(c){
  const key='mark-gallery',d=await surface(c,key);
  await d.paint();await d.edit('paint',()=>d.hit(menu+btn('#FFC000')));await d.save('paint');
  await d.water(true);const route=await inventory(c);
  assert.ok(route.filter(x=>set.includes(x[0])).every(x=>!x[1]));
  await c.shot(key+'-background');await d.hit(marks+btn('点击添加'));
  await d.observe(form+'[aria-label=文字水印]');
  await d.fill('text','先看再决定');
  await d.fill('rotation','20');await d.fill('opacity','64');
  const preview=await read(c,s=>{
    const node=document.querySelector(s+' .word-watermark-text-sample');
    return [node.textContent,node.style.transform,node.style.opacity];
  },form);
  assert.deepEqual(preview,['先看再决定','rotate(20deg)','0.64']);
  await c.shot(key+'-preview');await d.cancel(form);
  assert.equal(watermark(await d.word()).length,0);
  await d.water(false);
  const standalone=await inventory(c);assert.deepEqual(route,standalone);
  d.note('routes',{route,standalone,preview});await c.shot(key+'-standalone');
  await d.edit('mark',()=>d.hit(marks+btn('保密')));await d.save('mark');
  await getMark(c,d,'cold','保密',-35);
  await d.water(true);
  const {after}=await d.edit('delete',()=>d.hit(marks+btn('删除文档中的水印')));
  assert.equal(watermark(after).length,0);await d.save('delete');
  assert.equal(after.pageBackground,'FFC000');await d.verify('intact');
  d.finish('L041','L042');
}
export async function presets(c){
  const key='mark-presets',d=await surface(c,key);
  for(const [i,label] of set.entries()){
    const angle=[0,1,4].includes(i)?-35:0,tag='preset-'+i;
    await d.water(false);
    await read(c,s=>document.querySelector(s).scrollIntoView({block:'nearest'}),marks+btn(label));
    if(i===5){
      const footer=await read(c,s=>{
        const root=document.querySelector(s),tiles=root.querySelector('.word-watermark-tiles');
        tiles.scrollTop=tiles.scrollHeight;
        const r=root.getBoundingClientRect(),b=root.querySelector('.word-watermark-commands').getBoundingClientRect();
        return {height:tiles.clientHeight,scroll:tiles.scrollTop,bottom:b.bottom,limit:Math.min(r.bottom,innerHeight),top:b.top};
      },marks);
      assert.ok(footer.top>0&&footer.bottom<=footer.limit);d.note('footer',{footer});
      await c.shot(key+'-end');
    }
    const {after,before}=await d.edit(tag,()=>d.hit(marks+btn(label)));
    if(i)assert.ok(watermark(before).every(m=>m.text===set[i-1]));
    assert.deepEqual(after.protection,before.protection);
    const live=await getMark(c,d,tag,label,angle);
    if(i===1){
      await d.hit('.word-zoom-controls button[aria-label=放大]');const zoom=await getMark(c,d,'zoom',label,angle);
      assert.ok(Math.abs(live[0].widthRatio-zoom[0].widthRatio)<.003);
      await d.tab('view');await clickWordRibbon(c,'button[aria-label=打印预览]:enabled');await d.observe(printed);
      const print=await painted(c,printed);
      d.note('print',{print});assert.equal(print.length,live.length);
      assert.ok(print.every(x=>x.text===label&&Math.abs(x.x-.5)<.003&&Math.abs(x.y-.5)<.003));
      await c.shot(key+'-print');await d.press('Escape','Escape',27);
      await c.until(()=>c.evaluate('!document.querySelector(".word-print-preview[open]")'),'close print');
    }
    const {xml}=await d.save(tag);assert.ok(!xml.includes('documentProtection'));
    await getMark(c,d,tag+'-cold',label,angle);
  }
  d.finish('L043','L044','L045','L046','L047','L048');
}
export async function clear(c){
  const key='page-clear',d=await surface(c,key);
  const p=d.original.blocks.find(b=>b.type==='paragraph'&&b.text);
  const command={kind:'word.setParagraphFormat',paragraphId:p.id,paragraphFormat:{shading:{pattern:'clear',fill:'#FCF2D5'}}};
  await d.edit('initial-art',()=>d.run({kind:'document.batch',commands:[command,{kind:'word.setPageBackground',color:'#FCFEA2'},
    {kind:'word.setSectionWatermark',watermark:'text',text:'保留',color:'#526578',rotation:0,opacity:28}]}));
  await d.save('initial-art');
  const visuals=async()=>read(c,(s,id)=>{
    const para=document.querySelector(s+' p[data-paragraph="'+id+'"]');
    return {shade:getComputedStyle(para).backgroundColor,
      urls:[...document.querySelectorAll(s+' [data-word-picture]')].map(n=>n.dataset.wordPicture),
      marks:[...document.querySelectorAll(s+' [data-word-watermark]')].map(n=>n.textContent)};
  },paper,p.id);
  const original=await visuals();await d.verify('painted');
  await d.paint();
  const {after}=await d.edit('clear',()=>d.hit(menu+btn('删除页面背景')));
  assert.ok(!after.pageBackground);await d.save('clear');await d.verify('clear');
  const final=await visuals();d.note('content',{original,final});
  assert.deepEqual(final,original);assert.ok(final.urls.length>0&&final.marks.length>1);
  assert.ok(final.marks.every(t=>t==='保留'));assert.equal(final.shade,'rgb(252, 242, 213)');
  d.finish('L032');
}
export async function custom(c){
  const key='mark-custom',d=await surface(c,key);
  for(const kind of ['text','picture']){
    for(const phase of ['cancel','apply']){
      await d.choose(0,1);await d.water(false);await d.hit(marks+btn('插入水印…'));
      if(kind==='text'){
        await d.hit(marks+btn('文字水印'));await d.observe(form);
        for(const [k,v] of [['text','已核对'],['color','#425268'],['scope','section'],['opacity','34'],['rotation','-27']])await d.fill(k,v);
      }else{
        await d.hit(marks+btn('图片水印'));await d.picker(false);
        for(const [k,v] of [['watermarkScale','25'],['watermarkScope','entire'],['watermarkOpacity','39']])await d.fill(k,v);
      }
      const preview=await read(c,s=>{
        const node=document.querySelector(s),v=node.querySelector('.word-watermark-text-sample,img');
        return {width:v.naturalWidth,text:v.textContent,opacity:v.style.opacity,filter:v.style.filter,draft:node.innerText.slice(-110)};
      },form);
      d.note(kind+'-'+phase+'-preview',{preview});await c.shot(key+'-'+kind+'-'+phase);
      if(kind==='text')assert.equal(preview.text,'已核对');else assert.ok(preview.width>0&&preview.filter.includes('contrast'));
      if(phase==='cancel'){
        const base=capture(await d.word());await d.cancel(form);assert.deepEqual(base,capture(await d.word()));continue;
      }
      await d.edit(kind,d.submit);await d.save(kind);
      if(kind==='text')await getMark(c,d,kind,'已核对',-27,.34);
      else{
        await c.until(async()=>(await painted(c)).every(t=>t.loaded>0),'paint all picture watermarks');
        const perPage=await painted(c);d.note('image',{perPage});
        for(const x of perPage){
          assert.equal(x.count,1);assert.equal(x.kind,'picture');assert.equal(+x.opacity,.39);assert.equal(x.layer,'-1');
          assert.ok(x.filter.includes('contrast')&&x.loaded===preview.width&&Math.abs(parseFloat(x.width)-preview.width/4)<.1);
        }
      }
    }
  }
  d.finish('L049');
}
const markMenu=async(c,remove,enabled=true)=>{
  const name=process.env.MOKREW_DOCX_SCENARIO;
  const choice=remove?'删除文档中的水印':'插入水印…';
  await runNativeMenu(c,name,async(invoke,rows)=>{
    await c.until(()=>{
      const items=rows('水印').filter(r=>r.visible);
      return items.length===2&&items[0].enabled&&items[1].enabled===enabled;
    },'watermark menu matches current document');
    await invoke('水印',remove===null?'dismiss':choice);
  });
};
const readMarks=async(c,d,file,tag)=>{
  const src=probe(c,file);
  const sections=(await src.read({scope:'overview'})).items;
  const drawings=(await src.read({scope:'drawings',storyId:'word:story:body',limit:60})).items;
  const marks=sections.flatMap(section=>section.headers.flatMap(h=>h.watermarks??[]));
  d.note(tag,{sections,drawings,marks});return {drawings,marks};
};
export async function menuWatermark(c){
  const key='native-watermark',d=await surface(c,key);
  await d.choose(0,1);
  const original=await readMarks(c,d,normal[0],'before');
  assert.equal(original.marks.length,0);assert.ok(original.drawings.length>0);
  const depth=(await d.status()).cursor,before=await d.cursor();
  await markMenu(c,null,false);await d.idle();assert.deepEqual(await d.cursor(),before);
  const text='出库核对',angle=24,opacity=42;
  for(const cancel of [true,false]){
    await markMenu(c,false,false);await d.observe(marks);
    await d.hit(marks+btn('插入水印…'));await d.hit(marks+btn('文字水印'));
    await d.observe(form);
    for(const [name,value] of [['text',text],['opacity',String(opacity)],['rotation',String(angle)]])await d.fill(name,value);
    const preview=await read(c,s=>{
      const n=document.querySelector(s+' .word-watermark-text-sample');
      return [n.textContent,n.style.transform,n.style.opacity];
    },form);
    d.note('preview',{cancel,preview});assert.deepEqual(preview,[text,'rotate(24deg)','0.42']);
    await c.shot(key+'-preview-'+cancel);
    if(cancel){
      await d.cancel(form);assert.equal((await d.status()).cursor,depth);
      assert.deepEqual(await readMarks(c,d,normal[0],'cancel'),original);
      assert.ok((await painted(c)).every(x=>!x.count));
    }else await d.edit('insert',d.submit);
  }
  const saved=await readMarks(c,d,normal[0],'inserted');
  assert.ok(saved.marks.length&&saved.marks.every(m=>m.text===text&&m.rotation===angle));
  assert.deepEqual(saved.drawings,original.drawings);
  await getMark(c,d,'applied',text,angle,.42);
  await markMenu(c,null,true);
  await d.save('insert');await getMark(c,d,'cold',text,angle,.42);
  assert.deepEqual(await readMarks(c,d,normal[0],'reopened'),saved);
  d.finish('N073','N199');
}
export async function remove(c){
  const native=process.env.MOKREW_DOCX_SCENARIO==='nativeInsertRemoveWatermark';
  const key='mark-remove',d=await surface(c,key,multi[0]);
  const probeDoc=probe(c,multi[0]);
  const source=await readMarks(c,d,multi[0],'input');
  assert.ok(source.marks.length>=2);
  if(!source.drawings.length){
    await probeDoc.edit({kind:'word.insertShape',geometry:'ellipse',width:60,height:42,placement:'floating',
      horizontalOffset:65,verticalOffset:122,afterParagraphId:d.original.blocks[0].id});
    await d.idle();
  }
  await d.choose(0,1);await d.action('layout','页眉页脚','页眉','header');
  await d.observe('[data-word-story-active]');
  if(native){
    await markMenu(c,null,true);await d.observe('[data-word-story-active]');
    await c.shot('watermark-header-focus');
  }
  await d.button('图片');await d.hit('.menu'+btn('本地图片…'));
  await d.edit('ordinary-picture',()=>d.picker(false,false));
  await d.button('返回正文');await d.idle();await d.save('ordinary-picture');
  const before=await painted(c);d.note('ordinary',{before});
  assert.ok(before.length>=2&&before.every(v=>v.count===1&&v.images>0&&v.header.includes('South Reach')));
  const original=await readMarks(c,d,multi[0],'with-header-image');
  assert.ok(original.drawings.length);
  if(native)await d.edit('remove',()=>markMenu(c,true,true));
  else{await d.water(false);await d.edit('remove',()=>d.hit(marks+btn('删除文档中的水印')))}
  if(native)await markMenu(c,null,false);
  const {w}=await d.save('remove');
  assert.deepEqual(await readMarks(c,d,multi[0],'cold'),{marks:[],drawings:original.drawings});
  const after=await painted(c);d.note('after',{after});
  assert.ok(w.sections.length>=2&&w.sections.every(s=>s.headers.every(h=>!h.watermarks?.length)));
  assert.ok(after.every((v,i)=>!v.count&&v.images===before[i].images&&v.header===before[i].header));
  d.finish(native?'N200':'L050');
}
