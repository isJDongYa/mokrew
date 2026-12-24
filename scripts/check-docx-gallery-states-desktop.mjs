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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {open,q,book,ribbon,sha} from './check-docx-story-paper-desktop.mjs';
import {session as drawingSession} from './check-docx-shape-drawing-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {controlDriver,ocDropFixtures as hintFiles} from './check-docx-oc-controls-desktop.mjs';

export {book};

const inspect=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');
const move=(c,x,y)=>c.call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
const rgb=text=>text.match(/\d+/gu).slice(0,3).map(Number);
const close=(a,b)=>Math.abs(a-b)<1;
const settled=async(c,selector)=>c.until(()=>inspect(c,s=>{
  const element=document.querySelector(s)?.closest('.menu');
  return element && getComputedStyle(element).opacity==='1' &&
    Math.abs(element.getBoundingClientRect().width-element.offsetWidth)<.51;
},selector),'gallery opened at full size');
const gallery='.menu.word-paragraph-gallery[role=dialog]';
const strip=ribbon+' .word-quick-styles';
const trigger=strip+' button[aria-label="样式图库"]';

async function pixels(c) {
  const image=await loadImage(Buffer.from((await c.call('Page.captureScreenshot',{format:'png'})).data,'base64'));
  const width=await c.evaluate('innerWidth'),scale=image.width/width;
  const ctx=createCanvas(image.width,image.height).getContext('2d');
  ctx.drawImage(image,0,0);
  function crop({x,y,width,height},pad=0){
    return ctx.getImageData(Math.round((x+pad)*scale),Math.round((y+pad)*scale),
      Math.round((width-2*pad)*scale),Math.round((height-2*pad)*scale));
  }
  return {scale,crop};
}

// Read inherited properties from the source document, independently of the gallery.
function preview(sheet,card,quick) {
  const formats=[];
  for(let style=sheet.get(card.id);style;style=sheet.get(style.basedOn)){
    assert.ok(formats.length<sheet.size,'style inheritance cycle');
    formats.unshift(style.runFormat);
  }
  const f=Object.assign({},...formats);
  const family=/\p{Script=Han}/u.test(card.text)&&f.eastAsiaFont||f.fontFamily;
  if(family)assert.equal(card.family.replace(/["']/gu,''),family,card.id);
  assert.equal(card.weight,f.bold?'700':'400',card.id);
  assert.equal(card.style,f.italic?'italic':'normal',card.id);
  if(f.fontSize||quick)assert.equal(card.size,Math.max(11,Math.min(21,f.fontSize||13)),card.id);
  assert.deepEqual(rgb(card.color),(f.color||'#202126').match(/[\da-f]{2}/giu).map(s=>parseInt(s,16)),card.id);
  assert.deepEqual(card.border,['1px','solid',card.theme==='light'?'rgba(31, 36, 43, 0.22)':'rgba(215, 218, 223, 0.22)'],card.id);
  assert.equal(card.background,'rgb(255, 255, 255)');
  if(card.active==='true')assert.deepEqual(card.outline.slice(0,3),['2px','solid','-2px'],card.id);
  else assert.equal(card.outline[1],'none',card.id);
}

async function checkCards(c,t,quick,mixed){
  const selector=quick?strip+' .word-style-samples':gallery+' .word-style-gallery-tiles';
  const sheet=new Map(t.word.styleSheet.styles.map(style=>[style.id,style]));
  const expected=t.word.styles.filter(s=>s.type==='paragraph'&&!sheet.get(s.id)?.locked&&!sheet.get(s.id)?.hidden).map(s=>s.id);
  await move(c,2,2);await t.idle();
  const {cards,columns,rows,scroll}=await inspect(c,s=>{
    const grid=document.querySelector(s),g=getComputedStyle(grid);
    const cards=Array.from(grid.children,b=>{
      const el=b.querySelector('.word-style-gallery-sample')||b,cs=getComputedStyle(el),bs=getComputedStyle(b);
      const {x,y,width,height}=b.getBoundingClientRect();
      return {id:b.dataset.wordStyleTile??b.dataset.wordParagraphStyle,text:el.textContent,
        active:b.ariaChecked??b.ariaPressed,family:cs.fontFamily,size:parseFloat(cs.fontSize),weight:cs.fontWeight,
        style:cs.fontStyle,color:cs.color,background:bs.backgroundColor,theme:document.documentElement.dataset.theme,
        border:[bs.borderTopWidth,bs.borderTopStyle,bs.borderTopColor],
        outline:[bs.outlineWidth,bs.outlineStyle,bs.outlineOffset,bs.outlineColor],x,y,width,height};
    });
    return {cards,columns:g.gridTemplateColumns.split(' ').length,rows:parseFloat(g.rowGap),scroll:grid.scrollHeight-grid.clientHeight};
  },selector);
  t.log((quick?'quick':'expanded')+(mixed?' mixed':' selected'),{cards,columns,rows,scroll});
  if(quick)assert.ok(cards.length>=2);
  else{
    assert.deepEqual(cards.map(x=>x.id).sort(),[...expected,''].sort());
    assert.equal(columns,5);assert.equal(rows,7);assert.ok(scroll>0);
  }
  assert.deepEqual(cards.filter(x=>x.active==='true').map(x=>x.id),mixed?[]:['Heading1']);
  for(const [i,b] of cards.entries()){
    assert.ok(['true','false'].includes(b.active));assert.ok(b.text);
    assert.ok(close(b.height,quick?45:38),b.id);preview(sheet,b,quick);
    if(i&&(quick||i%columns))assert.ok(close(b.x-cards[i-1].x-cards[i-1].width,quick?2:7)&&close(b.y,cards[i-1].y),b.id);
    if(!quick&&i>=columns)assert.ok(close(b.y-cards[i-columns].y-cards[i-columns].height,7)&&close(b.x,cards[i-columns].x),b.id);
  }
  if(mixed)return;
  const {root}=await c.call('DOM.getDocument');
  const {nodeIds}=await c.call('DOM.querySelectorAll',{nodeId:root.nodeId,selector:selector+' > button'+(quick?'':' .word-style-gallery-sample')});
  assert.equal(nodeIds.length,cards.length);
  const drawn=new Set();
  for(const position of quick?[0]:[0,scroll]){
    await inspect(c,(s,y)=>document.querySelector(s).scrollTop=y,selector,position);await t.idle();
    const shown=await inspect(c,s=>{
      const list=document.querySelector(s),r=list.getBoundingClientRect();
      return Array.from(list.children,(b,i)=>{
        const {x,y,width,height,bottom}=b.getBoundingClientRect();
        if(y<r.top-1||bottom>r.bottom+1||!b.contains(document.elementFromPoint(x+width/2,y+height/2)))return;
        return {x,y,width,height,i};
      }).filter(Boolean);
    },selector);
    const frame=await pixels(c),metrics=[];
    for(const rect of shown){
      const b=cards[rect.i],{fonts}=await c.call('CSS.getPlatformFontsForNode',{nodeId:nodeIds[rect.i]});
      assert.ok(fonts.some(f=>f.glyphCount>0),b.id);
      const {data}=frame.crop(rect,4),ink=rgb(b.color);
      let count=0;
      for(let k=0;k<data.length;k+=4)if(ink.every((v,j)=>Math.abs(v-data[k+j])<60))count++;
      metrics.push({id:b.id,fonts,count,rect});assert.ok(count>=4,b.id+' empty preview');
      drawn.add(b.id);
    }
    t.log('paint',{position,metrics,scale:frame.scale});
    await c.shot('styles-'+(quick?'strip':position?'bottom':'top'));
  }
  assert.deepEqual([...drawn].sort(),cards.map(b=>b.id).sort());
}

export async function styles(c){
  const t=await open(c,book[0],'gallery-styles'),{d}=t;
  await c.call('DOM.enable');await c.call('CSS.enable');
  const title=d.line('E0000003'),body=d.line('E0000004');
  assert.deepEqual(t.word.blocks.slice(3,5).map(x=>x.styleId),['Heading1',undefined]);
  for(const mixed of [false,true]){
    if(mixed){
      const text=await d.select(title,body,1,12,true);assert.ok(text.includes(t.word.blocks[4].text.slice(0,12)));
      assert.equal(await c.evaluate('getSelection().direction'),'backward');
    }else await d.clickGlyph(title,2);
    await t.idle();await d.observe(trigger+':enabled');
    await checkCards(c,t,true,mixed);
    await t.click(trigger);await d.observe(gallery);
    await settled(c,gallery);
    const place=await inspect(c,(a,p)=>{
      const b=document.querySelector(a),g=document.querySelector(p),button=b.getBoundingClientRect(),panel=g.getBoundingClientRect();
      return {button:button.toJSON(),panel:panel.toJSON(),open:b.ariaExpanded,mixed:g.querySelector('.word-style-gallery-mixed')?.textContent};
    },trigger,gallery);
    t.log('placement',place);assert.equal(place.open,'true');
    assert.equal(place.mixed,mixed?'混合段落样式':undefined);
    assert.ok(place.panel.top>=place.button.bottom&&close(place.panel.right,place.button.right));
    await t.click(gallery+' .word-style-gallery-more');
    await t.click(gallery+' input[type=search]');
    await checkCards(c,t,false,mixed);
    if(mixed)await c.shot('styles-mixed');
    await d.press('Escape','Escape',27);await t.idle();
    assert.equal(await inspect(c,s=>!!document.querySelector(s),gallery),false);
    assert.deepEqual((await d.word()).blocks,t.word.blocks);
    const status=await d.status();assert.equal(status.cursor,0);assert.equal(status.dirty,false);
  }
  assert.equal(sha(readFileSync(join(c.project,book[0]))),t.report.initial);
  await d.select(title,body,1,12,true);await t.idle();await t.click(trigger);
  const tile=gallery+' [data-word-paragraph-style="Heading2"]',point=await c.mousePoint(tile);
  await move(c,point.x,point.y);await d.observe(body+' .word-font-hover-preview');await t.idle();
  const hovered=await inspect(c,selectors=>selectors.map(s=>Array.from(document.querySelectorAll(s+' .word-font-hover-preview'),node=>{
    const f=getComputedStyle(node);
    return {text:node.textContent,family:f.fontFamily,size:node.style.fontSize,weight:f.fontWeight,color:f.color};
  })),[title,body]);
  t.log('preview Heading2',{hovered});
  for(const [i,parts] of hovered.entries()){
    assert.equal(parts.map(p=>p.text).join(''),t.word.blocks[i+3].text);
    for(const p of parts){
      assert.match(p.family,/Calibri/iu);
      assert.deepEqual([p.size,p.weight,p.color],['13pt','700','rgb(23, 104, 95)']);
    }
  }
  assert.deepEqual((await d.word()).blocks,t.word.blocks);assert.equal((await d.status()).cursor,0);
  await c.shot('styles-hover');await t.edit(()=>t.click(tile));
  const check=async(stage,changed)=>{
    const w=await d.word(),rows=w.blocks.slice(3,5);
    assert.equal(await c.evaluate('document.querySelectorAll(".word-font-hover-preview").length'),0);
    assert.deepEqual(w.blocks.map(b=>b.text),t.word.blocks.map(b=>b.text));
    assert.deepEqual(w.blocks.map(b=>b.styleId),t.word.blocks.map((b,i)=>changed&&(i===3||i===4)?'Heading2':b.styleId));
    const sample=rows.map(b=>b.runs.map(r=>[r.fontFamily,r.eastAsiaFont,r.fontSize,r.bold,r.color]));
    t.log(stage,{styles:rows.map(b=>b.styleId),sample});
    if(changed){
      assert.deepEqual(rows.map(b=>b.outlineLevel),[1,1]);
      for(const runs of sample)for(const f of runs)assert.deepEqual(f,['Calibri','Arial Unicode MS',13,true,'#17685F']);
    }else assert.deepEqual(rows,t.word.blocks.slice(3,5));
    await c.shot('styles-'+stage);
  };
  await check('apply',true);await t.round(check);await t.save();await check('reopen',true);
  d.record('gallery-styles',book[0],t.report);
  c.passed('UI-G007');
}



// Measure actual foreground coverage, including antialiasing, against each
// swatch's own background. The same code works in light and dark windows.
function strokes(frame,box){
  const {data,width,height}=frame.crop(box),fg=rgb(box.color),bg=Array.from(data.slice(0,3));
  const delta=fg.map((v,j)=>v-bg[j]),contrast=delta.reduce((n,v)=>n+v*v,0);
  assert.ok(contrast>1600,JSON.stringify({box,bg}));
  let area=0,sharp=0,tip=0,pixels=0,ySum=0;
  for(let i=0;i<width*height;i++){
    const density=delta.reduce((n,v,j)=>n+v*(data[4*i+j]-bg[j]),0)/contrast;
    if(density<.25)continue;
    const y=Math.floor(i/width)+.5,x=i%width+.5;
    area+=density;ySum+=y*density;
    if(x>width*.74&&y>height*.69)tip+=density;
    if(density>.72)sharp++;
    pixels++;
  }
  const summary={area,sharp,pixels,tip,y:box.y+ySum/(area*frame.scale),width,height};
  assert.ok(area>2*frame.scale**2&&sharp>0,JSON.stringify({summary,box}));
  return summary;
}

export async function glyphs(c){
  const source=assertTestCopy(c.project,book[0]);
  const {d,t,place,draw,list,note,history,wait}=await drawingSession(c,'gallery-glyphs');
  const scale=async value=>{
    const width=2050,height=1040;
    await c.call('Emulation.setDeviceMetricsOverride',{width,height,screenWidth:width,screenHeight:height,deviceScaleFactor:value,mobile:false});
    await c.until(()=>inspect(c,(w,h,v)=>innerWidth===w&&innerHeight===h&&devicePixelRatio===v,width,height,value),'settled gallery scale');
    await d.idle();
  };
  const show=async s=>{
    await d.observe(s);await d.node(s,'n.scrollIntoView({block:"nearest",inline:"nearest",behavior:"instant"})');await d.idle();
  };
  const stable=async s=>{
    await d.observe(s);
    await settled(c,s);
    await move(c,2,2);await d.idle();
  };
  const placed=[];
  const arrow='.menu [data-word-line-arrow="triangle"]',line='.menu [data-word-shape-preset="line"]';
  const names=['直线','带箭头直线'];
  for(const i of [0,1]){
    await scale(i+1);
    await d.clickGlyph(d.line('E0000003'),1);await d.idle();
    const insert=ribbon+' [data-office-tab="insert"]';
    if(!await d.node(insert,'n.ariaSelected==="true"'))await d.click(insert);
    await d.tool('插入形状');
    const group='.menu [role=menuitem][aria-label="线条与连接符"]';
    await show(group);await d.click(group);await stable(arrow+' svg > path');
    const icons=await inspect(c,sels=>sels.map(s=>{
      const host=document.querySelector(s),svg=host.querySelector('svg'),path=svg.querySelector(':scope > path');
      const b=host.closest('button'),marker=svg.querySelector('marker');
      return {title:host.title,name:b.ariaLabel,label:b.textContent.trim(),rect:svg.getBoundingClientRect().toJSON(),
        color:getComputedStyle(svg).color,path:path.getAttribute('d'),width:getComputedStyle(path).strokeWidth,
        triangle:!!marker?.querySelector('path')&&path.getAttribute('marker-end')==='url(#'+marker.id+')'};
    }),[line,arrow]);
    const frame=await pixels(c);assert.equal(frame.scale,i+1);
    const ink=icons.map((icon,index)=>{
      assert.deepEqual([icon.name,icon.title,icon.label],Array(3).fill(names[index]));
      assert.equal(icon.triangle,index===1);assert.equal(icon.width,'1.4px');
      return strokes(frame,{...icon.rect,color:icon.color});
    });
    note('line icons',{scale:i+1,icons,ink});
    assert.equal(icons[0].path,icons[1].path);
    assert.ok(ink[1].tip>ink[0].tip+frame.scale**2,'arrowhead has visible additional ink');
    await c.shot('gallery-lines-'+(i+1));
    await d.click([line,arrow][i]);
    await d.observe('.document-body[data-word-place-text-box="word.insertShape"]');
    const {id,shape}=await place('line',i,{armed:true,arrow:!!i});
    assert.deepEqual([shape.name,shape.geometry,shape.tailEnd?.type],[icons[i].title,'line',i?'triangle':undefined]);
    await history('撤销',i);assert.ok(!(await list()).includes(id));
    await history('重做',i+1);assert.deepEqual(await draw(id),shape);
    placed.push({id,shape});
  }
  const formula=word=>{
    const tree=n=>n.kind==='element'?[n.name,...(n.children??[]).map(tree)]:n.text;
    return tree(word.blocks.find(b=>b.id==='word:para:E0000042').runs.find(r=>r.math).math.ast);
  };
  const eq=d.line('E0000042')+' [data-word-equation-ordinal="0"]';
  const math='.menu[data-equation-library="上下标"]';
  const labels=['右上标','右下标'],cards=labels.map(name=>math+' [data-equation-card="'+name+'"]');
  let current=formula(await d.word());
  for(const i of [0,1]){
    await scale(i+1);
    const leaf=eq+' [data-word-math-slot="0.'+i+'.0.0"]';await show(leaf);
    assert.equal(await d.node(leaf,'n.textContent'),['x+y','2'][i]);
    await d.click(leaf);await d.observe(ribbon+' [data-office-tab="equation"][aria-selected="true"]');
    await clickWordRibbon(c,'button[data-equation-category="上下标"]:enabled');await stable(cards[i]);
    const icons=await inspect(c,sels=>sels.map(s=>{
      const b=document.querySelector(s),sample=b.querySelector('span'),node=sample.firstChild;
      const boxes=Array.from(node.data,(_,i)=>{
        const r=new Range();r.setStart(node,i);r.setEnd(node,i+1);
        return {...r.getBoundingClientRect().toJSON(),color:getComputedStyle(sample).color};
      });
      return {title:b.title,name:b.ariaLabel,label:b.querySelector('small').textContent,view:sample.textContent,boxes};
    }),cards);
    const frame=await pixels(c);assert.equal(frame.scale,i+1);
    const ink=icons.map((icon,j)=>{
      assert.deepEqual([icon.name,icon.title,icon.label],Array(3).fill(labels[j]));
      assert.equal(icon.view,['xⁿ','xₙ'][j]);
      return icon.boxes.map(rect=>strokes(frame,rect));
    });
    note('script icons',{scale:i+1,icons,ink});
    assert.ok(ink[0][1].y<ink[0][0].y-1&&ink[1][1].y>ink[1][0].y+1,'subscript and superscript lie on opposite sides of x');
    await c.shot('gallery-scripts-'+(i+1));await d.click(cards[i]);await wait(i+3);
    const next=formula(await d.word()),target=next[1][i+1][1];
    assert.deepEqual(target,[i?'sSub':'sSup',['e',['r',['t',i?'2':'x+y']]],[i?'sub':'sup',['r',['t']]]]);
    assert.deepEqual(next[1][2-i],current[1][2-i]);
    await d.observe(eq+(i?' msub':' msup'));
    await c.shot('gallery-math-'+(i+1));
    note('insert script',{name:icons[i].title,target});
    await history('撤销',i+2);assert.deepEqual(formula(await d.word()),current);
    await history('重做',i+3);assert.deepEqual(formula(await d.word()),next);current=next;
  }
  const before=await d.status();assert.equal(before.cursor,4);assert.ok(before.dirty);
  assert.equal(source.check(),source.hash);
  await t.reopen();await d.idle();
  const after=await d.status();assert.notEqual(after.id,before.id);assert.equal(after.dirty,false);
  const saved=source.check();assert.notEqual(saved,source.hash);
  for(const {id,shape} of placed)assert.deepEqual(await draw(id),shape);
  assert.deepEqual(formula(await d.word()),current);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await inspect(c,s=>!!document.querySelector(s),edit)){
    await d.click(edit);
    await d.observe(ribbon);
  }
  await show(eq+' msup');await d.observe(eq+' msub');
  await c.shot('gallery-glyphs-reopen');
  note('cold',{source:source.hash,saved,math:current,shapes:placed.map(x=>x.shape.name)});
  c.passed('UI-G008');
}


export const stateFiles=[...book,'docx-25-relief-valve-review.docx'];

export async function accessible(c,t,selector,name){
  await t.d.observe(selector);
  const {result}=await c.call('Runtime.evaluate',{expression:'document.querySelector('+q(selector)+')'});
  const {nodes}=await c.call('Accessibility.getPartialAXTree',{objectId:result.objectId,fetchRelatives:false});
  await c.call('Runtime.releaseObject',{objectId:result.objectId});
  const node=nodes[0],properties=Object.fromEntries((node.properties??[]).map(p=>[p.name,p.value.value]));
  const surface=await inspect(c,s=>{
    const b=document.querySelector(s),cs=getComputedStyle(b),r=b.getBoundingClientRect();
    return {opacity:+cs.opacity,color:cs.color,background:cs.backgroundColor,shadow:cs.boxShadow,
      focus:b.matches(':focus-visible'),outline:[cs.outlineStyle,cs.outlineWidth,cs.outlineColor],
      disabled:b.matches(':disabled'),pressed:b.ariaPressed,editable:b.isContentEditable,
      visible:r.width>0&&r.height>0&&r.right>0&&r.bottom>0&&r.left<innerWidth&&r.top<innerHeight&&cs.visibility==='visible'};
  },selector);
  const data={name:node.name?.value,role:node.role?.value,properties,surface};
  t.log('control',data);
  assert.ok(!node.ignored&&surface.visible,selector);assert.equal(data.name,name);
  assert.equal(!!properties.disabled,surface.disabled);
  if(surface.pressed!==null)assert.equal(String(properties.pressed),surface.pressed);
  if(surface.focus)assert.equal(properties.focused,true);
  return data;
}

export async function states(c){
  const t=await open(c,book[0],'gallery-states'),{d}=t,body=d.line('E0000004');
  const button=name=>ribbon+' button[aria-label='+q(name)+']';
  const read=(name,scene=t)=>accessible(c,scene,button(name),name);
  const home=ribbon+' [data-office-tab="home"]';
  await d.select(body,body,2,2);await t.idle();
  assert.ok(await c.evaluate('getSelection().isCollapsed'));
  const copy=await read('复制'),on=await read('加粗');
  assert.ok(copy.properties.disabled&&copy.surface.opacity<.6);
  assert.equal(on.surface.pressed,'true');assert.equal(on.surface.opacity,1);
  assert.equal(on.properties.keyshortcuts,process.platform==='darwin'?'Meta+B':'Control+B');
  await c.shot('states-caret');
  await d.press('F6','F6',117);await d.observe(home+':focus-visible');await t.idle();
  const focused=await accessible(c,t,home,'开始');
  assert.equal(focused.role,'tab');assert.ok(focused.properties.focused&&focused.properties.selected);
  assert.deepEqual(focused.surface.outline.slice(0,2),['solid','2px']);
  await c.shot('states-focus');
  await d.press('F6','F6',117,8);await t.idle();
  assert.equal((await d.cursor()).offset,2);
  const before=t.word.blocks[4],bold=p=>p.runs.flatMap(r=>Array.from(r.text,()=>!!r.bold));
  assert.deepEqual(bold(before).slice(0,10),[true,true,true,true,true,true,false,false,false,false]);
  assert.equal(await d.select(body,body,0,10,true),before.text.slice(0,10));
  await d.observe(button('加粗')+'[aria-pressed=mixed]');await t.idle();
  assert.equal(await c.evaluate('getSelection().direction'),'backward');
  const mixed=await read('加粗'),enabled=await read('复制');
  assert.equal(mixed.properties.pressed,'mixed');assert.match(mixed.surface.shadow,/inset/u);
  assert.notEqual(mixed.surface.background,on.surface.background);
  assert.notEqual(mixed.surface.shadow,on.surface.shadow);
  assert.ok(!enabled.properties.disabled&&enabled.surface.opacity>copy.surface.opacity);
  assert.notEqual(mixed.surface.outline[0],focused.surface.outline[0]);
  await c.shot('states-mixed');
  await t.edit(()=>t.click(button('加粗')));
  const check=async(stage,changed)=>{
    const w=await d.word(),row=w.blocks[4];
    assert.deepEqual(w.blocks.map(p=>p.text),t.word.blocks.map(p=>p.text));
    assert.deepEqual(bold(row),bold(before).map((v,i)=>changed&&i<10?false:v));
    t.log(stage,{first:bold(row).slice(0,12)});
  };
  await check('applied',true);await t.round(check);await t.save();await check('cold',true);
  const reader='button.document-mode[aria-label="只读"]';
  if(await inspect(c,s=>!!document.querySelector(s),reader))await t.click(reader);
  const edit=await accessible(c,t,'button.document-mode[aria-label="编辑"]','编辑');
  assert.equal(edit.role,'button');assert.ok(!edit.properties.disabled);
  const page=await accessible(c,t,'.document-body[role=document]',book[0]);
  assert.equal(page.role,'document');assert.ok(!page.surface.editable&&!page.properties.editable);
  assert.ok(await inspect(c,s=>!document.querySelector(s),ribbon));
  const print='.document-reading-controls:not([hidden]) button[aria-label="打印预览"]';
  assert.equal((await accessible(c,t,print,'打印预览')).role,'button');
  assert.equal(await d.select(body,body,0,10,true),before.text.slice(0,10));await t.idle();
  await c.shot('states-read-only');
  await check('reader',true);assert.equal((await d.status()).dirty,false);
  d.record('gallery-states',book[0],t.report);

  await c.toggleMax(false);
  const v=await open(c,stateFiles[1],'gallery-revisions');
  assert.equal(v.word.revisions.length,8);assert.equal(v.word.trackChanges,false);
  const review=ribbon+' [data-office-tab=review]';
  await v.click(review);
  const tracking=await read('修订',v);assert.equal(tracking.surface.pressed,'false');
  await v.d.observe('.document-body [data-word-revision="410"]');
  await c.shot('states-revisions');
  await v.edit(()=>v.click(button('修订')));await move(c,2,2);await v.idle();
  const recording=await read('修订',v);assert.equal(recording.surface.pressed,'true');
  assert.notEqual(recording.surface.background,tracking.surface.background);
  await c.shot('states-recording');
  const verify=async(stage,changed)=>{
    const word=await v.d.word();assert.equal(word.trackChanges,!!changed);
    assert.deepEqual(word.revisions,v.word.revisions);assert.deepEqual(word.blocks.map(b=>b.text),v.word.blocks.map(b=>b.text));
    v.log(stage,{enabled:word.trackChanges,revisions:word.revisions.map(r=>r.id)});
  };
  await verify('recording',true);await v.round(verify);
  await v.click(home);await v.d.observe(trigger+':disabled');
  const unavailable=await accessible(c,v,trigger,'样式图库');
  assert.ok(unavailable.properties.disabled&&unavailable.surface.opacity<.6);
  await c.shot('states-disabled-during-recording');
  await v.save();await verify('cold',true);
  v.d.record('gallery-revisions',stateFiles[1],v.report);
  c.passed('UI-G009');
}


export {hintFiles};

// Browser timestamps separate the 450 ms hover timer from the popup fade
// and from CDP round trips. Remove the observers before editing the document.
async function timeHints(c,t,names,tag,group){
  const buttons=names.map(label=>ribbon+(group?' [data-word-control-set="'+group+'"]':'')+' button[aria-label="'+label+'"]');
  await move(c,2,2);await t.idle();
  const targets=await inspect(c,selectors=>selectors.map(s=>{
    const b=document.querySelector(s),anchor=b.disabled?b.closest('.word-control-limit'):b;
    const box=b.getBoundingClientRect(),x=box.x+box.width/2,y=box.y+box.height/2;
    return {name:b.ariaLabel,disabled:b.disabled,keys:b.getAttribute('aria-keyshortcuts'),hint:anchor.dataset.hint,
      x,y,box:box.toJSON(),hit:anchor.contains(document.elementFromPoint(x,y))};
  }),buttons);
  t.log(tag+' buttons',{targets});
  for(const target of targets){
    assert.ok(target.hit);assert.equal(target.disabled,group==='legacy');
    if(group)assert.equal(target.keys,null);
  }
  if(group)assert.ok(close(targets[0].x,targets[1].x)&&targets[1].y>targets[0].y);
  else{
    const mac=process.platform==='darwin';
    assert.equal(targets[0].keys,mac?'Meta+B':'Control+B');
    assert.equal(targets[0].hint,'加粗 · '+(mac?'⌘B':'Ctrl+B'));
  }
  await inspect(c,buttons=>{
    const controls=buttons.map(s=>document.querySelector(s));
    const anchors=controls.map(b=>b.disabled?b.closest('.word-control-limit'):b);
    const abort=new AbortController(),times=anchors.map(()=>({}));
    for(const [i,b] of anchors.entries()){
      b.addEventListener('pointerenter',()=>{times[i].enter=performance.now()},{signal:abort.signal});
      b.addEventListener('pointerout',e=>{if(!b.contains(e.relatedTarget))times[i].leave=performance.now()},{capture:true,signal:abort.signal});
    }
    const observer=new MutationObserver(records=>{
      const now=performance.now();
      for(const record of records)for(const kind of ['addedNodes','removedNodes'])for(const layer of record[kind]){
        const hint=layer.querySelector?.('.workbench-hint[role=tooltip]');
        if(!hint)continue;
        const i=anchors.findIndex(b=>b.dataset.hint===hint.textContent);
        if(i<0)continue;
        const time=times[i];
        if(kind==='removedNodes'){time.removed=now;continue}
        time.mounted=now;
        Promise.all(hint.getAnimations().map(a=>a.finished)).then(()=>{time.opaque=performance.now()},()=>{});
      }
    });
    observer.observe(document.body,{childList:true,subtree:true});
    window.galleryHintTimes={times,stop(){observer.disconnect();abort.abort()}};
    return true;
  },buttons);
  try{
    for(const [i,target] of targets.entries()){
      await move(c,target.x,target.y);
      await c.until(()=>inspect(c,(i,text)=>!!window.galleryHintTimes.times[i].opaque&&
        document.querySelector('.workbench-hint[role=tooltip]')?.textContent===text,i,target.hint),'tooltip '+target.name);
      const placement=await inspect(c,(buttons,i)=>{
        const hints=document.querySelectorAll('.workbench-hint[role=tooltip]'),h=hints[0],r=h.getBoundingClientRect();
        const b=document.querySelector(buttons[i]),bounds=b.closest('[data-word-control-set]')??b;
        const next=document.querySelector(buttons.at(-1)),n=next.getBoundingClientRect();
        return {count:hints.length,text:h.textContent,rect:r.toJSON(),bounds:bounds.getBoundingClientRect().toJSON(),
          within:r.left>=0&&r.top>=0&&r.right<=innerWidth&&r.bottom<=innerHeight,
          pointer:getComputedStyle(h).pointerEvents,clipped:h.scrollWidth>h.clientWidth||h.scrollHeight>h.clientHeight,
          hit:(next.disabled?next.parentElement:next).contains(document.elementFromPoint(n.x+n.width/2,n.y+n.height/2))};
      },buttons,i);
      t.log(tag+' placement',{target,placement});
      assert.equal(placement.count,1);assert.equal(placement.text,target.hint);assert.ok(placement.text.startsWith(target.name));
      assert.ok(placement.within&&placement.hit&&!placement.clipped);assert.equal(placement.pointer,'none');
      assert.ok(placement.rect.top>=placement.bounds.bottom||placement.rect.bottom<=placement.bounds.top);
      assert.ok(close(placement.rect.left,target.box.left));
      await t.shot(tag+'-'+i);
    }
    await move(c,2,2);
    await c.until(()=>c.evaluate('!document.querySelector(".workbench-hint")&&window.galleryHintTimes.times.every(t=>t.removed)'),'tooltip hidden');
    const times=await c.evaluate('window.galleryHintTimes.times');
    const measurements=times.map(({enter,mounted,opaque,leave,removed},i)=>({name:names[i],delay:mounted-enter,
      rendered:opaque-enter,hide:removed-leave,oldGoneBeforeNew:i===0||times[i-1].removed<mounted}));
    t.log(tag+' milliseconds',{times,measurements});
    for(const m of measurements){
      assert.ok(m.delay>=425&&m.delay<2000&&m.rendered>=m.delay&&m.oldGoneBeforeNew,q(m));
      assert.ok(m.hide>=0&&m.hide<100,q(m));
    }
    await t.shot(tag+'-left');
  }finally{
    await c.evaluate('window.galleryHintTimes.stop();delete window.galleryHintTimes');
  }
}

export async function hints(c){
  const t=await controlDriver(c,hintFiles[0],'gallery-hints'),{d}=t;
  await t.focus();await t.press('开发工具','tools');
  await d.observe(ribbon+' [data-office-tab="developer"][aria-selected="true"]');
  const labels=['文本控件','下拉控件'];
  await timeHints(c,t,labels,'developer','content');
  await timeHints(c,t,['旧式复选框','旧式标签'],'disabled','legacy');
  await t.press('关闭开发工具');await t.to('home');
  await timeHints(c,t,['加粗'],'shortcut');
  assert.deepEqual((await d.word()).blocks,t.word.blocks);assert.equal((await d.status()).cursor,0);
  const title='站点复核',values=['待核','已核'];
  await t.focus();await t.press('开发工具','tools');
  const w=await t.submit(labels[1],{'标题':title,'选项（逗号分隔）':values.join(',')});
  const check=word=>{
    assert.equal(word.contentControls.length,t.word.contentControls.length+1);
    const added=word.contentControls.find(item=>item.title===title);
    assert.equal(added.type,'dropdown');assert.deepEqual(added.listItems.map(item=>item.displayText),values);
    assert.deepEqual([added.selectedValue,added.text],['待核','待核']);
  };
  check(w);check((await t.cold('drop')).w);c.passed('UI-G010');
}
