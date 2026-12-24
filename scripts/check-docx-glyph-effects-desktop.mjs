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
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {characters,menuItem,handbook} from './check-docx-character-width-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export {handbook};
const dialog='dialog[open][aria-label="设置文本效果格式"]';
const field=name=>dialog+' [name="'+name+'"]';
const palette='.word-font-palette[aria-label="字体颜色"]';
const button=label=>' button[aria-label="'+label+'"]';
const identity=run=>[run.text,run.fontSize,run.fontFamily,run.color];
const edit='button.document-mode[aria-label="编辑"]';

async function title(c,key){
  const tools=await characters(c,key);
  const {d,select,action,note,read,original,selector,body,reopen,relax}=tools;
  const next=await read(body.items[1].id),count=original.length;
  const choose=async(category,item,end=count)=>{
    assert.equal(await select(0,end),original.text.slice(0,end));
    await d.tool('文字效果');
    assert.equal(await d.node(menuItem(category),'n.ariaHasPopup'),'menu');
    await d.click(menuItem(category));
    await d.click(menuItem(item));
  };
  const properties=async(end=count,tab=2)=>{
    await select(0,end);await d.tool('文字效果');
    await d.click(menuItem('更多设置…'));
    await d.observe(dialog);
    if(tab===2)await d.click(dialog+' [role=tab]:nth-child(2)');
  };
  const check=async()=>{
    const result=await reopen();
    assert.deepEqual(await read(next.id),next);
    assert.equal(result.cold.text,original.text);
    return result;
  };
  const style=async()=>d.node(selector+' .word-run',`(()=>{
    const s=getComputedStyle(n),range=new Range();range.selectNodeContents(n);
    return {text:n.textContent,ink:s.webkitTextFillColor,shadow:s.textShadow,reflection:s.webkitBoxReflect,
      outline:s.webkitTextStrokeColor,width:s.webkitTextStrokeWidth,gradient:s.backgroundImage,glyphs:range.getBoundingClientRect().toJSON(),rect:n.getBoundingClientRect().toJSON()};
  })()`);
  const sample=async(phase)=>{
    await d.clickGlyph(selector,1);await relax();
    const current=await style(),r=current.rect;
    const image=await loadImage(Buffer.from((await c.call('Page.captureScreenshot',{format:'png'})).data,'base64'));
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.drawImage(image,0,0);
    const area=(start,end)=>{
      const y=Math.round(start),h=Math.round(end)-y;
      const width=Math.floor(r.width);
      const {data}=ctx.getImageData(Math.floor(r.x),y,width,h);
      const totals={dark:0,blue:0,red:0,rows:[]};
      for(let row=0;row<h;row++){
        let ink=0;
        for(let i=0;i<width;i++){
          const n=4*(row*width+i);
          if(Math.max(...data.subarray(n,n+3))<237){ink++;totals.dark++}
          if(data[n+2]-data[n]>10)totals.blue++;
          if(data[n]-data[n+2]>10)totals.red++;
        }
        totals.rows.push(ink);
      }
      return totals;
    };
    const line=current.glyphs;
    const ink=area(line.top-6,line.bottom),lower=area(line.bottom-6,line.bottom+line.height);
    note('pixels-'+phase,{current,ink,lower});await c.shot(key+'-paper-'+phase);
    return {current,ink,lower};
  };
  return {...tools,choose,check,sample,style,count,properties};
}

export async function glyphShadow(c){
  const {d,action,note,original,choose,check,select,properties,style,read,count}=await title(c,'shadow');
  const {after}=await action('outline',()=>choose('艺术字','深蓝',4));
  const [first,tail]=after.runs;
  assert.equal(first.text,original.text.slice(0,4));assert.equal(first.glyphFill,'#155982');
  assert.equal(first.glyphOutline.width,.75);assert.equal(first.glyphShadow.direction,45);
  assert.equal(tail.text,original.text.slice(4));assert.equal(tail.glyphFill,undefined);assert.equal(tail.glyphShadow,undefined);
  const depth=(await d.status()).cursor;
  await properties(count);
  assert.ok(await d.node(field('glyphShadow'),'n.indeterminate'));
  await c.shot('shadow-mixed');
  await d.press('Escape','Escape',27);
  await properties(4);
  assert.ok(await d.node(field('glyphShadow'),'n.checked'));
  for(const [name,value] of Object.entries({direction:45,distance:2,alpha:45,blur:3})){
    assert.equal(await d.node(field('glyphShadow.'+name),'n.valueAsNumber'),value);
  }
  const preview=dialog+' .word-font-sample span';
  const old=await d.node(preview,'getComputedStyle(n).textShadow');
  await d.change(field('glyphShadow.direction'),180);await d.change(field('glyphShadow.distance'),6);
  const changed=await d.node(preview,'getComputedStyle(n).textShadow');
  assert.notEqual(changed,old);assert.match(changed,/-8px/u);
  note('preview',{old,changed});await c.shot('shadow-preview');
  await d.click(dialog+button('取消'));assert.equal((await d.status()).cursor,depth);assert.deepEqual(await read(),after);
  const {after:moved}=await action('right',()=>choose('阴影','向右偏移',4));
  assert.deepEqual(moved.runs[0].glyphShadow,{color:'#000000',direction:0,distance:4,blur:1,alpha:.45});
  const rendered=await style();note('right',{rendered});assert.match(rendered.shadow,/5\.33\d*px 0px/u);
  const {after:removed}=await action('clear',()=>choose('阴影','无阴影',4));
  assert.equal(removed.runs[0].glyphShadow,undefined);assert.deepEqual(removed.runs[0].glyphOutline,first.glyphOutline);
  assert.equal(removed.runs[0].glyphFill,first.glyphFill);
  const {after:up}=await action('up',()=>choose('阴影','向上偏移',4));
  assert.equal(up.runs[0].glyphShadow.direction,270);
  assert.deepEqual(up.runs[1],tail);
  assert.equal(await select(0,4),first.text);
  await action('bold',()=>d.tool('加粗'));
  const {cold}=await check();assert.ok(cold.runs[0].bold);
  assert.deepEqual(cold.runs[0].glyphShadow,up.runs[0].glyphShadow);
  assert.match((await style()).shadow,/0px -4px/u);
  c.passed('UI-H017','UI-H018','UI-H023');
}

export async function glyphGlow(c){
  const {action,original,choose,check,sample,style}=await title(c,'glow');
  const small=await action('small',()=>choose('发光','深蓝 3 磅'));
  const blue=await sample('small');
  assert.deepEqual(small.after.runs[0].glyphGlow,{color:'#155982',radius:3,alpha:.65});
  const large=await action('large',()=>choose('发光','红色 7 磅'));
  const red=await sample('large');
  assert.deepEqual(large.after.runs[0].glyphGlow,{color:'#B43342',radius:7,alpha:.65});
  assert.deepEqual(identity(original.runs[0]),identity(large.after.runs[0]));
  assert.ok(blue.ink.blue>60 && red.ink.red>blue.ink.blue && blue.ink.dark>500 && red.ink.dark>500);
  assert.equal(blue.current.ink,red.current.ink);
  assert.equal(blue.current.rect.width,red.current.rect.width);
  await check();assert.equal((await style()).shadow,red.current.shadow);
  c.passed('UI-H020');
}

export async function glyphReflection(c){
  const {d,action,note,original,choose,check,select,sample,style,count}=await title(c,'reflect');
  const base=await sample('base');
  const {after}=await action('reflection',()=>choose('倒影','紧密倒影'));
  assert.deepEqual(after.runs[0].glyphReflection,{distance:1,alpha:.5,extent:.9});
  const reflected=await sample('tight');
  assert.deepEqual(reflected.current.glyphs,base.current.glyphs);
  const extra=reflected.lower.rows.map((n,i)=>n-base.lower.rows[i]);
  const pixels=extra.reduce((a,b)=>a+b,0);note('mirror',{extra,pixels});
  assert.ok(pixels>100 && pixels<reflected.ink.dark);
  assert.ok(extra.findIndex(n=>n>=5)>0 && extra.slice(-3).every(n=>n<5));
  const clip=await installMemoryClipboard(c);
  try{
    assert.equal(await select(0,count),original.text);await d.tool('复制');
    const copied=await c.until(async()=>{const v=await clip.read();return v['text/html']&&v},'copy one reflected title');
    const rich=await c.evaluate(`(()=>{const node=document.createElement('template');node.innerHTML=${JSON.stringify(copied['text/html'])};
      return node.content.textContent})()`);
    note('clipboard',{rich,plain:copied['text/plain']});
    assert.equal(rich,original.text);assert.equal(copied['text/plain'],original.text);
  }finally{await clip.dispose()}
  await check();assert.equal((await style()).reflection,reflected.current.reflection);
  c.passed('UI-H019');
}

export async function glyphGradient(c){
  const {d,action,note,original,check,read,properties,select,style,relax}=await title(c,'gradient');
  const more=palette+button('更多填充色');
  const tones='.word-extra-fills[aria-label="更多填充色"]';
  const tile=palette+' [data-word-gradient-start="0C416E"][data-word-angle="45"]';
  const show=async()=>{
    assert.equal(await select(0,5),original.text.slice(0,5));
    await d.tool('字体颜色选项');
    await d.observe(tile);
  };
  await show();
  const depth=(await d.status()).cursor;
  const layout=await d.node(tile,`({count:n.parentElement.querySelectorAll('button').length,
    gaps:n.parentElement.querySelectorAll('span[aria-hidden=true]:not([tabindex])').length,pressed:n.ariaPressed})`);
  assert.deepEqual(layout,{count:32,gaps:4,pressed:'false'});
  await d.click(palette+' .word-palette-gap');await d.observe(tile);
  await d.click(more);await d.observe(tones);
  const cells=await d.node(tones,"Array.from(n.querySelectorAll('button'),b=>b.ariaLabel)");
  assert.equal(cells.length,72);assert.ok(cells.every(name=>/^#[0-9a-f]{6}$/iu.test(name)));
  note('tones',{cells,layout});await c.shot('gradient-colors');
  await d.press('Escape','Escape',27);await relax();
  assert.ok(await d.node(more,'n===document.activeElement&&n.ariaExpanded==="false"'));
  await d.press('ArrowRight','ArrowRight',39);await d.observe(tones);
  await d.press('ArrowLeft','ArrowLeft',37);await relax();
  assert.ok(await d.node(more,'n===document.activeElement&&n.ariaExpanded==="false"'));
  assert.equal((await d.status()).cursor,depth);assert.deepEqual(await read(),original);
  const {after}=await action('apply',()=>d.click(tile));
  assert.deepEqual(after.runs[0].glyphFill,{color:'#0C416E',endColor:'#269ACE',angle:45,transparency:0});
  assert.equal(after.runs[1].glyphFill,undefined);assert.equal(after.runs[0].text,original.text.slice(0,5));
  const ink=await style();assert.match(ink.gradient,/135deg/u);note('direction',{ink});
  await check();assert.equal((await style()).gradient,ink.gradient);
  await d.click(edit);await relax();await show();
  assert.equal(await d.node(tile,'n.ariaPressed'),'true');await c.shot('gradient-tile');
  await d.press('Escape','Escape',27);await properties(5,1);
  assert.equal(await d.node(field('fillMode'),'n.value'),'gradient');
  assert.equal(await d.node(field('fillAngle'),'n.valueAsNumber'),45);
  await c.shot('gradient-dialog');await d.click(dialog+button('取消'));
  assert.deepEqual(await read(),after);
  c.passed('UI-H029','UI-H030');
}

export async function glyphColors(c){
  const {d,action,note,select,read,style,properties,check,relax}=await title(c,'colors');
  const theme=palette+' [data-word-theme-color="accent1"]:not([data-word-tint],[data-word-shade])';
  const red=palette+' fieldset:nth-of-type(2)'+button('#C00000');
  const show=async(start=0)=>{
    await select(start,start+2);await d.tool('字体颜色选项');await d.observe(red);
  };
  await show();await action('theme',()=>d.click(theme));
  await show();
  assert.equal(await d.node(theme,'n.ariaPressed'),'true');
  const current=await d.node(theme,'({title:n.title,selected:n.ariaPressed,color:getComputedStyle(n).backgroundColor})');
  assert.match(current.title,/强调色 1 #[\dA-F]{6}/u);
  await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(red)});
  assert.equal(await d.node(red,'n.title'),'#C00000');
  assert.ok(await c.evaluate('CSS.highlights.has("word-color-preview")'));
  const groups=await d.node(palette,"Array.from(n.querySelectorAll('fieldset'),g=>[g.querySelector('legend').textContent,g.querySelectorAll('button').length])");
  assert.deepEqual(groups.map(g=>g[0]),['主题色','标准色','渐变填充','最近使用']);
  note('palette',{groups,current});await c.shot('colors-groups');
  await action('standard',()=>d.click(red));
  await show();
  assert.equal(await d.node(red,'n.ariaPressed'),'true');
  assert.equal(await d.node(palette+' fieldset:last-of-type button','n.title'),'#C00000');
  const depth=(await d.status()).cursor;
  await d.click(palette+button('更多颜色'));
  await d.change('.word-more-colors input[aria-label="R"]',42);await c.shot('colors-more');
  await d.click('.word-more-colors'+button('取消'));
  assert.equal((await d.status()).cursor,depth);
  await properties(2,1);
  await d.change(field('fillMode'),'none');
  const {after:transparent}=await action('transparent',()=>d.click(dialog+' button[type=submit]'));
  assert.equal(transparent.runs[0].glyphFill,'none');assert.equal(transparent.runs[0].color,'#C00000');
  assert.equal((await style()).ink,'rgba(0, 0, 0, 0)');
  await show();await action('clear-color',()=>d.click(palette+button('无色')));
  const cleared=(await read()).runs[0];
  assert.equal(cleared.glyphFill,undefined);assert.equal(cleared.directFormat.color,undefined);
  assert.notEqual((await style()).ink,'rgba(0, 0, 0, 0)');
  await show(2);await action('auto',()=>d.click(palette+button('自动')));
  await relax();await check();c.passed('UI-G006');
}
