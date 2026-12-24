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
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t408Fixtures = ['docx-01-operations-handbook.docx'];
const digest = data => createHash('sha256').update(data).digest('hex');
const hash = file => digest(readFileSync(file));
const ribbon = '.document-ribbon:not([hidden])';
const tab = id => ribbon+' [data-office-tab="'+id+'"]';
const button = name => ribbon+' button[aria-label="'+name+'"]:enabled';
const cell = '.document-body [data-word-cell] p[data-inline-editable]';
const image = '.document-body [data-word-picture="1"]';
const preview = '.word-table-border-preview > span';
const top = image+' [data-word-crop-handle="top"]';

export const checkToolTheme=context=>runTools(context,true);
export const checkDocxT408=context=>runTools(context,false);
async function runTools(context,themeTest) {
  const { call, evaluate, shot, saveDocument, reopenSavedOffice, valueOf, until, passed, mediaFixture, project, ui, mousePoint } = context;
  const { name, p, clickGlyph, click, record, word, status, typing, press, history, observe, idle } = await setupWordRibbon(context,t408Fixtures[0]);
  await valueOf('.word-status-tools input[data-zoom]','104%');
  const copy = join(project,name), source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const fingerprint = hash(source);
  assert.notEqual(statSync(copy).ino,statSync(source).ino);
  assert.equal(hash(copy),fingerprint);
  const original = await word(), base = await status(), events = [];
  const themes=[];
  const pair=async(label,selector,colors)=>{
    if(!themeTest)return;
    await observe(selector);
    const sample=async theme=>{
      await context.host.runtime.dispatch('settings.set',{values:{appearance:{theme}}});
      await until(()=>evaluate('document.documentElement.dataset.theme==='+JSON.stringify(theme)),'tool tone '+theme);
      await idle();
      await evaluate('Promise.all('+ui(selector)+'.getAnimations().filter(a=>a instanceof CSSTransition).map(a=>a.finished.catch(()=>{}))).then(()=>true)');
      const data=await evaluate('('+function([selector,colors]){
        const node=document.querySelector(selector);
        if(!node)return;
        const r=node.getBoundingClientRect(),css=getComputedStyle(node);
        return {box:[r.x,r.y,r.width,r.height],colors:colors.map(k=>css[k]),events:css.pointerEvents,
          cursor:css.cursor,theme:document.documentElement.dataset.theme};
      }+')('+JSON.stringify([selector,colors])+')');
      console.log(label,theme,JSON.stringify(data));assert.ok(data);
      assert.ok(data.box[2]>0 && data.box[3]>0);
      await shot('surface-tools-'+label+'-'+theme);
      return data;
    };
    const light=await sample('light'),dark=await sample('dark');
    assert.deepEqual(dark.box,light.box);
    // The document pen itself is the user's color, including while previewing.
    for(const [i,k] of colors.entries()){
      if(label==='guide'&&k==='borderTopColor')assert.equal(light.colors[i],dark.colors[i]);
      else assert.notEqual(light.colors[i],dark.colors[i],label+' '+k);
    }
    themes.push({label,selector,colors,light,dark});
  };
  const move = (pos,held=false) => call('Input.dispatchMouseEvent',{type:'mouseMoved',...pos,button:held?'left':'none',buttons:+held});
  const down = pos => call('Input.dispatchMouseEvent',{type:'mousePressed',...pos,button:'left',buttons:1,clickCount:1});
  const up = pos => call('Input.dispatchMouseEvent',{type:'mouseReleased',...pos,button:'left',buttons:0,clickCount:1});
  const snapshot = async (label,expected) => {
    await idle();
    const state = await evaluate(`(()=>{
      const root=document.querySelector('.document-body');
      const count=sel=>root.querySelectorAll(sel).length;
      const modes=[root.dataset.wordFormatBrush,root.dataset.wordTableBorderTool,count('.word-picture-crop-stage')?'crop':'',
        root.hasAttribute('data-word-object-box')?'box':''].filter(Boolean);
      const cursor=getComputedStyle(${ui(p)}.querySelector('.word-run')).cursor;
      return {modes,cursor:cursor.includes('svg+xml')?'brush':cursor,
        hit:root.hasAttribute('data-word-table-border-hit'),preview:count('.word-table-border-preview,.word-table-border-format-preview'),
        crop:count('[data-word-crop-handle]'),ghost:count('.word-group-box-preview'),
        edge:getComputedStyle(${ui(cell)}).cursor.split(',').at(-1),
        pressed:[...document.querySelectorAll('.document-ribbon button[aria-pressed=true]')].map(n=>n.ariaLabel)
          .filter(label=>['格式刷','绘制边框','擦除边框','裁剪图片','框选对象'].includes(label))};
    })()`);
    console.log(label,JSON.stringify(state));
    assert.deepEqual(state.modes,expected?[expected]:[],label);
    if (expected!=='draw') {assert.equal(state.hit,false);assert.equal(state.preview,0)}
    if (expected!=='crop') assert.equal(state.crop,0);
    if (expected!=='box') assert.equal(state.ghost,0);
    assert.ok(state.pressed.every(label=>label===({once:'格式刷',draw:'绘制边框',crop:'裁剪图片',box:'框选对象'})[expected]));
    if (!expected) assert.ok(!['brush','crosshair','copy'].includes(state.cursor));
    const now=await status();
    assert.deepEqual([now.cursor,now.revision,now.dirty],[base.cursor,base.revision,base.dirty]);
    assert.deepEqual(await word(),original);
    assert.equal(hash(copy),fingerprint);
    events.push({label,...state,cursorIndex:now.cursor});
    await shot('t408-'+label);
    return state;
  };
  await observe(cell);
  await clickGlyph(cell,1);
  await click(tab('home'));
  await click(button('格式刷'));
  assert.equal((await snapshot('paint','once')).cursor,'brush');
  await pair('brush',p+' .word-run',['cursor']);
  await click(tab('table'));
  await snapshot('table');
  await click(button('绘制边框'));
  const edge=await evaluate(`(()=>{const rect=${ui(cell)}.closest('[data-word-cell]').getBoundingClientRect();
    return {x:rect.left+rect.width/2,y:rect.bottom-1}})()`);
  await move(edge);
  await observe(preview);
  await pair('guide',preview,['borderTopColor','cursor']);
  assert.ok((await snapshot('draw','draw')).hit);
  await evaluate(ui(image)+'.scrollIntoView({block:"center"})');
  await click(image);
  await pair('rotation',image+' .word-picture-rotate',['backgroundColor','borderTopColor']);
  await click(button('裁剪图片'));
  await observe(top);
  const grip=await mousePoint(top), end={...grip,y:grip.y+21};
  await down(grip);await move(end,true);await up(end);
  await pair('crop',image+' .word-picture-crop-box',['boxShadow','outlineColor']);
  assert.ok((await snapshot('crop','crop')).crop>0);
  await click(tab('view'));
  await snapshot('view');
  await move(grip);
  assert.equal(await evaluate(`!!document.elementFromPoint(${grip.x},${grip.y})?.closest('.word-picture-crop-stage')`),false);
  await click(button('框选对象'));
  await snapshot('box','box');
  await click(tab('home'));
  await snapshot('home');
  await clickGlyph(p,2);
  await click(tab('view'));
  await click(button('框选对象'));
  const spot=await mousePoint(p), corner={x:spot.x+28,y:spot.y+36};
  await down(spot);await move(corner,true);
  await observe('.word-group-box-preview');
  await pair('box','.word-group-box-preview',['backgroundColor','borderTopColor']);
  assert.equal((await snapshot('drag','box')).ghost,1);
  await press('Escape','Escape',27);
  await up(corner);
  await snapshot('escape');
  await click(tab('home'));
  await clickGlyph(p,2);
  await snapshot('body');
  await pair('caret',p+' .word-run',['caretColor']);
  const marker='切换复核', index=2;
  const after=original.blocks[4].text.slice(0,index)+marker+original.blocks[4].text.slice(index);
  await typing(marker);
  const test=async (changed)=>{
    await until(async()=> (await status()).cursor===base.cursor+Number(changed),'single history entry');
    const doc=await word();
    assert.equal(doc.blocks[4].text,changed?after:original.blocks[4].text);
    assert.deepEqual(doc.blocks.filter(b=>['table','image'].includes(b.type)),original.blocks.filter(b=>['table','image'].includes(b.type)));
  };
  await test(true);
  await history('撤销');await test(false);
  await history('重做');await test(true);
  if(themeTest){
    const {clickWordRibbon}=await import('./docx-ribbon-controls.mjs');
    const show=async()=>{
      await until(async()=>{
        await evaluate(ui(image)+'.scrollIntoView({block:"center"})');await idle();
        return evaluate('(()=>{const r='+ui(image)+'.getBoundingClientRect();return r.top>140&&r.bottom<innerHeight-55})()');
      },'image remains visible after history navigation');
      await click(image);
    };
    await show();
    await clickWordRibbon(context,'button[aria-label="文字环绕"]:enabled');
    await click('.overlay-layer [role=menu] button[aria-label="四周型"]');
    const floating=image+'[data-word-floating-anchor]';
    await observe(floating);
    await history('撤销');await observe(image+':not([data-word-floating-anchor])');
    await history('重做');await observe(floating);
    await show();const previous=await word(),before=await status();
    const at=await mousePoint(floating),dest={x:at.x+33,y:at.y-46};
    await down(at);await move(dest,true);await observe('.word-floating-drag-ghost');
    await pair('ghost','.word-floating-drag-ghost',['borderTopColor','backgroundColor']);
    await pair('horizontal','.word-floating-drag-horizontal',['borderTopColor']);
    await pair('vertical','.word-floating-drag-vertical',['borderLeftColor']);
    await press('Escape','Escape',27);await up(dest);
    await clickGlyph(p,3);await idle();
    assert.equal(await evaluate('document.querySelectorAll(".word-floating-drag,.word-group-box-preview,.word-picture-crop-stage,.word-table-border-preview,[data-word-object-box],[data-word-floating-moving],.word-picture[data-selected]").length'),0);
    assert.deepEqual(await word(),previous);assert.equal((await status()).cursor,before.cursor);
    await shot('surface-tools-end');
  }
  await saveDocument();await reopenSavedOffice(name,p);
  const reopened=await word();
  assert.equal(reopened.blocks[4].text,after);
  assert.deepEqual(reopened.blocks.find(b=>b.type==='image').crop,original.blocks.find(b=>b.type==='image').crop);
  assert.equal(hash(source),fingerprint);
  await shot('t408-reopened');
  record('t408-tools',name,{fingerprint,events,after,compiled:hash(copy)});
  if(themeTest){
    assert.equal(reopened.blocks.find(b=>b.type==='image').anchor?.wrap,'square');
    record('surface-tools',name,themes);passed('UI-G024');
  }
  passed('DOCX-T-408');
}
