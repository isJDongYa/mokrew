import assert from 'node:assert/strict';
import {open,q} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const files=['docx-46-cedar-well-input-clipboard.docx'];
const menu='.menu[data-word-menu][role=menu]';
const item=label=>menu+' [role=menuitem][aria-label='+q(label)+']';
const inspect=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');

export async function cornerMenu(c){
  const clip=await installMemoryClipboard(c);
  try{await clip.clear();await exercise(c);assert.deepEqual(await clip.read(),{})}
  finally{await clip.dispose()}
  c.passed('UI-E037');
}

async function exercise(c){
  const key='corner-menu',t=await open(c,files[0],key),{d}=t;
  assert.ok(t.report.source.startsWith('fd5a3a1e6307'));
  const last=d.line('00004614'),index=t.word.blocks.findIndex(b=>b.id==='word:para:00004614');
  const original=t.word.blocks[index].text,term='inspector',start=original.indexOf(term);
  assert.equal(original,'Closing gate signed by the evening inspector.');
  await c.resize(842,764);await c.until(()=>c.evaluate('innerWidth===842&&innerHeight===764'),'compact editor');
  const zoom='.word-zoom-controls input[data-zoom]';
  await c.valueOf(zoom,'260%');
  await c.until(()=>inspect(c,s=>Number(document.querySelector(s)?.closest('.office-page').style.getPropertyValue('--word-page-zoom'))===2.6,last),'reader zoom');
  await d.clickGlyph(last,start+1);
  assert.equal(await d.select(last,last,start,start+term.length,true),term);
  const retained=()=>inspect(c,()=>({text:getSelection().toString(),direction:getSelection().direction}));
  const edge=async adjust=>inspect(c,(s,adjust)=>{
    const body=document.querySelector(s).closest('.document-body'),b=body.getBoundingClientRect();
    const r=getSelection().getRangeAt(0).getBoundingClientRect();
    if(adjust){
      body.scrollBy({left:r.right-b.right+22,top:r.bottom-b.bottom+22,behavior:'instant'});return true;
    }
    const x=r.right-7,y=r.top+r.height/2;
    return {selection:r.toJSON(),width:innerWidth,height:innerHeight,right:b.right-r.right,bottom:b.bottom-r.bottom,
      hit:document.querySelector(s).contains(document.elementFromPoint(x,y)),x,y};
  },last,adjust);
  await edge(true);await t.idle();
  const point=await edge(false);t.log('bottom right',point);
  assert.ok(point.hit&&point.right>=0&&point.right<45&&point.bottom>=0&&point.bottom<45,q(point));
  assert.ok(point.width-point.x<95&&point.height-point.y<114);
  await c.shot(key+'-selection');
  const {x,y}=point;
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{
    type,x,y,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  const child=item('文字格式'),paste=item('选择性粘贴');
  await d.observe(child+'[aria-haspopup=menu]');await d.observe(paste+':disabled .menu-disabled-label small');
  const focus=()=>c.evaluate('document.activeElement.ariaLabel');
  const press=async(name,n)=>{await d.press(name,name,n);await t.idle()};
  const boxes=async(label,count)=>{
    await c.until(()=>inspect(c,(s,n)=>{
      const all=[...document.querySelectorAll(s)];
      return all.length===n&&all.every(p=>getComputedStyle(p).opacity==='1'&&Math.abs(p.offsetWidth-p.getBoundingClientRect().width)<.6);
    },menu,count),'settled '+label);
    const rects=await inspect(c,s=>[...document.querySelectorAll(s)].map(n=>n.getBoundingClientRect().toJSON()),menu);
    t.log(label,{rects,focus:await focus()});
    for(const r of rects){
      assert.ok(r.width>115&&r.height>92&&r.left>=5&&r.top>=5&&r.right<=point.width-5&&r.bottom<=point.height-5,q(r));
    }
    assert.ok(rects[0].bottom<=y-2&&rects[0].right<=x+1);
    if(count===2)assert.ok(rects[1].right<=rects[0].left+4,q(rects));
  };
  await boxes('first layer',1);
  const status=await inspect(c,s=>{
    const b=document.querySelector(s),p=b.closest('[role=menu]'),box=p.getBoundingClientRect();
    const visible=n=>{
      const r=n.getBoundingClientRect();
      return r.width>0&&r.height>0&&r.left>=box.left&&r.top>=box.top&&r.right<=box.right&&r.bottom<=box.bottom;
    };
    const why=b.querySelector('small'),kbd=b.querySelector('kbd');
    return {disabled:b.disabled,reason:why.textContent,description:b.getAttribute('aria-description'),
      visible:visible(why)&&visible(kbd),shortcut:kbd.textContent};
  },paste);
  t.log('paste unavailable',status);
  assert.ok(status.disabled&&status.visible);assert.equal(status.reason,'剪贴板中没有此处可用的内容。');
  assert.equal(status.reason,status.description);assert.equal(status.shortcut,process.platform==='darwin'?'⌃⌘V':'Ctrl+Alt+V');
  await c.shot(key+'-first');await press('Home',36);
  const path=[];
  for(let i=0;i<24;i++){
    path.push(await focus());
    if(path.at(-1)==='文字格式')break;
    await d.press('ArrowDown','ArrowDown',40);
  }
  t.log('focus path',{path});assert.equal(path.at(-1),'文字格式');assert.ok(!path.includes('选择性粘贴'));
  for(const [keyName,code] of [['ArrowLeft',37],['Escape',27]]){
    await press('ArrowRight',39);await d.observe(child+'[aria-expanded=true][data-word-submenu=left]');
    await boxes('submenu '+keyName,2);assert.equal(await focus(),'加粗');
    await press('ArrowDown',40);assert.equal(await focus(),'斜体');
    await c.shot(key+'-'+keyName);
    await press(keyName,code);await boxes('back '+keyName,1);
    await d.observe(child+'[aria-expanded=false]:focus');
  }
  await press('Escape',27);await c.until(()=>inspect(c,s=>!document.querySelector(s),menu),'close root menu');
  assert.deepEqual(await retained(),{text:term,direction:'backward'});
  const before=await d.status();assert.deepEqual([before.cursor,before.dirty],[0,false]);
  assert.deepEqual((await d.word()).blocks,t.word.blocks);
  const replacement='observer',check=async(stage,applied)=>{
    const blocks=structuredClone((await d.word()).blocks),expected=structuredClone(t.word.blocks);
    const text=applied?original.replace(term,replacement):original;
    assert.equal(blocks[index].text,text);
    assert.equal(blocks[index].runs.map(r=>r.text).join(''),text);
    if(applied){
      const [a]=blocks.splice(index,1),[b]=expected.splice(index,1);
      assert.equal(a.id,b.id);assert.deepEqual(a.paragraphFormat,b.paragraphFormat);
    }
    assert.deepEqual(blocks,expected);t.log(stage,{text,cursor:(await d.status()).cursor});
  };
  await t.edit(()=>d.typing(replacement));await check('replaced',true);await t.round(check);
  await d.expect(last,original.replace(term,replacement));await c.shot(key+'-replaced');
  const {changed}=await t.save();assert.deepEqual(changed,['word/document.xml']);await check('reopened',true);
  d.record(key,files[0],t.report);
}
