import assert from 'node:assert/strict';
import {strFromU8} from 'fflate';
import {open,book,action,ribbon,page,q} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export {book};
export const asian=['docx-53-cedar-well-east-asian-typography.docx'];
export const basin=['docx-97-basin-native-groups.docx'];
export const gantry=['docx-24-gantry-clearance-anchors.docx'];
const item=label=>'[role=menuitem][aria-label="'+label+'"]';
const ids=['970','971','972'];
const pick=id=>'[data-word-group-member="'+id+'"]';
const image=id=>'.document-body [data-word-picture="'+id+'"]';
const words=w=>w.blocks.map(b=>[b.type,b.styleId,b.text,b.runs?.map(r=>[r.text,r.bold,r.italic,r.fontSize,r.color,r.href])]);
const line=p=>'p[data-paragraph="'+p.id+'"]';
async function popup(ctx,life,group,label){
  const {click,d}=life;
  await click(ribbon+' [data-office-tab=home]');
  await clickWordRibbon(ctx,'button[aria-label="'+group+'"]');
  await d.observe(item(label));
}
async function hover(ctx,life,name,child){
  const {x,y}=await ctx.mousePoint(item(name));
  await ctx.call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
  await life.d.observe(item(child));
  await life.idle();
}

const extra='更多段落处理';
const extraItems=['转为空段分割风格','换行符转为回车','段落首行缩进转为空格','增加空段'];
const deletes=['删除空段','删除段首空格','删除空格','删除换行符'];
export async function flowPopup(ctx){
  const {evaluate,shot,until}=ctx;
  const life=await open(ctx,asian[0],'flow-popup');
  const {click,word,d,idle,log}=life;
  const original=words(word);
  const a=line(word.blocks[1]);
  const openMenu=async()=>{
    await d.select(a,a,0,1,true);
    await popup(ctx,life,'版式','段落整理');
  };
  await openMenu();
  const menu=()=>evaluate('Array.from(document.querySelectorAll("[role=menuitem]"),b=>[b.ariaLabel,b.disabled])');
  const layout=await menu();
  await hover(ctx,life,extra,extraItems[0]);
  const more=await menu();
  for(const label of extraItems)await d.observe(item(label)+':enabled');
  await shot('flow-more');
  await hover(ctx,life,'删除',deletes[0]);
  const remove=await menu();
  for(const label of deletes)await d.observe(item(label)+':enabled');
  assert.ok(!remove.some(([name])=>extraItems.includes(name)));
  await shot('flow-removal');
  log('submenus',{layout,more,remove});
  await d.press('Escape','Escape',27);await idle();
  if(await evaluate('!!document.querySelector("[role=menu]")'))await d.press('Escape','Escape',27);
  await idle();
  for(const [name,mode] of [['段落整理','line'],['中文版式','enclose'],['页面设置',null]]){
    await openMenu();await click(item(name));
    const dlg='dialog.word-settings[open]';
    await d.observe(dlg);
    const fields=await evaluate('(()=>{const p=document.querySelector("dialog.word-settings[open]");return [p.ariaLabel,p.querySelector("[name=action]")?.value]})()');
    assert.equal(fields[0],name);
    if(mode)assert.equal(fields[1],mode);
    await shot('flow-'+(mode||'page'));
    await d.press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector("dialog.word-settings[open]")'),'exit '+name);
    await until(()=>evaluate('getSelection().toString()==="记"'),'restore target');
    log('dialog',{name,fields,selection:'记'});
  }
  assert.deepEqual(words(await d.word()),original);
  assert.equal((await d.status()).cursor,0);
  ctx.passed('UI-T116+H100');
}
function seed(xml){
  const header='<w:p><w:pPr><w:pStyle w:val="Heading1"';
  const at=xml.indexOf('</w:p>',xml.indexOf(header))+6;
  assert.ok(at>5&&xml.includes(header));
  const run=(t,z,b=false)=>'<w:r><w:rPr><w:sz w:val="'+z+'"/>'+(b?'<w:b/>':'')+'</w:rPr><w:t xml:space="preserve">'+t+'</w:t></w:r>';
  const p=(id,s,pr='')=>'<w:p w14:paraId="BD00200'+id+'">'+pr+s+'</w:p>';
  const a=p(1,run('  风压 记录',20,true)+'<w:r><w:br/></w:r>'+run('后续记录',20));
  const b=p(2,run('　请确认 交接',32)+run('细则',32,true));
  const blank=p(3,'')+p(4,'');
  const link=p(5,'<w:hyperlink w:anchor="Point">'+run('　链接 内容',22)+'</w:hyperlink>');
  const tail=p(6,run('设备交接现场核对记录和交班资料重复检查。'.repeat(4),24),'<w:pPr><w:ind w:firstLine="480" w:firstLineChars="200"/></w:pPr>');
  return xml.slice(0,at)+a+b+blank+link+tail+xml.slice(at);
}
const sample=(w,n)=>w.blocks.find(b=>b.id==='word:para:BD00200'+n);
const outline=w=>w.blocks.filter(b=>b.type==='table'||b.styleId?.includes('Heading')||b.listType||b.numberingId||b.styleId==='Title').map(b=>[b.type,b.styleId,b.text]);
const get=w=>w.blocks.slice(4,11).map(p=>[p.text,p.paragraphFormat?.firstLineChars,p.paragraphFormat?.hangingChars,p.runs?.map(r=>[r.text,r.bold,r.fontSize])]);
async function format(ctx,key,label,mode,from,to,check,group){
  const life=await open(ctx,book[0],key,seed);
  const {d,word,log,idle,click,round,save}=life;
  const {evaluate,shot,until}=ctx;
  const a=sample(word,from),b=sample(word,to);
  assert.ok(a&&b);
  const original=words(word);
  const act=async()=>{
    await d.clickGlyph(line(a),1);
    await d.select(line(a),line(b),0,b.text.replace(/\n/gu,'').length);
    await popup(ctx,life,'版式',group||label);
    if(group)await hover(ctx,life,group,label);
    await click(item(label));
    await d.observe(d.modal+' select[name=action]');
    if(label==='段落整理')await d.fill('action',mode);
    assert.equal(await evaluate('document.querySelector(".word-settings [name=action]").value'),mode);
    const preview=await evaluate('document.querySelector(".word-settings-preview").textContent');
    log('preview',{label,mode,from,to,preview});
    assert.match(preview,/[1-9]\d* (?:段正文|处段落边界|个换行符)/u);
    await shot(key+'-preview');
    assert.deepEqual(words(await d.word()),original);
  };
  await act();
  if(group==='删除'||label==='段落整理'){
    await d.press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector("dialog.word-settings[open]")'),'cancel');
    assert.equal((await d.status()).cursor,0);assert.deepEqual(words(await d.word()),original);
    log('cancel',{cursor:0});await act();
  }
  await d.submit();await idle();
  const after=await d.word();
  log('changed',{sample:get(after)});
  const verify=async w=>{
    assert.deepEqual(outline(w),outline(word));
    assert.equal(w.sections.length,word.sections.length);
    assert.deepEqual(words({blocks:[sample(w,5)]}),words({blocks:[sample(word,5)]}));
    await check(w,word);
  };
  await verify(after);
  await shot(key+'-applied');
  await round(async stage=>{
    const w=await d.word();
    if(stage==='undo'){assert.deepEqual(words(w),original);assert.deepEqual(get(w),get(word))}
    else await verify(w);
    log(stage,{sample:get(w)});
  });
  if(mode==='hang'){
    const p=sample(after,6);
    await d.clickGlyph(line(p),3);await d.select(line(p),line(p),3,3);
    await life.edit(()=>d.typing('核'));
    await round(async stage=>{const w=await d.word();assert.equal(sample(w,6).paragraphFormat.hangingChars,2);
      assert.equal(sample(w,6).text,stage==='undo'?p.text:p.text.slice(0,3)+'核'+p.text.slice(3))});
  }
  const final=await d.word();
  const {b:parts}=await save();
  const saved=await d.word();
  await verify(saved);
  assert.deepEqual(words(saved),words(final));
  const xml=strFromU8(parts['word/document.xml']);
  assert.match(xml,/<w:hyperlink w:anchor="Point"/u);
  if(mode==='hang'||mode==='indent'){
    assert.match(xml,mode==='indent'?/w:firstLineChars="200"/u:/w:hangingChars="200"/u);
  }
  await shot(key+'-reopen');
  ctx.passed(key);
}
const at=(w,i)=>sample(w,i).text;
export const flowIndent=ctx=>format(ctx,'flow-indent','段落首行缩进2字符','indent',1,2,(w,word)=>{
  assert.deepEqual(words(w),words(word));assert.notEqual(sample(w,1).runs[0].fontSize,sample(w,2).runs[0].fontSize);
  for(const i of [1,2])assert.equal(sample(w,i).paragraphFormat.firstLineChars,2);
});
export const flowHang=ctx=>format(ctx,'flow-hang','文字悬挂对齐','hang',6,6,(w)=>{
  const p=sample(w,6);assert.equal(p.paragraphFormat.hangingChars,2);
  assert.equal(p.paragraphFormat.leftIndent,24);assert.ok(!p.paragraphFormat.firstLineChars);
});
export const flowClean=ctx=>format(ctx,'flow-clean','段落整理','trim',1,5,(w,word)=>{
  for(const i of [1,2])assert.equal(at(w,i),at(word,i).trimStart());
  assert.equal(w.blocks.length,word.blocks.length);
});
export const flowDelete=ctx=>format(ctx,'flow-delete','删除空段','empty',1,5,(w,word)=>{
  assert.equal(w.blocks.length,word.blocks.length-2);
  assert.ok(!sample(w,3)&&!sample(w,4));assert.equal(at(w,1),at(word,1));
},'删除');
export const flowSpaces=ctx=>format(ctx,'flow-spaces','删除空格','removeSpaces',1,2,(w,word)=>{
  for(const i of [1,2])assert.equal(at(w,i),at(word,i).replace(/[ 　]/gu,''));
},'删除');
export const flowBreaks=ctx=>format(ctx,'flow-breaks','段落重排','join',1,2,(w,word)=>{
  assert.equal(w.blocks.length,word.blocks.length-1);assert.equal(at(w,1),at(word,1).replace('\n','')+at(word,2));
  assert.equal(sample(w,1).runs[0].bold,true);assert.equal(sample(w,1).runs.at(-1).bold,true);
});
export const flowInsert=ctx=>format(ctx,'flow-insert','增加空段','insertEmpty',1,2,(w,word)=>{
  assert.equal(w.blocks.length,word.blocks.length+2);assert.equal(w.blocks[5].text,'');assert.equal(w.blocks[7].text,'');
},extra);
export const flowSeparate=ctx=>format(ctx,'flow-separate','转为空段分割风格','blankStyle',1,2,(w,word)=>{
  assert.equal(w.blocks.length,word.blocks.length+1);assert.equal(w.blocks[5].text,'');
},extra);
export const flowConvert=ctx=>format(ctx,'flow-convert','换行符转为回车','line',1,2,(w,word)=>{
  assert.equal(w.blocks.length,word.blocks.length+1);assert.equal(w.blocks[5].text,'后续记录');
},extra);
export const flowExpand=ctx=>format(ctx,'flow-expand','段落首行缩进转为空格','spaces',6,6,(w,word)=>{
  assert.equal(at(w,6),'　　'+at(word,6));assert.ok(!sample(w,6).paragraphFormat?.firstLineIndent);
},extra);


const graphics=w=>w.blocks.flatMap(b=>(b.runs??[]).map(r=>r.image).filter(Boolean));
const geom=w=>graphics(w).map(i=>[i.drawingId,i.drawingKind,i.placement,i.group?.items[0]?.rotation??i.rotation,i.width,i.height,i.anchor?.horizontal?.offset,i.anchor?.vertical?.offset,i.anchor?.relativeHeight,i.anchor?.wrap,i.hidden===true,i.crop]);
async function shape(ctx,key,files){
  const {evaluate,shot,until,mouseClick,mousePoint,call}=ctx;
  const life=await open(ctx,files[0],key);
  const {log,d,click,idle,save,round,word}=life;
  const show=async()=>{
    await popup(ctx,life,'排列','文字环绕');
    const menu=await evaluate('Array.from(document.querySelectorAll("[role=menuitem]"),n=>[n.ariaLabel,n.disabled])');
    log('arrange',{menu});
  };
  const change=async(stage,action,check)=>{
    const before=await d.word();
    await life.edit(action);
    const after=await d.word();
    log(stage,{before:geom(before),after:geom(after)});
    await shot(key+'-'+stage);
    await round(async s=>{
      assert.deepEqual(geom(await d.word()),geom(s==='undo'?before:after));
      await check?.(s);
      log(s,{action:stage});
    });
    return after;
  };
  const reopen=async after=>{
    const {b}=await save();const saved=await d.word();
    assert.deepEqual(geom(saved),geom(after));
    // A native group has one anchor, so its split objects can be adjacent
    // image blocks. Compare all manuscript paragraphs, preserving their order.
    const body=w=>words({blocks:w.blocks.filter(b=>b.type==='paragraph')
      .map(p=>({...p,runs:p.runs?.filter(r=>!r.image)}))});
    assert.deepEqual(body(saved),body(word));
    await shot(key+'-reopen');
    return strFromU8(b['word/document.xml']);
  };

  return {...life,show,change,reopen};
}

async function choose3(ctx,life){
  const {mousePoint,call,evaluate}=ctx;
  const {click,d,idle}=life;
  await click(pick(ids[0]));
  for(const id of ids.slice(1)){
    const p=await mousePoint(pick(id));
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...p,modifiers:8,button:'left',buttons:+(type==='mousePressed'),clickCount:1});
  }
  await d.observe('.word-group-selection-outline');
  await idle();
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("[data-word-group-selected]"),n=>n.dataset.wordGroupMember).sort()'),ids);
}
async function bounds(ctx,grouped=false){
  const selectors=ids.map(id=>grouped?'.word-shape-group [data-diagram-model="'+id+'"]':id==='972'?image(id)+' .word-picture-surface':'[data-word-native-shape="'+id+'"]');
  await ctx.until(()=>ctx.evaluate(q(selectors)+'.every(s=>document.querySelector(s)?.getBoundingClientRect().width>0)'),'paint all three members');
  return ctx.evaluate(`(()=>{
    const page=document.querySelector('.office-page[data-document-page="1"]').getBoundingClientRect();
    return ${q(selectors)}.map(s=>{
      const r=document.querySelector(s).getBoundingClientRect();
      return [r.left-page.left,r.top-page.top,r.width,r.height];
    });
  })()`);
}
const near=(a,b,delta=1.8)=>a.forEach((r,i)=>r.forEach((v,j)=>assert.ok(Math.abs(v-b[i][j])<=delta,q({a,b,i,j}))));


export async function flowAlign(ctx){
  const life=await shape(ctx,'flow-align',basin);
  const {click,show,log,change,reopen}=life;
  await show();await click(item('对齐'));await life.d.observe(item('左对齐')+':disabled');
  await ctx.shot('align-empty');
  for(let i=0;i<2;i++)await life.d.press('Escape','Escape',27);
  await choose3(ctx,life);
  const before=await bounds(ctx);
  await show();await click(item('对齐'));
  const changed=await change('left',()=>click(item('左对齐')));
  const positioned=await bounds(ctx);
  log('geometry',{before,positioned});
  assert.ok(Math.max(...positioned.map(b=>b[0]))-Math.min(...positioned.map(b=>b[0]))<8);
  assert.notDeepEqual(before,positioned);
  await reopen(changed);near(positioned,await bounds(ctx));ctx.passed('flow-align');
}


export const flowGroup=ctx=>groupScenario(ctx,'flow-group',false);
export const flowSpin=ctx=>groupScenario(ctx,'flow-spin',true);
async function groupScenario(ctx,key,spin){
  const life=await shape(ctx,key,basin);
  const {click,show,d,log,change,reopen,word,idle}=life;
  const original=await bounds(ctx);
  await choose3(ctx,life);await show();await ctx.shot(key+'-menu');
  const group=await change('combine',()=>click(item('组合')));
  const id=graphics(group)[0].drawingId;
  assert.equal(graphics(group).length,1);
  assert.equal(graphics(group)[0].drawingKind,'shape-group');
  const start=await bounds(ctx,true);
  near(start,original);
  await click(pick(id));await d.observe('.word-group-selection-outline');
  const moved=await change('drag',async()=>{
    const a=await ctx.mousePoint('[data-word-group-transform=move]');
    const b={x:a.x+16,y:a.y+26};
    for(const type of ['mousePressed','mouseMoved','mouseReleased']){
      await ctx.call('Input.dispatchMouseEvent',{type,...(type==='mousePressed'?a:b),button:'left',buttons:+(type!=='mouseReleased'),clickCount:1});
      if(type==='mouseMoved'){await d.observe('.word-group-transform-preview');await ctx.shot(key+'-dragging')}
    }
  });
  let end=await bounds(ctx,true);
  near(end,start.map(([x,y,w,h])=>[x+16,y+26,w,h]));
  assert.deepEqual(graphics(group)[0].group.items[0].items.map(i=>i.modelId),ids);
  assert.deepEqual(graphics(moved)[0].group.items[0].items.map(i=>i.modelId),ids);
  const crop=graphics(word)[2].crop;
  assert.deepEqual(graphics(moved)[0].group.items[0].items[2].crop,crop);
  if(spin){
    await click(pick(id));await show();await click(item('旋转'));
    const rotated=await change('right',()=>click(item('向右旋转 90°')));
    assert.equal(graphics(rotated)[0].group.items[0].rotation,90);
    const turn=await bounds(ctx,true);
    log('rotated',{end,turn,crop});
    assert.notDeepEqual(end,turn);
    end=turn;
    await click(pick(id));await show();await click(item('旋转'));
    const twice=await change('twice',()=>click(item('向右旋转 90°')));
    assert.equal(graphics(twice)[0].group.items[0].rotation,180);
    const cursor=(await d.status()).cursor;
    await d.history('撤销');await life.wait(cursor-1);
    await ctx.until(async()=>graphics(await d.word())[0]?.group?.items[0]?.rotation===90,'return to quarter turn');
    near(end,await bounds(ctx,true));
  }
  await click(pick(id));await show();await ctx.shot(key+'-ungroup-menu');
  const after=await change('ungroup',()=>click(item('取消组合')),async stage=>{
    if(stage!=='undo')return;
    await click(pick(id));await d.observe('.word-group-selection-outline');
    const handles=await ctx.evaluate('Array.from(document.querySelectorAll(".word-group-selection-outline"),o=>Array.from(o.querySelectorAll("[data-word-group-transform]"),n=>n.dataset.wordGroupTransform))');
    assert.deepEqual(handles,[['move','resize']]);
    log('undo-handles',{handles});await ctx.shot(key+'-undo-handles');
  });
  assert.deepEqual(graphics(after).map(i=>i.drawingId),ids);
  assert.deepEqual(graphics(after).map(i=>i.rotation??0),spin?[90,105,90]:[0,15,0]);
  assert.deepEqual(graphics(after)[2].crop,crop);
  const free=await bounds(ctx);
  near(end,free);
  log('coordinates',{original,start,end,free});
  for(const id of ids){await click(pick(id));await d.observe(pick(id)+'[data-word-group-selected]')}
  const xml=await reopen(after);
  assert.doesNotMatch(xml,/<wpg:wgp[ >]/u);assert.equal(xml.match(/<wp:anchor\s/gu)?.length,3);
  near(end,await bounds(ctx));ctx.passed(key);
}
async function imageMenu(ctx,key){
  const life=await shape(ctx,key,book);
  const {d,click,idle,show}=life;
  await d.clickGlyph(d.line('E0000001'),3);
  await show();await d.observe(item('文字环绕')+':disabled');
  await d.observe(item('组合')+':disabled');
  await ctx.shot(key+'-empty');
  await d.press('Escape','Escape',27);await idle();
  const pick=async()=>{
    await ctx.evaluate('document.querySelector('+q(image('1'))+').scrollIntoView({block:"center"})');
    await idle();await click(image('1')+' .word-picture-surface');await show();
  };
  await pick();return {...life,pick};
}
export async function flowRotate(ctx){
  const {click,change,reopen,log,word}=await imageMenu(ctx,'flow-turn');
  const initial=graphics(word)[0];
  const rect=()=>ctx.evaluate(`(()=>{
    const r=document.querySelector(${q(image('1')+' .word-picture-surface')}).getBoundingClientRect();
    return [r.width,r.height];
  })()`);
  const before=await rect();
  await click(item('旋转'));
  const after=await change('right',()=>click(item('向右旋转 90°')));
  assert.equal(graphics(after)[0].rotation,90);
  const rotated=await rect();log('bounds',{before,rotated});
  near([rotated],[[before[1],before[0]]]);
  const xml=await reopen(after);assert.match(xml,/rot="5400000"/u);
  assert.equal(initial.width,graphics(after)[0].width);
  ctx.passed('flow-turn');
}
export async function flowWrap(ctx){
  const {click,change,reopen,word,pick,log}=await imageMenu(ctx,'flow-wrap');
  assert.equal(graphics(word)[0].placement,'inline');
  await click(item('文字环绕'));await ctx.shot('flow-wrap-inline');
  const floating=await change('square',()=>click(item('四周型')));
  const g=graphics(floating)[0];
  assert.equal(g.placement,'floating');assert.equal(g.anchor.wrap,'square');
  log('floating',{anchor:g.anchor});
  await pick();await click(item('文字环绕'));await ctx.shot('flow-wrap-floating');
  const inline=await change('inline',()=>click(item('嵌入型')));
  assert.equal(graphics(inline)[0].placement,'inline');
  const xml=await reopen(inline);
  assert.match(xml,/<wp:inline/u);assert.doesNotMatch(xml,/<wp:anchor\s/u);
  ctx.passed('flow-wrap');
}
export async function flowLayers(ctx){
  const {click,change,reopen,show,d,idle,log,word}=await shape(ctx,'flow-layers',gantry);
  await show();await click(item('选择窗格'));
  const select=async id=>{
    await click('[data-word-object="'+id+'"] .word-object-name');
    await d.observe(image(id)+'[data-selected]');await show();
  };
  const order=w=>graphics(w).filter(i=>['2','3','4'].includes(i.drawingId))
    .sort((a,b)=>a.anchor.relativeHeight-b.anchor.relativeHeight).map(i=>i.drawingId).join('');
  assert.equal(order(word),'234');
  let after;
  for(const [id,name,expected] of [['2','上移一层','324'],['2','置于顶层','342'],['2','下移一层','324'],['2','置于底层','234']]){
    await select(id);
    if(name==='下移一层')await d.observe(item('上移一层')+':disabled');
    if(name==='上移一层')await d.observe(item('下移一层')+':disabled');
    if(name.startsWith('置于')){
      const arrow=name==='置于顶层'?'上移选项':'下移选项';
      const step=await d.status();
      await click(item(arrow));
      await d.observe(item(arrow)+'[aria-expanded=true]');
      await d.observe(item(name)+':enabled');
      assert.equal((await d.status()).cursor,step.cursor);
    }
    await ctx.shot('layers-'+name);
    after=await change(expected+name,()=>click(item(name)));
    assert.equal(order(after),expected);
  }
  await select('4');await d.observe(item('上移一层')+':disabled');
  await d.press('Escape','Escape',27);await idle();
  await click('.office-properties button[aria-label="关闭窗格"]');
  const xml=await reopen(after);assert.match(xml,/relativeHeight=/u);
  ctx.passed('flow-layers');
}

export const flowRemoveLines=ctx=>format(ctx,'flow-remove-lines','删除换行符','removeLines',1,2,(w,word)=>{
  assert.equal(at(w,1),at(word,1).replace('\n',''));assert.equal(at(w,2),at(word,2));
  assert.equal(sample(w,1).runs[0].bold,true);assert.ok(!sample(w,1).runs.at(-1).bold);
},'删除');
export const flowTrim=ctx=>format(ctx,'flow-trim','删除段首空格','trim',1,2,(w,word)=>{
  for(const i of [1,2])assert.equal(at(w,i),at(word,i).trimStart());
},'删除');

export const inlineGroup=['docx-75-gantry-word-group.docx'];
export async function flowInline(ctx){
  const life=await shape(ctx,'flow-inline',inlineGroup);
  const {click,d,show,word,log}=life;
  assert.equal(graphics(word)[0].placement,'inline');
  await show();await click(item('选择窗格'));
  await click('[data-word-object="75"] .word-object-name');
  await d.observe('.document-body [data-word-graphic="75"][data-selected]');
  await show();
  for(const name of ['文字环绕','组合','取消组合','上移一层','下移一层'])await d.observe(item(name)+':disabled');
  await ctx.shot('flow-inline-group');
  await click(item('对齐'));await d.observe(item('左对齐')+':disabled');
  await ctx.shot('flow-inline-align');
  for(let i=0;i<2;i++)await d.press('Escape','Escape',27);
  await click('.office-properties button[aria-label="关闭窗格"]');
  await d.clickGlyph(line(word.blocks[0]),4);
  const p=await d.cursor();
  assert.ok(p);log('caret',{p});
  assert.deepEqual(geom(await d.word()),geom(word));assert.equal((await d.status()).cursor,0);
  ctx.passed('flow-inline');
}

export async function flowChoose(ctx){
  const life=await shape(ctx,'flow-choose',basin);
  const {d,idle,log,change,reopen}=life;
  await choose3(ctx,life);
  const p=await ctx.mousePoint(pick('971'));
  for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...p,modifiers:8,button:'left',buttons:+(type==='mousePressed'),clickCount:1});
  await idle();
  assert.deepEqual(await ctx.evaluate('Array.from(document.querySelectorAll("[data-word-group-selected]"),n=>n.dataset.wordGroupMember).sort()'),['970','972']);
  const [frame,one,two]=await ctx.evaluate('[".word-group-selection-outline",'+q(pick('970'))+','+q(pick('972'))+'].map(s=>{const r=document.querySelector(s).getBoundingClientRect();return [r.left,r.top,r.right,r.bottom]})');
  near([frame],[[Math.min(one[0],two[0])-4,Math.min(one[1],two[1])-4,Math.max(one[2],two[2])+4,Math.max(one[3],two[3])+4]]);
  const start=await bounds(ctx);
  await ctx.shot('flow-choose-two');
  const moved=await change('drag',async()=>{
    const a=await ctx.mousePoint('[data-word-group-transform=move]');
    const b={x:a.x+16,y:a.y+26};
    for(const type of ['mousePressed','mouseMoved','mouseReleased']){
      await ctx.call('Input.dispatchMouseEvent',{type,...(type==='mousePressed'?a:b),button:'left',buttons:+(type!=='mouseReleased'),clickCount:1});
      if(type==='mouseMoved')await d.observe('.word-group-transform-preview');
    }
  });
  const end=await bounds(ctx);
  log('coordinates',{start,end,frame,one,two});
  near(end,start.map(([x,y,w,h],i)=>i===1?[x,y,w,h]:[x+16,y+26,w,h]));
  await reopen(moved);
  near(end,await bounds(ctx));ctx.passed('flow-choose');
}


export async function flowStack(ctx){
  const {click,change,reopen,show,d,idle,log,word}=await shape(ctx,'flow-stack',gantry);
  const row=id=>'.word-object-pane [data-word-object="'+id+'"]';
  const order=w=>graphics(w).filter(i=>['2','3','4'].includes(i.drawingId))
    .sort((a,b)=>a.anchor.relativeHeight-b.anchor.relativeHeight).map(i=>i.drawingId).join('');
  const pane=()=>ctx.evaluate('Array.from(document.querySelectorAll(".word-object-pane [data-word-object]"),n=>n.dataset.wordObject).filter(i=>["2","3","4"].includes(i)).join("")');
  const visible=async flag=>{
    await d.observe(row('3')+'[data-word-object-visible="'+flag+'"]');
    assert.equal(await ctx.evaluate('document.querySelector('+q(image('3'))+')?.hidden===false'),flag);
  };
  await show();await click(item('选择窗格'));
  await click(row('2')+' .word-object-name');await d.observe(image('2')+'[data-selected]');
  assert.equal(order(word),'234');assert.equal(await pane(),'432');
  const point=await ctx.evaluate('(()=>{const b=document.querySelector('+q(image('3'))+').getBoundingClientRect();return [b.left+b.width/2,b.top+b.height/2]})()');
  const hits=()=>ctx.evaluate('document.elementsFromPoint('+point.join(',')+').filter(n=>n.dataset.wordPicture).map(n=>n.dataset.wordPicture)');
  const before=await hits();assert.ok(before.includes('3'));
  await change('hide',()=>click(row('3')+' [aria-label="隐藏对象"]'),s=>visible(s==='undo'));
  const hidden=await hits();assert.ok(!hidden.includes('3'));
  for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,x:point[0],y:point[1],button:'left',buttons:+(type==='mousePressed'),clickCount:1});
  await idle();await d.observe(image(hidden[0])+'[data-selected]');
  await click(row('2')+' .word-object-name');await d.observe(image('2')+'[data-selected]');
  await idle();await ctx.shot('flow-stack-hit');
  log('hit-test',{point,before,hidden});
  const reordered=await change('reorder',async()=>{
    const a=await ctx.mousePoint(row('2')+' [aria-label="调整叠放顺序"]');
    const b=await ctx.evaluate('(()=>{const r=document.querySelector('+q(row('4'))+').getBoundingClientRect();return {x:r.x+r.width/2,y:r.y+3}})()');
    for(const type of ['mousePressed','mouseMoved','mouseReleased']){
      await ctx.call('Input.dispatchMouseEvent',{type,...(type==='mousePressed'?a:b),button:'left',buttons:+(type!=='mouseReleased'),clickCount:1});
      if(type==='mouseMoved'){await d.observe(row('4')+'[data-word-object-drop=above]');await ctx.shot('flow-stack-drop')}
    }
  },async s=>{
    await visible(false);assert.equal(await pane(),s==='undo'?'432':'243');
  });
  assert.equal(order(reordered),'342');
  const shown=await change('show',()=>click(row('3')+' [aria-label="显示对象"]'),s=>visible(s==='redo'));
  const layers=async()=>{
    assert.equal(await pane(),'243');await visible(true);
    const z=await ctx.evaluate(q(['3','4','2'].map(image))+'.map(s=>Number(document.querySelector(s).style.zIndex))');
    log('order',{z,pane:await pane(),hits:await hits()});
    assert.ok(z[0]<z[1]&&z[1]<z[2]);
  };
  await layers();assert.equal(order(shown),'342');
  await click('.office-properties button[aria-label="关闭窗格"]');
  const xml=await reopen(shown);assert.doesNotMatch(xml,/<wp:docPr id="3"[^>]*hidden="1"/u);
  await click('button.document-mode[aria-label="编辑"]');
  await show();await click(item('选择窗格'));await click(row('2')+' .word-object-name');
  await idle();await layers();
  await ctx.shot('flow-stack-verified');ctx.passed('flow-stack');
}
