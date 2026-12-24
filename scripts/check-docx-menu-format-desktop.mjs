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
import {strFromU8} from 'fflate';

const dialog='dialog.word-settings[open]',control=name=>dialog+' [name="'+name+'"]';
const line=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
const chars=p=>p.runs.flatMap(r=>r.text.split('').map(t=>[t,r.fontSize,r.asciiFont,r.eastAsiaFont,r.bold,r.italic,r.color]));
const snapshot=w=>w.blocks.filter(p=>p.type==='paragraph').map(p=>[p.id,p.styleId,p.paragraphFormat,chars(p)]);
export async function checkFormat(c,t,select,press,id,send,menu,rows){
  const {d}=t,[title]=t.word.blocks;
  const value=name=>t.property(control(name),'value');
  const prefill=async keys=>{const fields=Object.fromEntries(await Promise.all(keys.map(async k=>[k,await value(k)])));t.log('prefill',{fields});return fields};
  const click=async node=>{await t.show(node);await t.click(node)};
  const cancel=async()=>{await t.click(dialog+' button[aria-label="取消"]');await t.idle();assert.equal((await d.status()).cursor,0);assert.deepEqual(snapshot(await d.word()),snapshot(t.word))};
  const font=async p=>{await select(p,2,5);await press('字体…');await d.observe(control('fontSize'));await t.idle()};
  const paragraph=async p=>{await select(p,1,2);await press('段落…');await d.observe(control('alignment'));await t.idle()};
  if(id==='HeadingList')return headingList(c,t,select,press);
  if(id==='Lists')return lists(c,t,select,press);
  if(id==='Direction')return direction(c,t,select,press);
  if(id==='PaperInk')return paperInk(c,t,select,menu,rows);
  if(id==='Case')return changeCase(c,t,select,press);
  if(id==='Columns')return columns(c,t,select,press);
  if(id==='Borders')return borders(c,t,select,press);
  if(id==='Asian')return asian(c,t,select,menu,rows);
  if(id==='Stops')return stops(c,t,select,press);
  if(id==='Initial')return initial(c,t,select,press);
  if(id==='Style')return style(c,t,select,press,send);
  if(id==='Font'){
    await font(title);const row=await prefill(['eastAsiaFont','asciiFont','fontSize','face','underlineStyle','color']);
    assert.deepEqual(row,{eastAsiaFont:'Arial Unicode MS',asciiFont:'Calibri',fontSize:'26',face:'normal',underlineStyle:'none',color:'#000000'});
    await d.fill('fontSize','20');await t.shot('cancelled');await cancel();
    await font(title);assert.equal(await value('fontSize'),'26');
    await click(control('color')+' + button:enabled');
    await click(dialog+' .word-font-field-popup:popover-open [data-value="#C00000"]');await t.shot('preview');
    const changed=await t.step('color',d.submit,snapshot);
    const expected=chars(title);for(const i of [2,3,4])expected[i][6]='#C00000';
    assert.deepEqual(chars(changed.blocks[0]),expected);
    assert.deepEqual(snapshot(changed).slice(1),snapshot(t.word).slice(1));
    await t.shot('painted');await t.cold('font',snapshot);
    return c.passed('UI-N083');
  }
  if(id==='Paragraph'){
    await paragraph(title);
    const row=await prefill(['alignment','leftIndent','rightIndent','spaceBefore','spaceAfter','spaceAfterUnit']);
    assert.deepEqual(row,{alignment:'left',leftIndent:'0',rightIndent:'0',spaceBefore:'0',spaceAfter:'15',spaceAfterUnit:'pt'});
    await d.fill('spaceAfter','23');await t.shot('preview');await cancel();await paragraph(title);
    await d.fill('spaceAfter','23');
    const changed=await t.step('spacing',d.submit,snapshot);
    assert.deepEqual(changed.blocks[0].paragraphFormat,{...title.paragraphFormat,spaceAfter:23,spaceAfterAuto:false});
    assert.deepEqual(chars(changed.blocks[0]),chars(title));
    assert.deepEqual(snapshot(changed).slice(1),snapshot(t.word).slice(1));
    await t.shot('applied');await t.cold('paragraph',snapshot);
    return c.passed('UI-N084');
  }
  const [a,b,east,theme]=t.word.blocks.slice(1,5);
  const glyphs=async p=>{
    const selector=line(p)+' [data-word-font-role]';
    const rows=await c.evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(selector)}),g=>{
      const s=getComputedStyle(g);
      return [g.textContent,g.dataset.wordFontRole,g.dataset.wordDeclaredFont,Math.round(parseFloat(s.fontSize)*.75),Number(s.fontWeight)];
    })`);
    return rows.filter(g=>p.text.includes(g[0])).flatMap(([text,...rest])=>[...text].map(t=>[t,...rest]));
  };
  const verify=async stage=>{
    const models=await Promise.all([a,b,east,theme].map(glyphs));t.log(stage,{models});
    for(const [n,rows] of models.entries()){
      assert.equal(rows.map(r=>r[0]).join(''),'Aé林ع…');
      const roles=['ascii','highAnsi','eastAsia','complex',['highAnsi','complex','eastAsia','highAnsi'][n]];
      assert.deepEqual(rows.map(r=>r[1]),roles);
      assert.deepEqual(rows.map(r=>r[2]),roles.map(role=>({
        ascii:n===3?'Cambria':'Arial',highAnsi:n===3?'Calibri':'Georgia',eastAsia:'PingFang SC',complex:'Times New Roman'})[role]));
      assert.deepEqual(rows.map(r=>r.slice(-2)),roles.map(role=>role==='complex'?[17,400]:[12,700]));
    }
  };
  await verify('before');
  await paragraph(b);await d.fill('spaceAfter','13');await t.shot('settings');
  const edited=await t.step('after',d.submit,snapshot);
  assert.equal(edited.blocks[2].paragraphFormat.spaceAfter,13);
  assert.deepEqual(edited.blocks[2].paragraphFormat.tabStops,[{position:108,alignment:'left',leader:'hyphen'}]);
  assert.equal(edited.blocks[2].paragraphFormat.bidi,false);assert.equal(edited.blocks[1].paragraphFormat.bidi,true);
  await verify('after');
  const {zip}=await t.cold('scripts',snapshot);
  assert.match(strFromU8(zip['word/document.xml']),/w:hint="cs"/u);
  await verify('cold');c.passed('WM-02','WM-03','AS-14');
}
const popup='.form-popover form ',submit=popup+'button[type=submit]:enabled';
async function stops(c,t,select,press){
  const {d}=t,p=t.word.blocks[1];
  const q=line(p),marker='.word-ruler-x .word-ruler-tab-stop[aria-label*="144 pt"]';
  const model=w=>[w.blocks[1].text,w.blocks[1].paragraphFormat.tabStops];
  await select(p,2);
  if(await c.evaluate('document.querySelector(".office-ruler").hidden'))await t.press('标尺','view');
  const open=async()=>{await press('制表位…');await d.observe(submit)};
  await open();await t.fill({'制表位位置（pt）':'144','制表位对齐':'left','前导符':'dot'});
  await t.shot('add');
  const changed=await t.step('stop',()=>t.click(submit),model);
  assert.deepEqual(model(changed),[p.text,[{position:144,alignment:'left',leader:'dot'}]]);
  await select(p,2);await d.observe(marker);await t.shot('marker');
  const typed=await t.step('tab',()=>d.press('Tab','Tab',9),model);
  const text=p.text.slice(0,2)+'\t'+p.text.slice(2);
  assert.equal(typed.blocks[1].text,text);
  await d.observe(q+' [data-word-tab-leader="dot"]');
  const result=await c.evaluate(`(()=>{const p=document.querySelector(${JSON.stringify(q)}),
    a=p.querySelector('[data-word-tab-leader="dot"]').getBoundingClientRect(),b=p.getBoundingClientRect();
    const zoom=b.width/p.offsetWidth;
    return {width:a.width,right:(a.right-b.left)/zoom,expected:144*96/72}
  })()`);
  t.log('actual',{result});assert.ok(result.width>0&&Math.abs(result.right-result.expected)<2,JSON.stringify(result));
  await t.shot('landed');await select(typed.blocks[1],1);
  await open();await t.fill({'制表位操作':'remove'});await t.shot('remove');
  const cleared=await t.step('clear',()=>t.click(submit),model);assert.deepEqual(cleared.blocks[1].paragraphFormat.tabStops??[],[]);
  await select(cleared.blocks[1],1);
  assert.ok(!await c.evaluate('document.querySelector('+JSON.stringify(marker)+')!==null'));
  assert.ok(!await c.evaluate('document.querySelector('+JSON.stringify(q+' [data-word-tab-leader=dot]')+')!==null'));
  assert.equal(cleared.blocks[1].text,text);
  await t.shot('cleared');await t.cold('tabs',model);c.passed('UI-N088');
}
async function initial(c,t,select,press){
  const {d}=t,p=t.word.blocks[1],q=line(p),cap=q+' .word-drop-cap[data-word-drop-cap-variant=drop]';
  const open=async()=>{await select(p,0,1);await press('首字下沉…');await d.observe(submit);
    await t.fill({'首字放置':'drop','下沉行数':'2','距正文（pt）':'7'})};
  await open();await t.shot('draft');await d.press('Escape','Escape',27);await t.idle();
  assert.equal((await d.status()).cursor,0);assert.deepEqual(snapshot(await d.word()),snapshot(t.word));
  await open();const applied=await t.step('drop',()=>t.click(submit),snapshot);
  assert.equal(applied.blocks[1].text,p.text[0]);assert.equal(applied.blocks[2].text,p.text.slice(1));
  const verify=async stage=>{
    await d.observe(cap);const data=await c.evaluate(`(()=>{
      const el=document.querySelector(${JSON.stringify(cap)}),box=el.getBoundingClientRect(),style=getComputedStyle(el);
      const next=el.parentNode,walk=document.createTreeWalker(next,NodeFilter.SHOW_TEXT);let word;
      while(walk.nextNode())if(!el.contains(walk.currentNode)&&walk.currentNode.length){word=walk.currentNode;break}
      const r=new Range();r.setStart(word,0);r.setEnd(word,1);const following=r.getBoundingClientRect();
      return {text:el.textContent,lines:style.getPropertyValue('--word-drop-lines'),spacing:style.getPropertyValue('--word-drop-spacing'),
        float:style.float,height:box.height,letter:following.height,margin:following.x-box.right,overlap:following.y<box.bottom}
    })()`);
    t.log(stage,{data});
    assert.deepEqual([data.text,data.lines,data.spacing,data.float],[p.text[0],'2','7pt','inline-start']);
    assert.ok(data.overlap&&data.height>data.letter*1.5&&data.margin>5,JSON.stringify(data));
    await t.shot(stage);
  };
  await verify('wrap');
  const {zip}=await t.cold('initial',snapshot);await verify('again');
  assert.match(strFromU8(zip['word/document.xml']),/<w:framePr[^>]*w:dropCap="drop"[^>]*w:lines="2"[^>]*w:hSpace="140"/u);
  c.passed('UI-N089');
}

async function style(c,t,select,press,send){
  const {d}=t,b=t.word.blocks,heading=b[3],body=b[4];
  assert.equal(heading.styleId,'Heading1');
  assert.equal(body.styleId??'Normal','Normal');
  await c.call('Emulation.clearDeviceMetricsOverride');
  await t.idle();
  t.log('native',{window:await c.evaluate('[screenX,screenY,innerWidth,innerHeight,outerWidth,outerHeight]')});
  const pane='.word-style-pane:not([hidden]) .word-style-options';
  const choice=name=>pane+' [data-word-pane-style="'+name+'"]';
  const selected=name=>d.observe(choice(name)+'[aria-pressed=true]');
  await select(heading,1);await press('样式和格式…');await selected(heading.styleId);
  await t.shot('heading');
  const q=line(body);await t.show(q);await select(body,1);await selected('Normal');
  const target=choice('Heading2'),preview=q+' .word-font-hover-preview';
  await t.show(target);await t.shot('normal');
  const point=await c.evaluate(`(()=>{const r=document.querySelector(${JSON.stringify(target)}).getBoundingClientRect();return {x:r.x+r.width/2,y:r.y+r.height/2}})()`);
  const screen=await c.evaluate('({x:screenX,y:screenY+outerHeight-innerHeight})');
  await send('hover/'+Math.round(screen.x+point.x)+'/'+Math.round(screen.y+point.y));
  await d.observe(preview);await t.idle();
  const visible=await c.evaluate(`Array.from(document.querySelectorAll('.word-font-hover-preview'),n=>[n.closest('[data-paragraph]').dataset.paragraph,n.textContent,n.style.fontSize])`);
  t.log('preview',{visible,point,screen});
  assert.deepEqual([...new Set(visible.map(r=>r[0]))],[body.id]);
  assert.equal(visible.map(r=>r[1]).join(''),body.text);
  assert.equal((await d.status()).cursor,0);
  await t.shot('preview');
  await d.press('Escape','Escape',27);await t.idle();await selected('Normal');
  assert.equal(await c.evaluate("document.querySelectorAll('.word-font-hover-preview').length"),0);
  assert.deepEqual(snapshot(await d.word()),snapshot(t.word));await t.shot('cancel');
  const changed=await t.step('apply',()=>t.click(target),snapshot);
  assert.equal(changed.blocks[4].styleId,'Heading2');
  assert.equal(changed.blocks[4].text,body.text);
  const others=w=>snapshot(w).filter(row=>row[0]!==body.id);
  assert.deepEqual(others(changed),others(t.word));
  await selected('Heading2');await t.shot('applied');await t.cold('style',snapshot);c.passed('UI-N094');
}

const set=async(c,t,key,value)=>{
  const query=control(key);await t.show(query);
  await c.valueOf(query,value);await t.idle();
};
async function changeCase(c,t,select,press){
  const {d}=t,p=t.word.blocks[4];
  await select(p,1);
  const text='z观察aBc–72堂Q';
  const typed=await t.step('typed',()=>c.call('Input.insertText',{text}),snapshot);
  const original=p.text.slice(0,1)+text+p.text.slice(1);
  assert.equal(typed.blocks[4].text,original);
  let w=typed;
  for(const action of ['upper','lower']){
    const mixed=action==='upper'?'观察ABC–72堂':'观察abc–72堂';
    await select(w.blocks[4],2,text.length);
    await press('更改大小写…');await d.observe(control('action'));
    assert.equal(await t.property(control('scope'),'value'),'selection');
    await set(c,t,'action',action);
    assert.equal(await t.property(dialog+' .word-settings-preview','textContent'),mixed);
    await t.shot('preview-'+action);
    w=await t.step(action,d.submit,snapshot);
    assert.equal(w.blocks[4].text,original.slice(0,2)+mixed+original.slice(text.length));
    assert.deepEqual(snapshot(w).filter(a=>a[0]!==p.id),snapshot(t.word).filter(a=>a[0]!==p.id));
    assert.deepEqual(chars(w.blocks[4]).map(r=>r.slice(1)),chars(typed.blocks[4]).map(r=>r.slice(1)));
    await t.shot('paper-'+action);
  }
  await t.cold('letters',snapshot);c.passed('UI-N091');
}

async function columns(c,t,select,press){
  const {d}=t,b=t.word.blocks;
  await t.show(line(b[4]));await d.clickGlyph(line(b[4]),2);
  const range=await d.select(line(b[4]),line(b[5]),0,b[5].text.length);await t.idle();
  assert.ok(range.includes(b[4].text)&&range.includes(b[5].text));
  await press('分栏…');await d.observe(control('preset'));
  assert.equal(await t.property(control('scope'),'value'),'selection');
  await set(c,t,'preset','2');await set(c,t,'spacing','24');
  await t.shot('preview');
  const model=w=>[w.blocks.map(p=>p.text),w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout.columns])];
  const w=await t.step('section',d.submit,model);
  assert.deepEqual(w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout.columns.count]),[[0,4,1],[4,6,2],[6,b.length,1]]);
  assert.deepEqual(w.blocks.map(p=>p.text),b.map(p=>p.text));
  const layout=w.sections[1].pageLayout,expected=(layout.width-layout.margins.left-layout.margins.right-(layout.gutter??0)-24)/2;
  assert.equal(layout.columns.spacing,24);
  const verify=async tag=>{
    await t.show(line(b[4]));await d.observe(line(b[6]));
    const facts=await c.evaluate(`(()=>{
      const p=${JSON.stringify(b.slice(3,7).map(p=>line(p)))}.map(q=>document.querySelector(q));
      const group=p[1].closest('.word-section-flow');
      return {member:p.map(n=>n.closest('.word-section-flow')===group),before:!!(p[0].compareDocumentPosition(group)&Node.DOCUMENT_POSITION_FOLLOWING),
        after:!!(group.compareDocumentPosition(p[3])&Node.DOCUMENT_POSITION_FOLLOWING),
        widths:Array.from(group.querySelectorAll(':scope>.word-column'),n=>[parseFloat(n.style.inlineSize)*.75,parseFloat(n.style.marginInlineEnd)*.75])};
    })()`);
    t.log(tag,{expected,facts});assert.deepEqual(facts.member,[false,true,true,false]);
    assert.ok(facts.before&&facts.after);assert.equal(facts.widths.length,2);
    for(const [i,[width,gap]] of facts.widths.entries()){
      assert.ok(Math.abs(width-expected)<.1);assert.ok(Math.abs(gap-(i===0?24:0))<.1);
    }
    await t.shot(tag);
  };
  await verify('paper');await t.cold('columns',model);await verify('again');c.passed('UI-N087');
}

async function asian(c,t,select,menu,rows){
  const {d}=t,p=t.word.blocks[0],q=line(p);
  const names=['拼音指南…','带圈字符…','合并字符…','双行合一…'];
  const open=async i=>{
    await select(p,2,5);await menu('中文版式',names[i]);
    assert.deepEqual(rows('中文版式').filter(row=>row.visible).map(row=>[row.route.at(-1),row.enabled]),names.map(n=>[n,true]));
    if(i===0)await d.observe(popup+'button[type=submit]:disabled');
    else if(i===3)await d.observe(submit);
    else{
      await d.observe(control('action'));assert.equal(await t.property(control('action'),'value'),i===1?'enclose':'combine');
    }
    await t.idle();await t.shot('route-'+i);
  };
  for(let i=0;i<names.length;i++){
    await open(i);
    if(i===1){
      assert.equal(await t.property(dialog+' button[type=submit]','disabled'),true);
      const error=await t.property(dialog+' .word-settings-preview','textContent');
      t.log('enclosure',{error});assert.match(error,/一至两个/);
      await t.shot('guard');
    }
    await d.press('Escape','Escape',27);await t.idle();
    assert.equal((await d.status()).cursor,0);assert.deepEqual(snapshot(await d.word()),snapshot(t.word));
    assert.equal(await c.evaluate('document.querySelectorAll("dialog.word-settings[open],.form-popover form").length'),0);
  }
  await select(p,2,4);await menu('中文版式',names[1]);await d.observe(control('action'));
  const facts=w=>[snapshot(w),w.fields];
  const after=await t.step('shorten',d.submit,facts);
  assert.equal(after.blocks[0].text,p.text);
  await d.observe(q+' [data-word-enclosure]');await t.shot('enclosed');
  const {zip}=await t.cold('enclosure',facts);
  assert.ok(strFromU8(zip['word/document.xml']).includes('EQ \\o\\ac(○,观测)'));
  c.passed('UI-N092');
}

async function borders(c,t,select,press){
  const {d}=t,[title,body]=t.word.blocks;
  const model=w=>[snapshot(w),w.blocks.slice(0,2).map(p=>p.runs.flatMap(r=>r.text.split('').map(ch=>[ch,r.border,r.shading])))];
  const lineBefore=title.paragraphFormat.borders.bottom;
  assert.equal(lineBefore.color,'#4F81BD');
  const draw=async (target,p,stroke,fill)=>{
    await select(p,2,5);await press('边框和底纹…');await d.observe(control('surface'));
    await set(c,t,'surface',target);await set(c,t,target+'mode','box');
    await set(c,t,target+'color',stroke);
    const check=async (hidden,suffix)=>{
      const preview=await c.evaluate(`(()=>{const el=document.querySelector('.word-settings-preview.word-border-preview'),b=el.querySelector('.word-border-sample');return {surface:el.dataset.prefix,sides:Array.from(el.querySelectorAll('button[data-side]'),b=>b.hidden),stroke:b.style.borderTop,fill:b.style.backgroundColor}})()`);
      t.log(target+suffix,{preview});
      assert.equal(preview.surface,target);assert.ok(preview.sides.length&&preview.sides.every(v=>v===hidden));
      const rgb=hex=>'rgb('+hex.slice(1).match(/../gu).map(s=>parseInt(s,16)).join(', ')+')';
      if(!suffix)assert.ok(preview.stroke.includes(rgb(stroke)),preview.stroke);else assert.equal(preview.fill,rgb(fill));
      await t.shot(target+'-border'+suffix);
    };
    await check(target==='text','');await t.click(dialog+' .word-settings-tabs [role=tab]:nth-child(2)');
    await set(c,t,target+'fill',fill);await check(true,'-shading');
    return t.step('apply-'+target,d.submit,model);
  };
  const text=await draw('text',title,'#A30512','#FDECCC');
  const runModel=model(text)[1][0];
  for(const [i,[,border,shade]] of runModel.entries()){
    const inRange=i>=2&&i<5;
    assert.equal(border?.color,inRange?'#A30512':undefined);
    assert.equal(shade?.fill,inRange?'#FDECCC':undefined);
  }
  assert.deepEqual(text.blocks[0].paragraphFormat,title.paragraphFormat);
  assert.deepEqual(text.blocks[1].paragraphFormat,body.paragraphFormat);
  await t.shot('text-result');
  const section=await draw('paragraph',body,'#123399','#DDEEFF');
  assert.deepEqual(section.blocks[0].paragraphFormat.borders.bottom,lineBefore);
  assert.deepEqual(model(section)[1],model(text)[1]);
  assert.deepEqual(section.blocks[0],text.blocks[0]);
  for(const key of ['top','bottom','left','right'])assert.equal(section.blocks[1].paragraphFormat.borders[key]?.color,'#123399');
  assert.equal(section.blocks[1].paragraphFormat.shading.fill,'#DDEEFF');
  await t.shot('both-results');await t.cold('borders',model);c.passed('UI-N086');
}

async function headingList(c,t,select,press){
  const title=t.word.blocks[0],target=line(title);
  const rows=w=>w.blocks.filter(p=>p.type==='paragraph').map(p=>[
    p.id,p.styleId,p.text,p.numberingId,p.numberingLevel,p.listMarker?.text,
    p.paragraphFormat?.leftIndent,p.paragraphFormat?.hangingIndent]);
  const before=rows(t.word);
  assert.equal(title.styleId,'Title');
  assert.equal(before.filter(([,style])=>style==='ListBullet').length>=3,true);
  const open=async()=>{
    await select(title,2);
    await press('项目符号和编号…');await t.d.observe(control('list'));
    await set(c,t,'list','bullet');await t.shot('bullet');
    await set(c,t,'list','multi');await set(c,t,'start','4');await t.shot('multilevel');
  };
  await open();await t.click(dialog+' button[aria-label="取消"]');await t.idle();
  assert.deepEqual(rows(await t.d.word()),before);assert.equal((await t.d.status()).cursor,0);
  await open();
  const changed=await t.step('title-number',t.d.submit,rows);
  const verify=async(w,stage)=>{
    assert.deepEqual(rows(w).slice(1),before.slice(1));
    const first=w.blocks[0];
    assert.equal(first.styleId,'Title');assert.equal(first.text,title.text);
    assert.deepEqual([first.numberingLevel,first.paragraphFormat.leftIndent,first.paragraphFormat.hangingIndent],[0,24,18]);
    const marker=first.listMarker.text;
    assert.equal(marker,'4');
    const check=()=>c.evaluate('(()=>{const p=document.querySelector('+JSON.stringify(target)+');return '+
      '[p?.querySelector(".word-list-marker")?.dataset.listMarker,p?.style.marginLeft]})()');
    await c.until(async()=>(await check())[0]===marker,'title number '+stage);
    const view=await check();assert.deepEqual(view,[marker,'24pt']);
    const ast=await t.test.read({scope:'paragraph',id:title.id,explainFormat:true});
    assert.equal(ast.listMarker.text,marker);assert.equal(ast.format.numbering.effective.start,4);
    t.log(stage,{view,source:ast.format.numbering});await t.shot(stage);
  };
  await verify(changed,'title-visible');
  const {w}=await t.cold('heading-list',rows);await verify(w,'title-reopened');
  c.passed('UI-F088');
}

async function lists(c,t,select,press){
  const {d}=t,b=t.word.blocks;
  const model=w=>[snapshot(w),w.blocks.slice(4,6).map(p=>[p.listType,p.numberingLevel,p.numberingId,p.listMarker?.text])];
  const open=async(kind,pair=true)=>{
    if(pair){
      await t.show(line(b[4]));await d.clickGlyph(line(b[4]),1);
      await d.select(line(b[4]),line(b[5]),1,2);await t.idle();
    }else await select(b[5],2);
    await press('项目符号和编号…');await d.observe(control('list'));
    await set(c,t,'list',kind);
    if(kind==='restart')await set(c,t,'start','7');
    await t.shot('preview-'+kind);
  };
  const verify=async(label,markers,indents=[24,24])=>{
    const read=()=>c.evaluate(`${JSON.stringify([line(b[4]),line(b[5])])}.map(q=>{
      const p=document.querySelector(q);return [p.querySelector('.word-list-marker')?.dataset.listMarker,parseFloat(p.style.marginLeft)];
    })`);
    const first=await read();t.log('paint-'+label,{first});
    const actual=await c.until(async()=>{const value=await read();return value.every(([mark],i)=>mark===markers[i])&&value},'list markers '+label);
    t.log('settled-'+label,{actual});
    assert.deepEqual(actual,markers.map((marker,i)=>[marker,indents[i]]));await t.shot(label);
  };
  await open('multi');await d.press('Escape','Escape',27);await t.idle();
  assert.equal((await d.status()).cursor,0);assert.deepEqual(model(await d.word()),model(t.word));
  for(const [mode,markers] of [['bullet',['•','•']],['decimal',['1.','2.']],['restart',['1.','7.']],['continue',['1.','2.']]]){
    await open(mode,['bullet','decimal'].includes(mode));
    const w=await t.step(mode,d.submit,model);
    assert.deepEqual(w.blocks.map(p=>p.text),b.map(p=>p.text));
    assert.deepEqual(w.blocks.slice(4,6).map(p=>p.numberingLevel),[0,0]);
    assert.equal(w.blocks[4].numberingId===w.blocks[5].numberingId,mode!=='restart');
    await verify(mode,markers);
  }
  await select(b[5],2);
  const w=await t.step('level',()=>t.press('降低列表级别','home'),model);
  assert.deepEqual(w.blocks.slice(4,6).map(p=>p.numberingLevel),[0,1]);
  await verify('nested',['1.','1.'],[24,48]);await t.cold('lists',model);await verify('again',['1.','1.'],[24,48]);
  c.passed('UI-N085');
}

async function direction(c,t,select,press){
  const {d}=t;
  const boxes=w=>w.blocks.filter(b=>b.box);
  const model=w=>[w.sections.map(s=>s.pageLayout.textDirection??'lrTb'),w.blocks.map(b=>b.text),boxes(w).map(b=>[b.drawingId,b.box.direction,b.box.paragraphs.map(p=>p.text)])];
  const choose=async (value,scope,count)=>{
    await press('文字方向…');await d.observe(control('direction'));await set(c,t,'direction',value);
    const info=await c.evaluate(`(()=>{const form=document.querySelector('dialog.word-settings[open]'),sample=form.querySelector('.word-direction-example');
      return {scope:form.querySelector('.word-direction-scope').textContent,choices:Array.from(form.querySelector('[name=direction]').options,o=>o.value),
      value:sample.dataset.direction,text:sample.textContent,mode:getComputedStyle(sample).writingMode};})()`);
    t.log('preview-'+value,{info});
    assert.equal(info.scope,scope);assert.equal(info.choices.length,count);assert.equal(info.value,value);
    assert.equal(info.text,'甲 A1乙 B2');assert.equal(info.mode,'vertical-rl');await t.shot('preview-'+value);
  };
  await select(t.word.blocks[1],2);
  await t.press('自定义文本框','insert');await d.observe(submit);await t.fill({'名称':'纸面方向','文本':'方向 D8'});
  const added=await t.step('add',()=>t.click(submit),model);
  assert.equal(boxes(added).length,boxes(t.word).length+1);
  const box=boxes(added).find(b=>b.box.paragraphs.some(p=>p.text==='方向 D8'));
  await select(added.blocks[0],1);await choose('tbRlV','当前节',6);
  const section=await t.step('page',d.submit,model);
  assert.equal(section.sections[0].pageLayout.textDirection,'tbRlV');
  assert.deepEqual(model(section).slice(1),model(added).slice(1));await t.shot('page');
  await d.history('撤销');await t.wait(1);assert.deepEqual(model(await d.word()),model(added));
  const frame='.document-body [data-word-text-box="'+box.drawingId+'"]';
  await t.show(frame);
  const point=await c.evaluate(`(()=>{const n=document.querySelector(${JSON.stringify(frame)}),b=n.getBoundingClientRect();
    return [1,2,4].map(y=>({x:b.left+b.width/3,y:b.top+y})).find(p=>document.elementFromPoint(p.x,p.y)?.closest('.word-text-box')===n)})()`);
  assert.ok(point);
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  await d.observe(frame+'[data-selected]');await t.idle();await choose('eaVert','当前文本框',2);
  const vertical=await t.step('box',d.submit,model);
  const expected=model(added);expected[2].find(b=>b[0]===box.drawingId)[1]='eaVert';
  assert.deepEqual(model(vertical),expected);await t.shot('box');
  await t.cold('direction',model);
  const story='.document-body .word-text-box-story[data-word-text-direction=eaVert]';
  await d.observe(story);assert.equal(await t.property(story,'textContent'),'方向 D8');
  assert.equal(await c.evaluate('getComputedStyle(document.querySelector('+JSON.stringify(story)+')).writingMode'),'vertical-rl');
  await t.shot('again');c.passed('UI-N090');
}

async function paperInk(c,t,select,menu,rows){
  const {d}=t;
  await c.call('Emulation.clearDeviceMetricsOverride');await t.idle();
  const theme=()=>c.evaluate('document.documentElement.dataset.theme'),initial=await theme();
  assert.ok(initial);
  const labels=['其他填充颜色…','取色器','渐变…','纹理…','图案…','图片…'];
  const open=async i=>{
    await menu('背景',labels[i]);
    assert.deepEqual(rows('背景').map(row=>[row.route.at(-1),row.enabled]),labels.map(n=>[n,true]));
  };
  const model=w=>[w.pageBackground,w.pageBackgroundGradient,w.pageBackgroundImage?.tile,w.pageBackgroundImage?.resourceId,snapshot(w)];
  const paper='.document-body .office-page[data-document-page]';
  await select(t.word.blocks[0],2);
  const fill=async phase=>{
    await open(0);await set(c,t,'color','#C8D9FA');await t.shot('solid-'+phase);
  };
  await fill('cancel');await d.press('Escape','Escape',27);await t.idle();
  assert.deepEqual(model(await d.word()),model(t.word));
  await fill('confirm');const solid=await t.step('fill',d.submit,model);assert.equal(solid.pageBackground,'C8D9FA');
  const readColors=()=>c.evaluate(`Array.from(document.querySelectorAll('${paper}'),n=>getComputedStyle(n).backgroundColor)`);
  const colors=await c.until(async()=>{const rows=await readColors();return rows.length&&rows.every(x=>x==='rgb(200, 217, 250)')&&rows},'solid paint on all pages');
  t.log('solid-page',{colors,initial});assert.deepEqual([...new Set(colors)],['rgb(200, 217, 250)']);
  const drop=async()=>{
    await open(1);await d.observe('.document-body[data-word-clipping=color]');
    const point=await c.evaluate(`(()=>{const page=document.querySelector('${paper}'),b=page.getBoundingClientRect(),r=page.closest('.document-body').getBoundingClientRect();
      return {x:Math.round(b.x+21),y:Math.round(Math.max(b.y,r.y)+54),cursor:getComputedStyle(page).cursor}})()`);
    assert.equal(point.cursor,'crosshair');
    const move={x:point.x,y:point.y};
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...move});
    const picked=await c.until(async()=>{const color=await c.evaluate("document.querySelector('.word-color-sample')?.textContent");return /^#[0-9A-F]{6}$/u.test(color)&&color},'sample visible paper');
    t.log('sampled',{point,picked});await t.shot('drop-'+picked.slice(1));
    return {picked,move};
  };
  assert.equal((await drop()).picked,'#C8D9FA');
  await d.press('Escape','Escape',27);await t.idle();
  assert.ok(!await c.evaluate("Boolean(document.querySelector('.word-color-sample,[data-word-clipping]'))"));
  assert.equal((await d.status()).cursor,1);assert.deepEqual(model(await d.word()),model(solid));
  await open(2);await set(c,t,'start','#E5DFF1');await set(c,t,'end','#A4D5E3');await set(c,t,'angle','90');await t.shot('gradient');
  const gradient=await t.step('gradient',d.submit,model);
  assert.equal(gradient.pageBackground,'E5DFF1');assert.deepEqual(gradient.pageBackgroundGradient,{angle:90,endColor:'A4D5E3'});
  const {picked,move}=await drop();
  const sampled=await t.step('sample',async()=>{
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,...move,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  },model);
  assert.equal(sampled.pageBackground,picked.slice(1));assert.ok(!sampled.pageBackgroundGradient);
  for(const [i,tile]of [[3,'paper'],[4,'grid']]){
    await select(t.word.blocks[0],2);
    await open(i);await t.idle();
    t.log('draft-'+i,{fields:await c.evaluate("Array.from(document.querySelectorAll('dialog[open] [name]'),n=>n.name)")});
    await t.shot('before-'+tile);await set(c,t,'tile',tile);await set(c,t,'color',i===3?'#F3EBE3':'#FAF6FB');await t.shot(tile);
    const w=await t.step(tile,d.submit,model);assert.equal(w.pageBackgroundImage.tile,true);
    await d.observe(paper+' .word-page-background-image');
    await t.shot(tile+'-applied');assert.equal(await theme(),initial);
  }
  await open(5);await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'local photo');
  await d.press('Escape','Escape',27);await t.idle();assert.equal((await d.status()).cursor,5);
  await t.cold('paper',model);assert.equal(await theme(),initial);
  c.passed('UI-N093');
}
