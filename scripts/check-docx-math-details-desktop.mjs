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
import { clickWordRibbon } from './docx-ribbon-controls.mjs';
import { buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {localDocxDriver,localWordFixtures,paperEquationSlotFixtures} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {action,q,ribbon,sha} from './check-docx-story-paper-desktop.mjs';

export const fixtures=[localWordFixtures[0],paperEquationSlotFixtures[0]];
const eq=' [data-word-equation-ordinal="0"]';
const selected=eq+'[data-selected]';
const slot=' [data-word-math-slot]';
const input='.form-popover input[aria-label="公式项内容"]';
const tab=name=>ribbon+' [data-office-tab="'+name+'"]';
const selectedTab=name=>tab(name)+'[aria-selected=true]';
const gallery='.word-math-menu';
const formula=(w,n)=>w.blocks.find(a=>a.id==='word:para:'+n)?.runs.find(b=>b.math)?.math;
const command=name=>action(name)+':enabled';
export async function run(context){
  const {evaluate,mouseClick,until,resize,shot,passed,call}=context;
  const d=localDocxDriver(context);
  const report={build:buildId(),sources:Object.fromEntries(fixtures.map(name=>[name,sha(readFileSync(join(context.project,name)))])),checks:[]};
  const log=(stage,detail)=>{report.checks.push({stage,...detail});d.record('math-details',null,report)};
  const click=async selector=>{await d.observe(selector);await mouseClick(selector)};
  const show=async selector=>{
    await d.observe(selector);
    await evaluate('document.querySelector('+q(selector)+').scrollIntoView({block:"center",behavior:"instant"})');
  };
  const check=async(fn,arg)=>evaluate('('+fn.toString()+')('+q(arg)+')');
  await resize(1760,1002);
  const [book,flow]=fixtures;
  await d.scenario(book);
  const para=d.line('E0000042'),frame=para+eq;
  const before=await d.status();
  const layout=async()=>check(selector=>{
    const n=document.querySelector(selector),box=n.getBoundingClientRect();
    const buttons=Array.from(n.querySelectorAll('button.word-equation-handle')).map(b=>{
      const r=b.getBoundingClientRect();
      return {label:b.getAttribute('aria-label'),left:r.left,right:r.right,width:r.width,
        hit:b.contains(document.elementFromPoint(r.left+r.width/2,r.top+r.height/2))};
    });
    return {selected:n.hasAttribute('data-selected'),left:box.left,right:box.right,buttons,
      outline:getComputedStyle(n).outlineStyle,tab:document.querySelector('[data-office-tab=equation]')?.getAttribute('aria-selected')};
  },frame);
  await show(frame);
  await click(tab('layout'));
  await click(frame+' math');
  await d.observe(para+selected);
  await d.observe(selectedTab('equation'));
  const visible=await layout();
  log('D008 formula context',{visible});
  assert.ok(visible.selected&&visible.outline==='solid');
  assert.deepEqual(visible.buttons.map(b=>b.label),['选择整式','公式选项']);
  assert.ok(visible.buttons.every(b=>b.width>0&&b.hit));
  assert.ok(visible.buttons[0].right<=visible.left&&visible.buttons[1].left>=visible.right);
  await click(frame+' [aria-label="选择整式"]');
  await click(frame+' [aria-label="公式选项"]');
  await d.observe('[role=menuitem][aria-label="LaTeX 输入"]');
  await shot('math-context');
  await d.press('Escape','Escape',27);
  await d.clickGlyph(para,2);
  await d.observe(selectedTab('layout'));
  const hidden=await layout();
  log('D008 return to page',{hidden});
  assert.ok(!hidden.selected&&hidden.outline==='none'&&hidden.tab!=='true');
  assert.ok(hidden.buttons.every(b=>b.width===0&&!b.hit));
  assert.equal((await d.status()).revision,before.revision);
  await shot('math-back');
  passed('UI-T390');

  await context.toggleMax(false);
  const test=probe(context,flow);
  const samples=['分式','上下标','带指数根式','矩阵','差商','积分','括号','函数','极限'];
  const id=i=>'C123000'+i;
  const operand=(name,text)=>'<m:'+name+'><m:r><m:t>'+text+'</m:t></m:r></m:'+name+'>';
  const display='<w:p w14:paraId="C1230010"><m:oMathPara><m:oMath><m:nary><m:naryPr><m:chr m:val="∫"/></m:naryPr>'
    +operand('sub','0')+operand('sup','9')+operand('e','x')+'</m:nary></m:oMath></m:oMathPara></w:p>';
  test.prepare(xml=>xml.replace('<w:sectPr',samples.map((name,i)=>
    '<w:p w14:paraId="'+id(i)+'"><w:r><w:t>'+name+' · 来源</w:t></w:r></w:p>').join('')+display+'<w:sectPr'));
  await d.scenario(flow);
  const p=n=>d.line(String(33000000+n));
  const clickFormula=async n=>{
    await show(p(n)+eq);
    await click(p(n)+eq+' math');
    await d.observe(p(n)+selected);
    await d.observe(selectedTab('equation'));
  };
  const baseline=await d.word();
  const initial=await d.status();
  const source=formula(baseline,33000007);
  const metrics=async n=>check(s=>{
    const math=document.querySelector(s),box=math.getBoundingClientRect();
    const glyphs=Array.from(math.querySelectorAll('mi,mn,mo'),g=>{
      const style=getComputedStyle(g);
      return [g.textContent,style.fontFamily,style.fontSize,style.fontStyle,style.fontWeight];
    });
    return {glyphs,slots:math.querySelectorAll('[data-word-math-slot]').length,height:box.height,width:box.width};
  },p(n)+eq+' math');
  const initialShape=await metrics(7);
  assert.ok(initialShape.slots>=4&&initialShape.glyphs.length>=4);
  await clickFormula(7);
  await click(command('线性输入'));
  const linear=p(7)+eq+' .word-equation-linear';
  await d.observe(linear);
  assert.equal(await check(s=>document.querySelector(s).value,linear),source.linear);
  await shot('math-linear');
  await click(command('专业排版'));
  await d.observe(p(7)+eq+' msup');
  assert.deepEqual(formula(await d.word(),33000007),source);
  const restoredShape=await metrics(7);
  assert.deepEqual(restoredShape,initialShape);
  await shot('math-professional');
  await clickFormula(1);
  await click(command('线性输入'));
  await until(()=>evaluate('document.body.innerText.includes("无法在线性显示中保留")'),'unsupported equation remains intact');
  await shot('math-conversion-refused');
  const first=formula(baseline,33000001);
  assert.deepEqual(formula(await d.word(),33000001),first);
  assert.equal((await d.status()).revision,initial.revision);
  log('D046 conversion',{source,initialShape,restoredShape,retained:first,revision:initial.revision});
  await d.press('Escape','Escape',27);
  passed('UI-T395');
  const line=i=>d.line(id(i)),row=i=>line(i)+eq;
  const mutations=[];
  const selectedMath=(w,i)=>w.blocks.find(b=>b.id==='word:para:'+id(i)).runs.filter(run=>run.math).map(run=>run.math);
  const snapshot=(w,i)=>selectedMath(w,i).map(({display,ast})=>({display,ast}));
  const apply=async(i,label,commit,navigate)=>{
    const prior=await d.status(),before=snapshot(await d.word(),i);
    const wait=position=>until(async()=>(await d.status()).cursor===position,label+' history '+position);
    await commit();
    await wait(prior.cursor+1).catch(async error=>{
      log('failed write',{label,cursor:(await d.status()).cursor,notice:await evaluate('document.body.innerText.slice(-450)')});
      await shot('math-error');
      throw error;
    });
    const after=snapshot(await d.word(),i);
    const delimiters=async value=>{
      if(label!=='change delimiters')return;
      const selector=row(6)+' math';
      await until(()=>check(([s,text])=>document.querySelector(s)?.textContent===text,[selector,value]),'delimiter repaint '+value);
    };
    await delimiters('[x]');
    assert.notDeepEqual(after,before);
    if(navigate)await navigate();
    await d.history('撤销');await wait(prior.cursor);
    assert.deepEqual(snapshot(await d.word(),i),before);
    await delimiters('(x)');
    await d.history('重做');await wait(prior.cursor+1);
    assert.deepEqual(snapshot(await d.word(),i),after);
    await delimiters('[x]');
    await until(()=>check(([s,count])=>document.querySelector(s)?.querySelectorAll('math').length===count,[line(i),after.length]),'redraw '+label);
    mutations.push(label);
    log(label,{paragraph:id(i),before:sha(JSON.stringify(before)),after:sha(JSON.stringify(after)),undo:true,redo:true});
  };
  const focused=async(i,path)=>{
    const target=row(i)+' [data-word-math-slot="'+path+'"]';
    await until(()=>check(s=>document.activeElement===document.querySelector(s),target),'slot focus '+target);
  };
  const navigation=async(i,addresses,keys)=>{
    const trail=[];
    const visit=async index=>{await focused(i,addresses[index]);trail.push(addresses[index])};
    await visit(0);
    for(const [key,index] of keys){
      await d.press(key,key,{ArrowDown:40,ArrowUp:38,ArrowRight:39,ArrowLeft:37,Tab:9}[key]);
      log('key '+samples[i],{key,want:addresses[index],focus:await check(s=>[...document.querySelectorAll(s+' [data-word-math-slot]')].map(n=>{
        const r=n.getBoundingClientRect();
        return {slot:n.dataset.wordMathSlot,active:n===document.activeElement,x:r.x+r.width/2,y:r.y+r.height/2};
      }),row(i))});
      await visit(index);
    }
    log('slot navigation '+samples[i],{trail});
    await shot('math-slots-'+i);
    if(i===3){
      await d.press('Tab','Tab',9);
      await until(async()=>(await d.cursor())?.id==='word:para:'+id(i),'last cell exits to paper');
      assert.ok(await evaluate('!document.activeElement?.closest("[data-word-math-slot]")'));
      log('last slot exits to body',{cursor:await d.cursor()});
    }
  };
  const insert=async(i,navigate)=>{
    await show(line(i));
    await d.clickGlyph(line(i),1);
    await click(tab('insert'));
    await clickWordRibbon(context,'button[aria-label="公式结构库"]:enabled');
    const item=gallery+' button[aria-label="'+samples[i]+'"]';
    await d.observe(item);
    if(i===0)await shot('math-gallery');
    await apply(i,'insert '+samples[i],()=>click(item),navigate);
    await d.observe(row(i)+' math');
  };
  const change=async(i,path,value)=>{
    const target=row(i)+' [data-word-math-slot="'+path+'"]';
    await show(target);
    const point=await context.mousePoint(target);
    const empty=await check(s=>document.querySelector(s).hasAttribute('data-word-math-placeholder'),target);
    for(const clickCount of empty?[1]:[1,2])for(const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
    await click(input);
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'a',code:'KeyA',windowsVirtualKeyCode:65,
      modifiers:process.platform==='darwin'?4:2,...(type==='keyDown'?{commands:['selectAll']}:{})});
    await d.typing(value);
    assert.equal(await check(s=>document.querySelector(s).value,input),value);
    await apply(i,'edit '+samples[i]+' '+path+' '+value,()=>click('.form-popover button[type=submit]'));
    await until(()=>check(([s,v])=>document.querySelector(s)?.textContent===v,[target,value]),'paint slot '+path);
  };
  const simple=['0.0.0.0','0.1.0.0','0.2.0.0'];
  const matrixPaths=['0.0.0.0.0','0.0.1.0.0','0.1.0.0.0','0.1.1.0.0'];
  for(const [i,paths,keys,values] of [
    [0,simple.slice(0,2),[['ArrowDown',1],['ArrowUp',0],['Tab',1]],['分子','分母']],
    [1,simple,[['Tab',1],['ArrowUp',2],['ArrowDown',1]],['底','下','上']],
    [2,[simple[1],simple[0]],[['ArrowLeft',0],['Tab',1],['ArrowLeft',0],['ArrowRight',1]],['被开方数','指数']],
    [3,matrixPaths,[['Tab',1],['Tab',2],['ArrowUp',0],['ArrowRight',1],['ArrowDown',3]],['甲','乙','丙','丁']],
  ]){
    await insert(i,()=>navigation(i,paths,keys));
    for(const [j,value] of values.entries())await change(i,paths[j],value);
  }
  await insert(4);
  const symbol=async(glyph,term)=>{
    await clickWordRibbon(context,'button[aria-label="公式符号"]:enabled');
    await d.observe('.word-math-symbols strong');
    const headings=await check(s=>Array.from(document.querySelectorAll(s),n=>n.textContent),'.word-math-symbols strong');
    log('symbol '+glyph,{headings});
    assert.ok(headings.includes('希腊字母')&&headings.includes('关系符'));
    assert.equal(headings[0],term?'插入到当前公式项末尾':'插入为新公式');
    await shot('math-symbol-'+(term?'term':'new'));
    await apply(4,'symbol '+glyph,()=>click('.word-math-symbols button[aria-label="'+glyph+'"]'));
  };
  await show(row(4));
  await click(row(4)+' mfrac'+slot);
  await focused(4,simple[0]);
  await d.observe(selectedTab('equation'));
  await symbol('π',true);
  assert.deepEqual(selectedMath(await d.word(),4).map(a=>a.text),['ΔyπΔx']);
  // Undo and redo keep one equation here. Counting nodes can still
  // match the undo frame while the new AST is waiting to be painted.
  await until(()=>check(selector=>document.querySelector(selector)?.textContent==='ΔyπΔx',row(4)+' mfrac'),
    'the redone fraction shows the inserted symbol before selecting the whole equation');
  await show(row(4));
  await click(row(4)+' math');
  await click(row(4)+' [aria-label="选择整式"]');
  await until(()=>check(selector=>{
    const equation=document.querySelector(selector);
    return equation?.hasAttribute('data-selected') && document.activeElement===equation && !getSelection().toString();
  },row(4)),'the whole equation owns focus without selecting the paragraph');
  await d.observe(selectedTab('equation'));
  await symbol('≤',false);
  assert.deepEqual(selectedMath(await d.word(),4).map(a=>a.text).sort(),['ΔyπΔx','≤'].sort());
  for(const [i,paths,labels] of [
    [5,['0.1.0.0','0.2.0.0','0.3.0.0'],['0','9','x']],
    [6,['0.1.0.0'],['x']],
    [7,simple.slice(0,2),['cos','x']],
    [8,simple.slice(0,2),['lim','x→0']],
  ]){
    await insert(i);
    for(const [j,path] of paths.entries())if(i!==8||j)await change(i,path,labels[j]);
  }
  await show(row(6));
  await click(row(6)+' math');
  await click(command('线性输入'));
  const field=row(6)+' .word-equation-linear';
  await d.observe(field);
  assert.equal(await check(s=>document.querySelector(s).value,field),'(x)');
  await check(s=>{const n=document.querySelector(s);n.focus();n.select()},field);
  await d.typing('[x]');
  assert.equal(await check(s=>document.querySelector(s).value,field),'[x]');
  await apply(6,'change delimiters',()=>click(command('专业排版')));
  const inspect=async label=>{
    const groups=await check(selectors=>selectors.map(s=>{
      const m=document.querySelector(s);
      if(!m)return null;
      const box=m.getBoundingClientRect();
      return {height:box.height,width:box.width,display:m.getAttribute('display'),text:m.textContent,
        functionOperators:[...m.querySelectorAll('mo')].filter(n=>n.textContent==='\u2061').map(n=>
          [n.previousElementSibling?.textContent,n.nextElementSibling?.textContent]),
        rows:Array.from(m.querySelectorAll('mtr'),r=>[...r.children].map(c=>{
          const b=c.getBoundingClientRect();
          return {text:c.textContent,x:b.left+b.width/2,y:b.top+b.height/2};
        }))};
    }),[...samples.map((_,i)=>row(i)+' math'),d.line('C1230010')+eq+' math']);
    log(label,{groups});
    assert.ok(groups.every(g=>g&&g.height>0&&g.width>0));
    const matrix=groups[3].rows;
    assert.deepEqual(matrix.map(row=>row.map(c=>c.text)),[['甲','乙'],['丙','丁']]);
    for(let j=0;j<2;j++)assert.ok(Math.abs(matrix[0][j].x-matrix[1][j].x)<1&&matrix[0][j].y<matrix[1][j].y);
    assert.equal(groups[5].display,'inline');
    assert.equal(groups[9].display,'block');
    assert.equal(groups[5].text,'∫09x');
    assert.equal(groups[9].text,groups[5].text);
    assert.equal(groups[6].text,'[x]');
    // MathML uses an invisible function application operator. It must
    // separate the operands on screen and stay out of the OOXML text.
    assert.equal(groups[7].text,'cos\u2061x');
    assert.deepEqual(groups[7].functionOperators,[['cos','x']]);
    assert.equal(await check(s=>document.querySelector(s+' mo')?.textContent,row(7)),'\u2061');
    assert.equal(groups[8].text,'limx→0');
  };
  await inspect('paper after edits');
  await shot('math-templates');
  const final=await d.word();
  const last=await d.status();
  await test.reopen();
  assert.notEqual(last.id,(await d.status()).id);
  assert.equal((await d.status()).dirty,false);
  if(await evaluate('Boolean(document.querySelector(\'button.document-mode[aria-label="编辑"]\'))'))await click('button.document-mode[aria-label="编辑"]');
  await d.observe(row(0)+' mfrac');
  await show(row(4));
  await inspect('cold paper');
  await shot('math-reopened');
  const fresh=await d.word();
  for(let i=0;i<samples.length;i++)assert.deepEqual(snapshot(fresh,i),snapshot(final,i));
  const saved=readFileSync(join(context.project,flow));
  const doc=strFromU8(unzipSync(saved)['word/document.xml']);
  assert.equal((doc.match(/<m:oMath>/gu)??[]).length,18);
  assert.ok(!doc.includes('<w:drawing>'));
  assert.ok(!doc.includes('\u2061'));
  for(const name of fixtures){
    const file=join(context.mediaFixture,'__echoink_document_fixtures__','docx',name);
    assert.equal(sha(readFileSync(file)),report.sources[name]);
  }
  log('cold',{mutations,saved:sha(saved),dirty:false,equations:samples.map((_,i)=>selectedMath(fresh,i))});
  passed('UI-T391');passed('UI-T393');
  passed('UI-T392');passed('UI-T394');
}
