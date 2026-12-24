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
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { clickWordRibbon } from './docx-ribbon-controls.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { buttons,ribbon,tab,item,para,tables,texts,q,properties,hover } from './check-docx-table-surface-desktop.mjs';

const sources={
  8:['docx-01-operations-handbook.docx','07aca519153f'],
  10:['docx-03-repeated-table-headers.docx','61b42412d548'],
  31:['docx-20-reservoir-table-register.docx','95e667bf59c5'],
  32:['docx-21-valve-handover-table-layout.docx','fc35d3f94c47'],
  47:['docx-34-intake-calibration-worksheet.docx','1ec461eccb7f'],
  107:['docx-68-south-reach-grid-and-floating-table.docx','497597f0fffb'],
  113:['docx-73-south-reach-cell-border-priorities.docx','2361c6e59194'],
};
export const ribbonFixtures=Object.values(sources).map(([name])=>name);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const fingerprint=value=>sha(JSON.stringify(value));
const action=label=>ribbon+buttons(label)+'.office-action';
const member=(t,r,c)=>t.rows.at(r).cells.at(c);
const cell=(t,r,c,p=0)=>para(member(t,r,c).blocks[p]);
const prose=w=>w.blocks.filter(p=>p.type==='paragraph').map(p=>p.text);
const appearance=block=>block.type==='table'?{
  style:block.styleId,width:block.width,columns:block.columnWidths,layout:block.layout,alignment:block.alignment,indent:block.indent,
  caption:block.caption,description:block.description,position:block.floatingPosition,borders:block.borders,
  rows:block.rows.map(row=>[row.gridBefore,row.gridAfter,row.height,row.heightRule,row.repeatHeader,row.cantSplit,
    row.cells.map(c=>[c.gridColumnIndex,c.colSpan,c.verticalMerge,c.width,c.verticalAlign,c.textDirection,c.shading,c.borders,c.margins,c.blocks.map(appearance)])]),
}:[block.text,block.paragraphFormat?.alignment,block.runs?.filter(r=>r.text).map(r=>[r.bold,r.italic,r.underline,r.fontSize,r.fontFamily,r.asciiFont,r.eastAsiaFont])];
const signature=w=>fingerprint(w.blocks.map(appearance));
const number=(n,delta=.12)=>value=>Math.abs(value-n)<delta;
export async function launch(context,id,index=0,fixtures=sources){
  const {project,until,resize,call,evaluate,mouseClick,shot,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=context;
  const d=localDocxDriver(context);
  const [name,hash]=fixtures[id];
  const file=join(project,name),source=readFileSync(file),initialHash=sha(source),entries=unzipSync(source);
  assert.ok(initialHash.startsWith(hash));
  const clip=await installMemoryClipboard(context);
  await resize(1728,995);await d.scenario(name);
  const original=await d.word(),records=[];
  const note=(step,extra={})=>{records.push({step,...extra});d.record('table-ribbon',null,{name,id,initialHash,records})};
  const idle=async()=>{await evaluate('document.body.offsetWidth');await new Promise(r=>setTimeout(r,60))};
  const click=async selector=>{
    await d.observe(selector);
    if(selector.startsWith('.menu['))await evaluate(q(selector)+'.scrollIntoView({block:"nearest",behavior:"instant"})');
    await idle();await mouseClick(selector);await idle();
  };
  const selectTable=()=>click(tab('table'));
  const tool=async label=>{await clickWordRibbon(context,buttons(label)+'.office-action:enabled');await idle()};
  const get=w=>tables(w)[index];
  const table=async()=>get(await d.word());
  const pointer=async(type,p,button='left',buttons=0)=>call('Input.dispatchMouseEvent',{type,...p,button,buttons,clickCount:1});
  const show=async(selector,label)=>{
    await d.observe(selector);await evaluate(q(selector)+'.scrollIntoView({block:"center",behavior:"instant"})');
    await idle();if(label)await shot(label);
  };
  const choose=async(r,c,offset=1,p=0)=>{
    const selector=cell(await table(),r,c,p);await d.observe(selector);
    if(await evaluate(q(selector)+'.textContent.length>0'))await d.clickGlyph(selector,offset);
    else {await show(selector);await click(selector)}
    await idle();await d.observe(tab('table'));return selector;
  };
  const right=async selector=>{
    const pt=await evaluate('(()=>{const r='+q(selector)+'.getBoundingClientRect();return {x:r.left+5,y:r.top+r.height/2}})()');
    await pointer('mousePressed',pt,'right',2);await pointer('mouseReleased',pt,'right');await d.observe(item('表格属性'));await idle();
  };
  const selected=()=>evaluate('Array.from(document.querySelectorAll(".document-body [data-word-cell-selected]"),c=>c.textContent)');
  const drag=async(r0,c0,r1,c1,n)=>{
    const t=await table(),first=cell(t,r0,c0),last=cell(t,r1,c1);await show(first);
    const [a,b]=await evaluate('['+q(first)+','+q(last)+'].map(p=>{const r=p.getBoundingClientRect();return {x:r.left+6,y:r.top+r.height/2}})');
    await pointer('mousePressed',a,'left',1);await pointer('mouseMoved',b,'left',1);await pointer('mouseReleased',b);
    await idle();const values=await selected();note('drag',{a,b,r0,c0,r1,c1,values});
    if(n!==undefined)assert.equal(values.length,n);await selectTable();
  };
  const run=async(label,change,check)=>{
    const w=await d.word(),before=signature(w),cursor=(await d.status()).cursor;
    await change();await until(async()=>(await d.status()).cursor===cursor+1,label+' single history item');
    await idle();const after=await d.word(),key=signature(after),t=get(after);
    const result={before,after:key,cursor:await d.cursor(),rows:t?.rows.length,columns:t?.columnWidths,values:t&&t.rows.length<20?texts(t):undefined};
    note(label,result);assert.notEqual(key,before);
    if(check)await check(t,result,after);
    await d.roundtrip(w=>signature(w)===before,w=>signature(w)===key);
    note(label+'-history',{undo:cursor,redo:cursor+1});
    return t;
  };
  const save=async(label,r=0,c=0)=>{
    const w=await d.word();await saveDocument();
    const bytes=readFileSync(file),saved=unzipSync(bytes);
    for(const key of Object.keys(entries).filter(k=>k.startsWith('word/media/')||['word/styles.xml','word/numbering.xml'].includes(k)))
      assert.deepEqual(saved[key],entries[key]);
    if(out)writeFileSync(join(out,'saved-'+label+'.docx'),bytes);
    await reopenSavedOffice(name,'.document-body .office-page');await idle();
    const actual=await d.word(),t=get(actual);
    assert.deepEqual(actual.blocks.map(appearance),w.blocks.map(appearance));
    note(label+'-reopen',{sha:sha(bytes),styles:saved['word/styles.xml']?sha(saved['word/styles.xml']):null,before:signature(w),after:signature(actual)});
    if(t && !await evaluate('Boolean('+q(cell(t,r,c))+')'))await edit();
    await show(t?cell(t,r,c):para(actual.blocks.find(p=>p.type==='paragraph'&&p.text)),label+'-reopen');
    return t;
  };
  const edit=async()=>{
    if(await evaluate('Boolean('+q('button.document-mode[aria-label="编辑"]')+')'))await click('button.document-mode[aria-label="编辑"]');
    await d.observe('.document-body[data-word-paper-editor]');
  };
  const cancel=()=>click(d.modal+' button[aria-label="取消"]');
  const reset=async w=>{await d.history('撤销');await until(async()=>signature(await d.word())===signature(w),'table restore');await idle()};
  const command=async(label,title,r,c,check)=>{await choose(r,c);await selectTable();return run(label,()=>tool(title),check)};
  note('open',{theme:await evaluate('document.documentElement.dataset.theme'),index,projection:signature(original),sizes:tables(original).map(t=>[t.rows.length,t.columnWidths])});
  return {...d,clip,original,note,click,selectTable,tool,get,table,pointer,show,choose,right,selected,drag,run,save,edit,cancel,reset,command,idle};
}
const pop='.form-popover form ';
const splitSubmit=pop+'button[type=submit]';
const changeSplit=async(context,columns,rows)=>context.evaluate('Array.from(document.querySelectorAll("'+pop+'input[type=number]"),(el,i)=>{el.value=['+columns+','+rows+'][i];el.dispatchEvent(new Event("input",{bubbles:true}))})');
async function merge(d,label,r0,c0,r1,c1){
  await d.drag(r0,c0,r1,c1,(r1-r0+1)*(c1-c0+1));
  return d.run(label,()=>d.tool('合并单元格'));
}
export async function checkMerge(context){
  const d=await launch(context,31,1);
  const {evaluate,shot,passed}=context;
  const orig=d.get(d.original),values=texts(orig),widths=orig.columnWidths;
  const rectangle=async selector=>evaluate('('+function(sel){
    const t=document.querySelector(sel).closest('table');
    return Array.from(t.rows,r=>Array.from(r.cells,c=>{
      const b=c.getBoundingClientRect(),s=getComputedStyle(c);
      return [b.x,b.y,b.width,b.height,s.borderTopStyle,s.borderLeftStyle,s.borderBottomStyle,s.borderRightStyle];
    }));
  }+')('+JSON.stringify(selector)+')');
  const start=await d.choose(1,0);await d.selectTable();
  await d.observe(action('合并单元格')+':disabled');
  const before=await rectangle(start);await shot('t330-one');
  const t=await merge(d,'t330',1,0,2,1);
  const first=member(t,1,0),second=member(t,2,0);
  assert.equal(first.verticalMerge,'restart');assert.equal(second.verticalMerge,'continue');
  assert.equal(first.colSpan,2);assert.equal(second.colSpan,2);
  assert.deepEqual(first.blocks.map(p=>p.text),values.slice(1,3).flatMap(r=>r.slice(0,2)));
  const mergedCell=cell(t,1,0);
  await d.show(mergedCell,'t330-merged');
  const shape=await rectangle(mergedCell);d.note('t330-edges',{before,shape});
  assert.ok(number(before[1][0][2]+before[1][1][2],1)(shape[1][0][2]));
  assert.deepEqual(shape[1][0].slice(4),[before[1][0][4],before[1][0][5],before[2][0][6],before[1][1][7]]);
  await d.choose(1,0);await d.selectTable();await d.tool('选择');await d.click(item('单元格'));
  const selected=await d.selected();
  assert.deepEqual(selected,[first.blocks.map(p=>p.text).join('')]);
  await shot('t330-selected');await d.save('t330',1,0);passed('UI-T330');
  await d.edit();await d.choose(1,0);await d.selectTable();await d.tool('拆分单元格');
  await d.observe(splitSubmit+':enabled');
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("'+pop+'input[type=number]"),e=>e.valueAsNumber)'),[2,2]);
  await changeSplit(context,0,2);await d.observe(splitSubmit+':disabled');
  assert.match(await evaluate(q(pop.trim())+'.textContent'),/至少拆成两个单元格/);
  await shot('t331-invalid');await changeSplit(context,2,2);
  const split=await d.run('t331',()=>d.click(splitSubmit+':enabled'));
  assert.deepEqual(split.columnWidths,widths);assert.deepEqual(texts(split).slice(1,3).map(r=>r.slice(0,2)),[[first.blocks.map(p=>p.text).join('\n'),''],['','']]);
  await d.save('t331',1,0);passed('UI-T331');
}
export async function checkRows(context){
  const d=await launch(context,31,1);
  const {passed}=context;
  await d.command('t321-header','重复标题行',0,0);
  const group=await merge(d,'t321-vertical',1,1,2,1);
  assert.equal(member(group,1,1).verticalMerge,'restart');
  const insert=async(label,r)=>d.command(label,'上方插入行',r,0,(t,result)=>{
    assert.equal(result.cursor?.id,member(t,r,0).blocks[0].id);
    assert.equal(result.cursor?.offset,0);
  });
  const before=await insert('t321-before',1);
  assert.equal(before.rows[0].repeatHeader,true);assert.equal(!!before.rows[1].repeatHeader,false);
  assert.equal(before.rows[1].height,group.rows[1].height);assert.equal(before.rows[1].heightRule,'exact');
  assert.deepEqual(texts(before)[1],['','','']);
  assert.equal(member(before,2,1).verticalMerge,'restart');assert.equal(member(before,3,1).verticalMerge,'continue');
  await d.show(cell(before,1,0),'t321-top');
  const inside=await insert('t321-interior',3);
  assert.equal(member(inside,3,1).verticalMerge,'continue');assert.equal(member(inside,4,1).verticalMerge,'continue');
  assert.deepEqual(texts(inside)[2],texts(group)[1]);
  d.note('t321-height',{first:before.rows[1].height,source:group.rows[1].height,merge:inside.rows.map(r=>r.cells[1].verticalMerge)});
  await d.save('t321',2,1);passed('UI-T321');
  await d.edit();
  const plain=await d.command('t323-plain','删除行',1,0);
  assert.deepEqual(texts(plain),texts(inside).filter((_,i)=>i!==1));
  const reduced=await d.command('t323-merged','删除行',1,0);
  assert.equal(member(reduced,1,1).verticalMerge,'restart');
  assert.equal(member(reduced,2,1).verticalMerge,'continue');
  assert.equal(texts(reduced)[1][1],texts(group)[1][1]);
  await d.show(cell(reduced,1,1),'t323-merged');
  const lone=await d.command('t323-remaining','删除行',2,0);
  assert.equal(member(lone,1,1).verticalMerge,undefined);
  await d.save('t323-left',1,1);await d.edit();
  await d.drag(1,0,2,2,6);
  const one=await d.run('t323-header-only',()=>d.tool('删除行'));
  assert.deepEqual(texts(one),[texts(group)[0]]);
  await d.command('t323-last','删除行',0,0,(_,result,w)=>{
    assert.deepEqual(prose(w),prose(d.original));
    assert.ok(w.blocks.some(p=>p.type==='paragraph'&&p.id===result.cursor?.id));
  });
  assert.equal(tables(await d.word()).length,1);
  assert.equal(await context.evaluate('!!'+q(tab('table'))),false);
  await d.save('t323');
  assert.deepEqual(prose(await d.word()),prose(d.original));passed('UI-T323');
}
async function tableBounds(context,selector){
  return context.evaluate('('+function(s){
    const t=document.querySelector(s).closest('table'),p=t.closest('.office-page');
    const box=t.getBoundingClientRect(),paper=p.getBoundingClientRect(),style=getComputedStyle(p);
    const last=t.rows[t.rows.length-1],widths=Array.from(last.cells,c=>c.getBoundingClientRect().width);
    const border=element=>{
      const css=getComputedStyle(element);
      return ['Top','Bottom','Left','Right'].map(k=>[css['border'+k+'Style'],css['border'+k+'Width'],css['border'+k+'Color']]);
    };
    return {width:box.width,area:paper.width-parseFloat(style.paddingLeft)-parseFloat(style.paddingRight),
      indent:box.left-paper.left-parseFloat(style.paddingLeft),widths,leading:border(last.cells[0]),trailing:border(last.cells[last.cells.length-1])};
  }+')('+JSON.stringify(selector)+')');
}
export async function checkWide(context){
  const d=await launch(context,32,1);
  const {evaluate,shot,passed}=context;
  const t=d.get(d.original);
  await d.choose(1,3);await d.selectTable();
  const before=await tableBounds(context,cell(t,1,3));
  const result=await d.run('t325',()=>d.tool('右侧插入列'),async next=>{
    const after=await tableBounds(context,cell(next,1,4)),notice=await evaluate('document.querySelector("#notice").textContent');
    d.note('t325-placement',{before,after,notice});await shot('t325-feedback');
    assert.deepEqual(next.columnWidths,[...t.columnWidths,t.columnWidths[3]]);
    assert.equal(next.width.value,t.width.value+t.columnWidths[3]);
    assert.deepEqual(texts(next),texts(t).map(row=>[...row,'']));
    assert.deepEqual(next.borders,t.borders);
    assert.deepEqual(after.trailing,before.trailing);
    before.widths.forEach((v,i)=>assert.ok(number(v,1)(after.widths[i])));
    assert.ok(after.width>after.area+2);
    assert.match(notice,/版心/);
  });
  await d.save('t325',1,4);
  assert.deepEqual(texts(await d.table()),texts(result));
  passed('UI-T325');
}
export async function checkRemove(context){
  const d=await launch(context,31,1);
  const {passed}=context;
  const merged=await merge(d,'t324-horizontal',1,0,1,1);
  const before=await tableBounds(context,cell(merged,0,0));
  const added=await d.command('t324-add','左侧插入列',0,0);
  assert.deepEqual(added.columnWidths,[merged.columnWidths[0],...merged.columnWidths]);
  const after=await tableBounds(context,cell(added,0,0));
  d.note('t324-placement',{before,after});
  assert.deepEqual(texts(added),texts(merged).map(row=>['',...row]));
  assert.equal(member(added,1,1).gridColumnIndex,1);assert.equal(member(added,1,1).colSpan,2);
  assert.deepEqual(added.width,merged.width);assert.deepEqual(after.leading,before.leading);
  assert.ok(after.width>before.width+1&&after.width<=after.area+2);
  await d.save('t324');passed('UI-T324');await d.edit();
  const reduced=await d.command('t326-span','删除列',1,1);
  assert.equal(member(reduced,1,1).colSpan??1,1);
  assert.deepEqual(texts(reduced),texts(added).map((r,i)=>i===1?r:r.filter((_,j)=>j!==1)));
  await d.show(cell(reduced,1,1),'t326-span');
  await d.drag(0,0,3,1,8);
  const one=await d.run('t326-one',()=>d.tool('删除列'));
  assert.deepEqual(texts(one),texts(reduced).map(r=>r.slice(-1)));
  await d.save('t326-one');await d.edit();
  await d.command('t326-last','删除列',0,0,(_,result,w)=>{
    assert.deepEqual(prose(w),prose(d.original));
    assert.ok(w.blocks.some(p=>p.type==='paragraph'&&p.id===result.cursor?.id));
  });
  assert.equal(tables(await d.word()).length,1);
  await d.save('t326');assert.deepEqual(prose(await d.word()),prose(d.original));passed('UI-T326');
}
export async function checkContext(context){
  const d=await launch(context,8);
  const {evaluate,shot,passed}=context;
  const pair=async present=>{
    const names=await evaluate('[...document.querySelectorAll(".document-ribbon:not([hidden]) [data-office-tab]")].filter(n=>n.getClientRects().length).map(n=>n.dataset.officeTab)');
    for(const n of ['table','table-style'])assert.equal(names.includes(n),present);
  };
  const point=await d.choose(8,0,6);
  await pair(true);
  assert.equal(await evaluate(q(tab('home'))+'.ariaSelected'),'true');
  await shot('t319-home');
  const flags=async(label,n,statuses,inputs)=>{
    const commands=['合并单元格','拆分单元格','平均分布行','平均分布列'];
    const enabled=await evaluate('['+commands.map(cmd=>q(action(cmd))).join(',')+'].map(c=>!c.disabled)');
    const fields=await evaluate('Array.from(document.querySelectorAll(".document-ribbon:not([hidden]) .word-centimeters input"),c=>({enabled:!c.disabled,value:c.value}))');
    const selected=await d.selected();
    d.note(label,{commands,enabled,fields,selected});await shot(label);
    if(n!==undefined)assert.equal(selected.length,n);
    assert.deepEqual(enabled,statuses);
    assert.deepEqual(fields.map(x=>x.enabled),inputs);
  };
  const pick=async(label,r,c)=>{
    await d.choose(r,c);await d.selectTable();await d.tool('选择');await d.click(item(label));await d.selectTable();
  };
  await hover(context,d,point);
  await d.click('.word-table-handles:not([hidden]) [data-word-table-handle=move]');
  await d.selectTable();
  await flags('t320-all',34,[true,false,true,true],[false,false]);
  await pick('行',8,0);await flags('t320-row',4,[true,false,false,true],[true,true]);
  await pick('列',8,0);await flags('t320-column',9,[true,false,true,false],[true,true]);
  await d.drag(7,0,8,1,4);await flags('t320-box',4,[true,false,true,true],[true,true]);
  await d.drag(4,1,5,2);await flags('t320-irregular',undefined,[false,false,false,false],[false,false]);
  passed('UI-T320');
  await hover(context,d,point);
  const tail=d.original.blocks.slice(d.original.blocks.indexOf(d.get(d.original))+1).find(p=>p.text==='巡检路线');
  await d.clickGlyph(para(tail),1);await d.idle();await pair(false);
  const remaining=await evaluate('Array.from(document.querySelectorAll(".word-table-handles,.word-table-insert-target,.word-column-guide,[data-word-cell-selected],.word-table-selection-toolbar")).filter(n=>n.getClientRects().length).map(n=>n.className)');
  d.note('t319-clear',{remaining});assert.deepEqual(remaining,[]);
  await shot('t319-exit');assert.equal((await d.status()).dirty,false);passed('UI-T319');
  const before=await d.status();await d.choose(4,2);await d.selectTable();await d.tool('按列排序');
  await context.until(()=>evaluate('document.querySelector("#notice").textContent.includes("无法排序")'),'merged table warning');
  await shot('t351-merged');assert.deepEqual(await d.status(),before);d.note('t351-merged',{before,after:await d.status()});
  passed('UI-T351');
}
export async function checkProperties(context){
  const d=await launch(context,8);
  const {evaluate,shot,passed}=context;
  const {open,value,page}=properties(context,d);
  const before=await d.status();
  const snapshots=[];
  for(const route of ['ribbon','right']){
    await open(1,route==='right');
    const id='t339-'+route;
    const values={alignment:await value('alignment')};
    await d.fill('alignment','right');
    await page('行');values.height=await value('height');
    await d.fill('specified',true);await d.fill('height','1.4');
    await page('列');values.width=await value('column');await d.fill('column','3.5');
    await page('单元格');values.cell=await value('cellWidth');await d.fill('verticalAlign','bottom');
    await page('替代文字');values.title=await value('caption');await d.fill('caption','巡检记录');
    await d.fill('description','站点、测量值和行程');await shot(id+'-alt');
    await page('表格');assert.equal(await value('alignment'),'right');
    await page('行');assert.equal(await value('height'),'1.4');await shot(id+'-row');
    await page('列');assert.equal(await value('column'),'3.5');
    await page('单元格');assert.equal(await value('verticalAlign'),'bottom');
    await page('替代文字');assert.equal(await value('caption'),'巡检记录');
    await d.cancel();await d.idle();
    await context.until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'settings released');
    await d.idle();
    const cursor=await d.cursor();
    d.note(id,{values,cursor,active:await evaluate('document.activeElement.className')});snapshots.push(values);
    assert.equal(cursor?.id,member(d.get(d.original),8,1).blocks[0].id);
    assert.deepEqual(await d.status(),before);assert.equal(signature(await d.word()),signature(d.original));
  }
  assert.deepEqual(snapshots[0],snapshots[1]);passed('UI-T339');
  await open(1);await page('单元格');
  const child=d.modal+' button[aria-label="单元格选项"]';
  await d.click(child);
  assert.equal(await value('inherit','checked'),true);
  for(const key of ['left','right'])assert.equal(await value(key,'disabled'),true);
  const original={left:await value('left'),right:await value('right')};
  await shot('t343-inherit');await d.fill('inherit',false);
  await d.fill('left','.42');assert.equal(await value('right'),original.right);
  await shot('t343-left');await d.press('Escape','Escape',27);await d.idle();
  assert.ok(await evaluate('!!'+q(d.modal)));await shot('t343-parent');
  await d.press('Escape','Escape',27);await d.idle();assert.equal(await evaluate('!!'+q(d.modal)),false);
  assert.deepEqual(await d.status(),before);d.note('t343-escape',{original});passed('UI-T343');
}
export async function checkAlign(context){
  const d=await launch(context,31,1);
  const {passed,evaluate,shot}=context;
  const {page}=properties(context,d);
  await d.choose(1,0);await d.selectTable();await d.tool('表格属性');await page('行');await d.fill('height','3.8');
  await d.run('t345-height',()=>d.submit());
  const merged=await merge(d,'t345-merge',1,0,2,1);
  const positions=[];
  const measure=selector=>evaluate('('+function(sel){
    const td=document.querySelector(sel).closest('td,th'),bounds=td.getBoundingClientRect();
    const runs=Array.from(td.querySelectorAll('p[data-paragraph]'),p=>{
      const range=document.createRange();range.selectNodeContents(p);
      const r=range.getBoundingClientRect();
      return {top:r.top-bounds.top,bottom:bounds.bottom-r.bottom,left:r.left-bounds.left,right:bounds.right-r.right};
    });
    const edges=[runs[0].top,runs.at(-1).bottom];
    const pressed=Array.from(document.querySelectorAll('.word-table-alignments button[aria-pressed=true]'),b=>b.ariaLabel);
    return {runs,edges,height:bounds.height,rowspan:td.rowSpan,pressed};
  }+')('+JSON.stringify(selector)+')');
  const columnLabels=['左对齐','居中','右对齐'];
  for(const [y,vert] of ['顶端','垂直居中','底端'].entries()){
    const prefix='t'+(345+y);
    for(const [x,horiz] of columnLabels.entries()){
      const label=vert+horiz,id=prefix+'-'+x;
      await d.choose(1,0);await d.selectTable();
      const current=await d.run(id,()=>d.tool(label));
      assert.deepEqual(texts(current),texts(merged));
      const cellData=member(current,1,0);
      assert.equal(cellData.verticalAlign,['top','center','bottom'][y]);
      assert.deepEqual(cellData.blocks.map(p=>p.paragraphFormat?.alignment),Array(4).fill(['left','center','right'][x]));
      await d.choose(1,0);await d.selectTable();
      const info=await measure(cell(current,1,0));d.note(id+'-measure',info);await shot(id);
      assert.equal(info.rowspan,2);assert.deepEqual(info.pressed,[label]);
      assert.equal(info.runs.length,4);
      for(const line of info.runs){
        assert.ok(line.top>=-1&&line.bottom>=-1);
        assert.ok(x===0?line.left<line.right-10:x===1?Math.abs(line.left-line.right)<3:line.right<line.left-10,JSON.stringify(line));
      }
      const [top,bottom]=info.edges;
      assert.ok(y===0?top<bottom-10:y===1?Math.abs(top-bottom)<10:bottom<top-10,JSON.stringify(info));
      if(positions.length)assert.ok(number(positions[0].height,1)(info.height));
      positions.push(info);
    }
    await d.save(prefix,1,0);passed('UI-T'+(345+y));
    if(y<2)await d.edit();
  }
}
function pageRows(){
  return [...document.querySelectorAll('.document-body .office-page[data-document-page]')].flatMap(page=>{
    const table=page.querySelector('table[data-word-table]');if(!table)return [];
    const rect=page.getBoundingClientRect(),end=rect.bottom-parseFloat(getComputedStyle(page).paddingBottom);
    return [{page:page.dataset.documentPage,space:end-table.getBoundingClientRect().bottom,
      rows:Array.from(table.rows,r=>({id:r.dataset.wordRow,repeated:r.hasAttribute('data-word-repeated-header'),
        fragment:r.dataset.wordRowFragment,key:r.cells[0].textContent.trim(),cells:r.cells.length,height:r.getBoundingClientRect().height}))}];
  });
}
async function pages(context,d,label,count){
  const result=await context.evaluate('('+pageRows+')()');
  assert.ok(result.length>=2);
  const t=await d.table();
  if(count!==undefined){
    for(const [j,part] of result.entries()){
      assert.deepEqual(part.rows.filter(r=>r.repeated).map(r=>r.key),texts(t).slice(0,j===0?0:count).map(row=>row[0]));
      assert.ok(part.rows.length>count);
    }
    assert.deepEqual(result.flatMap(p=>p.rows.filter(r=>!r.repeated).map(r=>r.key)),texts(t).map(row=>row[0]));
  }
  d.note(label,{pages:result});
  return result;
}
export async function checkHeaders(context){
  const d=await launch(context,10);
  const {passed,shot}=context;
  const orig=await d.table(),p=await pages(context,d,'t334-original',1);
  await d.choose(7,0);await d.selectTable();
  await d.observe(action('重复标题行')+':disabled');await shot('t334-independent');
  const single=await d.command('t334-off','重复标题行',0,0);
  assert.equal(!!single.rows[0].repeatHeader,false);
  await pages(context,d,'t334-none',0);
  await d.drag(0,0,1,3,8);
  const dual=await d.run('t334-pair',()=>d.tool('重复标题行'));
  assert.deepEqual(dual.rows.filter(r=>r.repeatHeader).map(r=>r.id),dual.rows.slice(0,2).map(r=>r.id));
  assert.deepEqual(texts(dual),texts(orig));
  const display=await pages(context,d,'t334-two',2);
  const boundary=display[1].rows[2].key;
  const i=texts(dual).findIndex(r=>r[0]===boundary);
  assert.ok(i>4);
  await d.save('t334',i,0);
  await pages(context,d,'t334-restored',2);passed('UI-T334');
  await d.edit();await d.choose(i-1,0);await d.selectTable();
  const middle=await d.run('t322-page',()=>d.tool('下方插入行'));
  const blank=['','','',''];
  assert.deepEqual(texts(middle),[...texts(dual).slice(0,i),blank,...texts(dual).slice(i)]);
  assert.equal(middle.rows[i].cantSplit,dual.rows[i-1].cantSplit);
  assert.deepEqual(middle.rows[i].cells.map(c=>c.width),dual.rows[i-1].cells.map(c=>c.width));
  const mid=await pages(context,d,'t322-boundary',2);
  assert.ok(mid[1].rows[2].key===''||mid[0].rows.at(-1).key==='');
  await d.show(cell(middle,i,0),'t322-boundary');
  const bottom=await d.command('t322-bottom','下方插入行',-1,0);
  assert.deepEqual(texts(bottom),[...texts(middle),blank]);
  assert.equal(bottom.rows.at(-1).cantSplit,bottom.rows.at(-2).cantSplit);
  assert.deepEqual(bottom.rows.at(-1).cells.map(c=>c.width),bottom.rows.at(-2).cells.map(c=>c.width));
  const final=await pages(context,d,'t322-both',2);
  assert.equal(final.at(-1).rows.at(-1).key,'');assert.equal(final.at(-1).rows.at(-1).cells,4);
  await d.save('t322',-1,0);await pages(context,d,'t322-restored',2);passed('UI-T322');
}
export async function checkFlow(context){
  const d=await launch(context,10);
  const {evaluate,passed}=context;
  const base=await pages(context,d,'t335-source',1);
  const target=base[0].rows.at(-4).key;
  const original=await d.table(),r=texts(original).findIndex(v=>v[0]===target),initial=texts(original)[r][3];
  const extra='本班组需要补充检查记录。'.repeat(14);
  await d.choose(r,3,initial.length);
  const t=await d.run('t335-text',()=>d.typing(extra));
  assert.equal(texts(t)[r][3],initial+extra);
  const read=async(label,split)=>{
    const table=await d.table(),id=table.rows[r].id,selector='tr[data-word-row="'+id+'"]';
    const pagesNow=await pages(context,d,label);
    const pieces=pagesNow.flatMap(p=>p.rows.filter(i=>i.id===id).map(row=>({...row,page:p.page})));
    d.note(label+'-row',{target,id,pieces});
    assert.equal(pieces.length,split?2:1);
    assert.equal(pieces[0].page,pagesNow[split?0:1].page);
    assert.equal(pagesNow[1].rows[0].repeated,true);
    assert.equal(pagesNow[1].rows[1].id,id);
    if(split)assert.deepEqual(pieces.map(v=>v.fragment),['start','continuation']);
    const shown=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+'),tr=>tr.cells[3].textContent).join("")');
    assert.equal(shown.replaceAll('\u200b',''),initial+extra);
    const anchor=split?'tr[data-word-row-fragment=start]':selector;
    await d.show(anchor,label);
    return pagesNow[0].space;
  };
  const gap=await read('t335-blocked',false);
  const allowed=await d.command('t335-allow','允许行跨页',r,0);
  assert.equal(!!allowed.rows[r].cantSplit,false);
  const small=await read('t335-split',true);
  assert.ok(small+30<gap);
  await d.save('t335-allow',r,0);await read('t335-restored-split',true);
  await d.edit();
  const grouped=await d.command('t335-keep','允许行跨页',r,0);
  assert.equal(grouped.rows[r].cantSplit,true);
  assert.ok(number(gap,1)(await read('t335-restored-block',false)));
  await d.save('t335-keep',r,0);await read('t335-reloaded',false);passed('UI-T335');
}
const cmSelector=title=>ribbon+'.word-centimeters input[aria-label="'+title+'（厘米）"]';
async function sizeCase(context,id,index){
  const d=await launch(context,id,index);
  const {evaluate,shot,passed}=context;
  const {page,value}=properties(context,d);
  const suffix='-d'+id;
  const exact=id===32,n=exact?3:8;
  const active=async(r,c)=>{await d.choose(r,c);await d.selectTable()};
  const read=title=>evaluate(q(cmSelector(title))+'.value');
  const fill=async(label,title,v)=>{
    const selector=cmSelector(title)+':enabled';
    const saved=await read(title);
    return d.run(label+suffix,async()=>{
      await d.click(selector);
      if(v==='up')await d.press('ArrowUp','ArrowUp',38);
      else{
        await evaluate(q(selector)+'.select()');await d.typing(String(v));
        assert.equal(await read(title),String(v));
      }
      d.note(label+'-draft',{title,saved,next:await read(title)});
      await d.press('Enter','Enter',13);
    });
  };
  if(id===8){
    await active(7,0);await d.observe(action('重复标题行')+':disabled');await shot('t334-d8-disabled');
    const base=await d.command('t334-d8-off','重复标题行',0,0);
    assert.equal(!!base.rows[0].repeatHeader,false);
    await d.drag(0,0,1,3,8);
    const pair=await d.run('t334-d8-on',()=>d.tool('重复标题行'));
    assert.deepEqual(pair.rows.filter(r=>r.repeatHeader).map(r=>r.id),pair.rows.slice(0,2).map(r=>r.id));
    await d.save('t334-d8');passed('UI-T334');await d.edit();
  }
  await active(n,0);
  const base=await fill('t328-single','行高',1.22);
  const cm=v=>Number((v*2.54/72).toFixed(2));
  const expected=exact?'exact':'at-least';
  assert.equal(base.rows[n].heightRule,expected);assert.equal(cm(base.rows[n].height),1.22);
  await active(n,0);assert.equal(await read('行高'),'1.22');
  const step=await fill('t328-step','行高','up');
  assert.equal(cm(step.rows[n].height),1.23);
  await d.drag(n-1,0,n,0,2);
  assert.equal(await read('行高'),'');
  assert.equal(await evaluate(q(cmSelector('行高'))+'.placeholder'),'混合');await shot('t328-mixed'+suffix);
  const equal=await fill('t328-range','行高',1.81);
  assert.deepEqual(equal.rows.slice(-2).map(r=>[cm(r.height),r.heightRule]),[[1.81,expected],[1.81,expected]]);
  assert.deepEqual(equal.rows.slice(0,-2).map(r=>r.height),step.rows.slice(0,-2).map(r=>r.height));
  await active(n,0);await d.tool('表格属性');await page('行');
  assert.equal(await value('rule'),expected);assert.equal(await value('height'),'1.81');
  await shot('t328-rule'+suffix);await d.cancel();
  const resize=async(col,newWidth,label)=>{
    await active(n,col);const t=await d.table();
    const next=await fill(label,'列宽',newWidth);
    const widths=t.columnWidths.map(cm);widths[col]=newWidth;
    assert.deepEqual(next.columnWidths.map(cm),widths);
    await active(n,col);assert.equal(await read('列宽'),String(newWidth));return next;
  };
  await resize(0,3.21,'t329-first');
  const end=await resize(3,3.67,'t329-last');
  await d.drag(n,0,n,1,2);
  assert.equal(await read('列宽'),'');
  const band=await fill('t329-range','列宽',3.37);
  assert.deepEqual(band.columnWidths.map(cm),[3.37,3.37,cm(end.columnWidths[2]),3.67]);
  for(let i=0;i<2;i++){
    await active(n,0);assert.equal(await read('列宽'),'3.37');
    await active(n,3);assert.equal(await read('列宽'),'3.67');
  }
  assert.deepEqual(texts(band),texts(d.get(d.original)));
  await shot('t329-width'+suffix);await d.save('t328-329'+suffix,n,0);await d.edit();
  await active(n,1);assert.equal(await read('列宽'),'3.37');assert.equal(await read('行高'),'1.81');
  d.note('t328-t329-size',{height:equal.rows[n].height,rule:expected,initial:end.columnWidths,final:band.columnWidths});
  passed('UI-T328','UI-T329');
}
export const checkSizes=context=>sizeCase(context,32,1);
export const checkColumns=context=>sizeCase(context,8,0);
export async function checkPen(context){
  const d=await launch(context,31,1);
  const {passed,evaluate,until,shot}=context;
  const base=await d.table();
  const other=t=>t.rows.map((r,y)=>r.cells.map((c,x)=>Object.fromEntries(
    Object.entries(c.borders??{}).filter(([side])=>!(x===1&&(y===1&&side==='bottom'||y===2&&side==='top'))))));
  const edges=t=>[member(t,1,1).borders?.bottom,member(t,2,1).borders?.top];
  const clean=()=>until(()=>evaluate('!document.querySelector("[data-word-table-border-hit],[data-word-table-border-tool],.word-table-border-preview,.word-table-border-format-preview")'),'pen and hit areas cleared');
  const location=async()=>{
    const sel=cell(await d.table(),1,1);
    return evaluate('(()=>{const b='+q(sel)+'.closest("td,th").getBoundingClientRect();return [0.18,0.48,0.82].map(f=>({x:b.left+b.width*f,y:b.bottom-1}))})()');
  };
  const move=async(mode,label)=>{
    await d.observe('.document-body[data-word-table-border-tool="'+mode+'"]');
    const [start,mid,end]=await location();
    const preview='.word-table-border-preview[data-word-table-border-preview="'+mode+'"] > span';
    await d.pointer('mouseMoved',start,'none');await d.observe(preview);
    await d.pointer('mousePressed',start,'left',1);await d.pointer('mouseMoved',mid,'left',1);await d.pointer('mouseMoved',end,'left',1);
    const line=await evaluate(q(preview)+'.style.borderTop');
    d.note(label+'-stroke',{start,end,line});if(mode==='draw')assert.match(line,/dashed.*rgb\(19, 112, 153\)/);
    await shot(label+'-preview');await d.pointer('mouseReleased',end);
    await d.press('Escape','Escape',27);await clean();
  };
  const check=t=>{
    assert.deepEqual(texts(t),texts(base));assert.deepEqual(other(t),other(base));
    assert.deepEqual(t.rows.map(r=>r.cells.map(c=>[c.colSpan,c.verticalMerge])),base.rows.map(r=>r.cells.map(c=>[c.colSpan,c.verticalMerge])));
  };
  await d.choose(1,1);await d.selectTable();await d.tool('表格边框面板');await d.observe('.word-table-border-panel');
  await evaluate('('+function(){
    const panel=document.querySelector('.word-table-border-panel');
    for(const [sel,v] of [['select','dashed'],['input[type=number]','1.5'],['input[type=color]','#137099']]){
      const el=panel.querySelector(sel);el.value=v;el.dispatchEvent(new Event('input',{bubbles:true}));
    }
  }+')()');
  await shot('t359-options');
  await d.click('.word-table-border-panel [aria-label=使用此线型绘制边框]');
  const ink=await d.run('t359',()=>move('draw','t359'));
  check(ink);assert.ok(edges(ink).every(e=>e?.style==='dashed'&&e.size===1.5&&e.color.toLowerCase()==='#137099'));
  await d.save('t359',1,1);await d.edit();
  await d.choose(1,1);await d.selectTable();await d.tool('绘制边框');
  const [point]=await location();await d.pointer('mouseMoved',point,'none');await d.observe('.word-table-border-preview');
  await d.tool('擦除边框');await d.observe('[data-word-table-border-tool=erase]');
  assert.equal(await evaluate('!!document.querySelector("[data-word-table-border-hit],.word-table-border-preview")'),false);
  passed('UI-T359');
  const removed=await d.run('t360',()=>move('erase','t360'));
  check(removed);assert.ok(edges(removed).every(e=>e?.style==='nil'));
  const body=d.original.blocks.find(p=>p.type==='paragraph'&&p.text?.length>5);
  await d.clickGlyph(para(body),2);
  const selected=await d.select(para(body),para(body),0,4);assert.equal(selected,body.text.slice(0,4));
  await clean();await shot('t360-body');
  d.note('t360-result',{selection:selected,edges:edges(removed),unchanged:fingerprint(other(removed))});
  await d.save('t360',1,1);passed('UI-T360');
}
const choices=[
  ['outside','外侧框线'],['inside','内部框线'],['top','上框线'],['right','右框线'],['bottom','下框线'],['left','左框线'],
  ['all','所有框线'],['none','无框线'],
];
const sides=[['top',-1,0,'bottom'],['right',0,1,'left'],['bottom',1,0,'top'],['left',0,-1,'right']];
const edgeKey=(r,c,k)=>r+':'+c+':'+k;
function expectedSides(preset){
  const set=new Set();
  for(let y=0;y<2;y++)for(let x=0;x<2;x++)for(const [side,dy,dx,opposite] of sides){
    const r=y+dy,c=x+dx,inside=r>=0&&r<2&&c>=0&&c<2;
    if(preset==='all'||preset==='none'||preset===(inside?'inside':'outside')||(!inside&&preset===side)){
      set.add(edgeKey(y,x,side));if(r>=0&&c>=0)set.add(edgeKey(r,c,opposite));
    }
  }
  return set;
}
export async function checkStyleBorder(context){
  const d=await launch(context,113);
  const {evaluate,passed,shot}=context;
  const btn=name=>ribbon+buttons(name)+':enabled';
  const pen=async(name,label)=>{await d.click(btn(name));await d.click(item(label))};
  const grid=async()=>{await d.click(tab('view'));await clickWordRibbon(context,buttons('表格网格线'));await d.idle()};
  const enabled=()=>evaluate('!!document.querySelector("[data-word-table-gridlines]")');
  const matrix=()=>evaluate('('+function(){
    const t=document.querySelector('table[data-word-table]');
    return Array.from(t.rows,r=>Array.from(r.cells,c=>{
      const css=getComputedStyle(c);
      return Object.fromEntries(['Top','Right','Bottom','Left'].map(k=>[k.toLowerCase(),[css['border'+k+'Style'],css['border'+k+'Color']]]));
    }));
  }+')()');
  const base=await matrix();
  assert.deepEqual(base[0][0].right,base[0][1].left);assert.equal(base[0][0].right[0],'double');
  if(!await enabled())await grid();
  await shot('t358-guides');await grid();assert.equal(await enabled(),false);assert.deepEqual(await matrix(),base);
  for(const [i,[preset,label]] of choices.entries()){
    const key='t358-'+preset;
    const orig=await d.table(),s=await d.status();
    await d.drag(0,0,1,1,4);await d.click(tab('table-style'));
    const width=[3,1.5,2.25,2.25,2.25,2.25,3,1.5][i];
    if(!i)await pen('框线宽度','0.5 磅');
    await pen('框线线型','双线');await pen('框线宽度',width+' 磅');
    await d.click(btn('框线颜色'));await d.click('.word-font-palette[role=dialog] '+buttons('#FF0000'));
    const ink=await evaluate('['+['框线线型','框线宽度','框线颜色'].map(title=>q(btn(title))).join(',')+'].map(b=>[b.dataset.wordPenStyle,b.dataset.wordPenWidth,b.dataset.wordPenColor,b.textContent,b.querySelector("span")&&getComputedStyle(b.querySelector("span")).borderTop])');
    if(!i){
      assert.equal(ink[0][0],'double');assert.equal(ink[1][1],'3');assert.equal(ink[2][2].toUpperCase(),'#FF0000');
      assert.match(ink[0][4],/double.*rgb\(255, 0, 0\)/);
      d.note('t357-ink',{ink});await shot('t357-pen');
    }
    assert.deepEqual(await d.status(),s);
    await d.click(btn('边框选项'));if(!i)await shot('t358-options');
    const current=await d.run(key,()=>d.click(item(label)));
    const target=expectedSides(preset),css=await matrix();
    d.note(key+'-edges',{preset,sides:[...target],css,ink});
    assert.deepEqual(texts(current),texts(orig));
    for(const [r,row] of current.rows.entries())for(const [c,td] of row.cells.entries())for(const [side] of sides){
      const direct=td.borders?.[side];
      if(!target.has(edgeKey(r,c,side))){
        assert.deepEqual(direct,member(orig,r,c).borders?.[side]);continue;
      }
      if(preset==='none'){
        assert.equal(direct?.style,'nil');
        assert.ok(['none','hidden'].includes(css[r][c][side][0]));
      }else{
        assert.equal(direct?.style,'double');assert.equal(direct?.size,width);assert.equal(direct?.color?.toUpperCase(),'#FF0000');
        assert.deepEqual(css[r][c][side],['double','rgb(255, 0, 0)']);
      }
    }
    await d.save(key,1,1);
    assert.deepEqual(await matrix(),css);
    if(i===0)passed('UI-T357');
    if(i<choices.length-1)await d.edit();
  }
  await d.edit();await d.choose(2,2);await d.click(tab('table-style'));
  await pen('框线线型','双线');await pen('框线宽度','1.5 磅');
  await d.click(btn('边框选项'));await d.run('t358-first',()=>d.click(item('上框线')));
  await d.choose(2,0);await d.click(tab('table-style'));
  const repeated=await d.run('t358-main',()=>d.click(btn('边框')));
  assert.equal(member(repeated,2,0).borders?.top?.style,'double');
  assert.deepEqual(member(repeated,2,0).borders.top,member(repeated,1,0).borders.bottom);
  await d.save('t358-main',2,0);passed('UI-T358');
}
export async function checkFit(context){
  const d=await launch(context,32);
  const {evaluate,passed}=context;
  const original=await d.table();
  const sizing=async(label,mode,type)=>{
    await d.choose(0,0);await d.selectTable();await d.tool('自动调整');
    const t=await d.run(label,()=>d.click(item(mode)));
    assert.equal(t.width.type,type);
    assert.deepEqual(texts(t),texts(original));
    const widths=t.rows[0].cells.map(c=>c.width);
    assert.ok(widths.every(w=>w.type===type),JSON.stringify(widths));
    if(type==='percent')assert.ok(number(100)(widths.reduce((n,c)=>n+c.value,0)));
    if(type==='points')assert.ok(number(t.width.value,.2)(t.columnWidths.reduce((sum,v)=>sum+v,0)));
    const fragments=await evaluate('('+function(id){
      return Array.from(document.querySelectorAll('table[data-word-table]')).filter(t=>t.dataset.wordTable===id).map(t=>({
        width:t.getBoundingClientRect().width,page:t.closest('.office-page').dataset.documentPage,
        columns:Array.from(t.rows[0].cells,c=>c.getBoundingClientRect().width),
        repeated:t.rows[0].hasAttribute('data-word-repeated-header'),
        entries:Array.from(t.querySelectorAll('p[data-paragraph]'),p=>p.textContent).filter(v=>/^Reading \d{2}:/u.test(v)),
      }));
    }+')('+JSON.stringify(t.id)+')');
    d.note(label+'-sizes',{mode,widths,width:t.width,fragments});
    assert.ok(fragments.length>1);assert.equal(fragments[1].repeated,true);
    assert.ok(fragments.every(p=>p.columns.every((v,j)=>Math.abs(v-fragments[0].columns[j])<1)));
    assert.equal(fragments.flatMap(f=>f.entries).length,12);
    await d.save(label,2,0);await d.edit();
  };
  await sizing('t336-contents','根据内容调整','auto');
  await sizing('t336-window','根据窗口调整','percent');
  await sizing('t336-fixed','固定列宽','points');
  passed('UI-T336');
}
export async function checkMeta(context){
  const d=await launch(context,31,1);
  const {evaluate,shot,passed}=context;
  const status=async(label,expected)=>{
    const flags=await evaluate('['+['合并单元格','拆分单元格','平均分布行','平均分布列'].map(n=>q(action(n))).join(',')+'].map(c=>!c.disabled)');
    flags.push(...await evaluate('Array.from(document.querySelectorAll(".document-ribbon:not([hidden]) .word-centimeters input"),e=>!e.disabled)'));
    d.note('t320-d31-'+label,{flags,selected:await d.selected()});await shot('t320-d31-'+label);
    assert.deepEqual(flags,expected.split('').map(x=>x==='1'));
  };
  const first=await d.choose(0,0);await hover(context,d,first);
  await d.click('.word-table-handles:not([hidden]) [data-word-table-handle=move]');await d.selectTable();
  await status('whole','101111');
  for(const [title,label,expected] of [['行','row','100111'],['列','column','101011']]){
    await d.choose(2,0);await d.selectTable();await d.tool('选择');await d.click(item(title));await d.selectTable();
    await status(label,expected);
  }
  await d.drag(1,0,2,1,4);await status('rectangle','101111');
  await d.choose(1,0);await d.selectTable();await d.tool('表格属性');
  const {page,value}=properties(context,d);await page('替代文字');
  const caption='水库工单',description='按任务记录测量结果和责任班组';
  await d.fill('caption',caption);await d.fill('description',description);await shot('t344-draft');
  const t=await d.run('t344-alt',()=>d.submit());
  assert.equal(t.caption,caption);assert.equal(t.description,description);
  const untouched=appearance(d.get(d.original));assert.deepEqual(appearance(t),{...untouched,caption,description});
  await d.save('t344');await d.edit();
  await d.choose(1,0);await d.selectTable();await d.tool('表格属性');await page('替代文字');
  assert.equal(await value('caption'),caption);assert.equal(await value('description'),description);
  await shot('t344-reloaded');await d.cancel();passed('UI-T344');
  const joined=await merge(d,'t338-merge',1,0,1,1);
  await d.drag(0,1,2,2);await status('partial','000000');passed('UI-T320');
  await d.choose(2,0);await d.selectTable();await d.observe(action('平均分布列')+':disabled');
  await d.drag(0,0,3,2,11);
  const distributed=await d.run('t338',()=>d.tool('平均分布列'));
  assert.deepEqual(texts(distributed),texts(joined));
  assert.equal(member(distributed,1,0).colSpan,2);
  const sum=t=>t.columnWidths.reduce((s,v)=>s+Math.round(v*20),0);
  const widths=distributed.columnWidths.map(v=>Math.round(v*20));
  assert.equal(sum(distributed),sum(joined));assert.ok(Math.max(...widths)-Math.min(...widths)<=1);
  assert.equal(Math.round(member(distributed,1,0).width.value*20),widths[0]+widths[1]);
  d.note('t338-rounding',{before:joined.columnWidths,after:distributed.columnWidths,total:sum(distributed),widths});
  await d.save('t338');passed('UI-T338');
}
export async function checkShift(context){
  const d=await launch(context,31,1);
  const {evaluate,passed,shot}=context;
  const base=await d.table();
  const open=async mode=>{
    await d.choose(1,1);await d.selectTable();await d.tool('插删单元格');await d.observe(d.modal);
    await d.fill('direction',mode);
  };
  for(const mode of ['insertRight','insertDown','deleteUp','deleteLeft']){
    const original=await d.table(),expected=texts(original);
    const widths=original.columnWidths.slice();
    await open(mode);await shot('t327-'+mode);
    if(mode==='insertRight')expected.forEach((row,i)=>row.splice(i===1?1:row.length,0,''));
    if(mode==='insertDown')expected.push(expected[0].map((_,c)=>c===1?expected.at(-1)[1]:''));
    if(mode==='insertDown'){
      for(let i=expected.length-2;i>1;i--)expected[i][1]=expected[i-1][1];
      expected[1][1]='';
    }
    if(mode==='deleteUp'){
      for(let i=1;i<expected.length-1;i++)expected[i][1]=expected[i+1][1];
      expected.at(-1)[1]='';
    }
    if(mode==='deleteLeft'){expected[1].splice(1,1);expected[1].push('')}
    const changed=await d.run('t327-'+mode,()=>d.submit());
    assert.deepEqual(texts(changed),expected);
    const total=cols=>cols.reduce((sum,v)=>sum+Math.round(v*20),0);
    assert.equal(total(changed.columnWidths),total(widths));
    assert.equal(changed.columnWidths.length,expected[0].length);
    assert.ok(changed.rows.every(r=>r.cells.every((c,i)=>c.width?.value===changed.columnWidths[i])));
    if(mode!=='insertRight')assert.deepEqual(changed.columnWidths,widths);
  }
  await d.save('t327',1,0);await d.edit();
  const result=await d.table();
  assert.deepEqual(texts(result).slice(0,4).map(row=>row.slice(0,3)),texts(base));
  await merge(d,'t327-merge',1,0,1,1);
  const after=await d.status();
  await open('deleteLeft');
  assert.ok(await evaluate(q(d.modal+' button[type=submit]')+'.disabled'));
  assert.match(await evaluate(q(d.modal)+'.textContent'),/合并或缺失单元格/);
  await shot('t327-invalid');await d.cancel();
  assert.deepEqual(await d.status(),after);passed('UI-T327');
}
export async function checkTransform(context){
  const d=await launch(context,31,1);
  const {evaluate,shot,passed}=context;
  const orig=await d.table(),source=texts(orig);
  await d.choose(1,0);await d.selectTable();await d.tool('行列互换');await d.observe(d.modal);
  await shot('t333-preview');
  const changed=await d.run('t333',()=>d.submit());
  const target=source[0].map((_,i)=>source.map(row=>row[i]));
  assert.deepEqual(texts(changed),target);
  assert.deepEqual(changed.columnWidths,[106,106,106,106]);
  assert.ok(changed.rows.every(row=>row.height===undefined));
  const bounds=await tableBounds(context,cell(changed,0,0));
  d.note('t333-metrics',{before:orig.columnWidths,after:changed.columnWidths,heights:changed.rows.map(r=>r.height),bounds});
  await d.save('t333');await d.edit();await merge(d,'t333-mixed',1,0,1,1);await d.choose(1,0);await d.selectTable();
  const disabled=action('行列互换')+':disabled';
  await d.observe(disabled);
  assert.match(await evaluate(q(disabled)+'.getAttribute("aria-description")'),/合并或不规则/);
  await shot('t333-disabled');
  await d.save('t333-merged');passed('UI-T333');
}
async function formValues(context,values){
  await context.evaluate('('+function(entries){
    const form=document.querySelector('.form-popover form');
    const fields=[...form.querySelectorAll('input,select,textarea')];
    for(const [i,value] of Object.entries(entries)){
      const el=fields[Number(i)];
      el.value=value;
      el.dispatchEvent(new Event('input',{bubbles:true}));
      el.dispatchEvent(new Event('change',{bubbles:true}));
    }
  }+')('+JSON.stringify(values)+')');
}
export async function checkSort(context){
  const d=await launch(context,31,1);
  const {shot,passed}=context;
  const orig=await d.table(),[head,first,second,last]=texts(orig);
  for(const order of ['ascending','descending']){
    await d.choose(1,0);await d.selectTable();await d.tool('按列排序');await d.observe(splitSubmit);
    await formValues(context,{0:1,1:order,2:'text',3:'first'});
    await shot('t351-'+order);
    const sorted=await d.run('t351-'+order,()=>d.click(splitSubmit));
    assert.deepEqual(texts(sorted),[head,...order==='ascending'?[second,first,last]:[last,first,second]]);
  }
  await d.save('t351');passed('UI-T351');await d.edit();
  const added=await d.command('t352-empty','上方插入行',2,0);
  const snapshot=await d.word(),index=snapshot.blocks.indexOf(d.get(snapshot));
  for(const mode of ['paragraph','tab']){
    await d.choose(1,0);await d.selectTable();await d.tool('表格转换成文本');await d.observe(splitSubmit);
    await formValues(context,{0:mode});await shot('t352-'+mode);
    const expected=mode==='paragraph'?texts(added).flat():texts(added).map(row=>row.join('\t'));
    const check=w=>{
      assert.equal(tables(w).length,1);
      assert.deepEqual(w.blocks.slice(index,index+expected.length).map(p=>p.text),expected);
    };
    await d.run('t352-'+mode,()=>d.click(splitSubmit));
    const current=await d.word();check(current);
    await d.show(para(current.blocks[index]),'t352-'+mode+'-text');
    if(mode==='paragraph')await d.reset(snapshot);
    else {await d.save('t352');check(await d.word())}
  }
  passed('UI-T352');
}
const stepButton=(d,title)=>d.modal+' [role=tabpanel]:not([hidden]) '+buttons(title);
export async function checkRowProps(context){
  const d=await launch(context,10);
  const {passed,shot}=context;
  const {value,page}=properties(context,d);
  const orig=await d.table();
  const step=title=>d.click(stepButton(d,title));
  await d.choose(0,0);await d.selectTable();await d.tool('表格属性');await page('行');
  await d.observe(stepButton(d,'上一行')+':disabled');
  await step('下一行');await d.fill('specified-1',true);await d.fill('height-1',1.91);
  await d.fill('rule-1','exact');await d.fill('split-1',true);await d.fill('header-1',true);
  await shot('t341-second');
  await step('下一行');
  assert.equal(await value('specified-2','checked'),false);
  assert.equal(await value('split-2','checked'),false);
  assert.equal(await value('header-2','checked'),false);
  await d.fill('specified-2',true);await d.fill('height-2',1.27);
  assert.equal(await value('rule-2'),'at-least');await shot('t341-third');
  await step('上一行');assert.equal(await value('height-1'),'1.91');
  assert.equal(await value('rule-1'),'exact');assert.equal(await value('header-1','checked'),true);
  assert.deepEqual(appearance(await d.table()),appearance(orig));
  const t=await d.run('t341',()=>d.submit());
  assert.ok(number(1.91*72/2.54)(t.rows[1].height));assert.ok(number(1.27*72/2.54)(t.rows[2].height));
  assert.equal(t.rows[1].repeatHeader,true);assert.equal(t.rows[1].heightRule,'exact');assert.equal(!!t.rows[1].cantSplit,false);
  assert.equal(!!t.rows[2].repeatHeader,false);assert.equal(t.rows[2].heightRule,'at-least');assert.equal(t.rows[2].cantSplit,true);
  assert.deepEqual(appearance(t).rows.slice(3),appearance(orig).rows.slice(3));
  await d.save('t341');await pages(context,d,'t341-header',2);passed('UI-T341');
}
export async function checkLayout(context){
  const d=await launch(context,32,1);
  const {passed,shot,evaluate}=context;
  const {value,page}=properties(context,d);
  const step=title=>d.click(stepButton(d,title));
  const orig=await d.table();
  await d.drag(1,0,1,1,2);
  assert.equal(await evaluate(q(cmSelector('列宽'))+'.placeholder'),'混合');await shot('t342-mixed');
  await d.choose(0,0);await d.selectTable();await d.tool('表格属性');await page('列');
  await d.observe(stepButton(d,'上一列')+':disabled');
  const first=await value('column');
  await d.fill('columnUnit','percent');assert.ok(number(100*90/415,.02)(Number(await value('column'))));
  await d.fill('columnUnit','cm');assert.equal(await value('column'),first);
  await step('下一列');await step('下一列');await step('下一列');
  await d.observe(stepButton(d,'下一列')+':disabled');await d.fill('column3Unit','percent');await d.fill('column3','20');await shot('t342-last');
  await step('上一列');await step('下一列');assert.equal(await value('column3'),'20');
  const sized=await d.run('t342-percent',()=>d.submit());
  assert.ok(number(83,.05)(sized.columnWidths[3]));
  await d.choose(1,3);await d.selectTable();
  assert.ok(number(83*2.54/72,.01)(Number(await evaluate(q(cmSelector('列宽'))+'.value'))));
  await d.tool('自动调整');
  const windowed=await d.run('t342-window',()=>d.click(item('根据窗口调整')));
  assert.equal(windowed.width.type,'percent');assert.equal(member(windowed,1,3).width.value,20);
  await d.save('t342');passed('UI-T342');await d.edit();
  await d.choose(2,0);await d.selectTable();await d.observe(action('平均分布行')+':disabled');
  await d.tool('表格属性');await page('行');await d.fill('rule','at-least');await d.fill('height','2.3');
  const tall=await d.run('t337-min',()=>d.submit());
  await d.drag(1,0,3,3,12);await shot('t337-three');
  const uniform=await d.run('t337',()=>d.tool('平均分布行'));
  assert.equal(uniform.rows[0].height,orig.rows[0].height);
  const sizes=uniform.rows.slice(1).map(r=>r.height);assert.equal(new Set(sizes).size,1);
  assert.ok(uniform.rows.slice(1).every(r=>r.heightRule==='at-least'));
  const heights=await evaluate('Array.from('+q(cell(uniform,1,0))+'.closest("table").rows,r=>r.getBoundingClientRect().height)');
  d.note('t337-heights',{heights,minimum:sizes,prior:tall.rows.map(r=>r.height)});
  assert.ok(heights.slice(1).every(h=>h>=sizes[0]*4/3-1));
  await d.save('t337');passed('UI-T337');await d.edit();
  const head=await d.command('t332-header','重复标题行',0,0);
  const original=await d.word();
  const verify=(w,byRow)=>{
    const [,left,right]=tables(w);
    const between=w.blocks[w.blocks.indexOf(left)+1];assert.equal(between.type,'paragraph');assert.equal(between.text,'');
    assert.equal(w.blocks[w.blocks.indexOf(left)+2],right);
    assert.deepEqual(left.borders,head.borders);assert.deepEqual(right.borders,head.borders);
    assert.equal(left.rows[0].repeatHeader,true);assert.equal(!!right.rows[0].repeatHeader,!byRow);
    if(byRow)assert.deepEqual([...texts(left),...texts(right)],texts(head));
    else assert.deepEqual(texts(left).map((r,j)=>[...r,...texts(right)[j]]),texts(head));
  };
  await merge(d,'t332-cross',1,0,2,0);
  await d.choose(2,1);await d.selectTable();
  await d.observe(action('拆分表格')+':disabled');await d.observe(action('按列拆表')+':disabled');
  await shot('t332-disabled');await d.reset(original);
  for(const [cmd,byRow] of [['拆分表格',true],['按列拆表',false]]){
    const key=byRow?'t332-row':'t332-column';
    await d.command(key,cmd,2,2);
    const w=await d.word();verify(w,byRow);await d.show(cell(tables(w)[2],0,0),key);
    if(byRow)await d.reset(original);else{await d.save('t332');verify(await d.word(),false)}
  }
  passed('UI-T332');
}

export async function checkDirection(context){
  const d=await launch(context,31,1);
  const {evaluate,shot,passed}=context;
  const select=ribbon+'select[aria-label=单元格文字方向]';
  const orig=await d.table(),neighbor=member(orig,0,2);
  let source=texts(orig)[0][1];
  for(const [direction,mode,input] of [['tbRlV','vertical-rl','竖'],['lrTb','horizontal-tb','横']]){
    const key='t348-'+direction,p=await d.choose(0,1,2);
    await d.selectTable();await d.observe(select);
    await d.run(key,()=>evaluate('(()=>{const s='+q(select)+';s.value="'+direction+'";s.dispatchEvent(new Event("change",{bubbles:true}))})()'));
    await d.choose(0,1,2);await d.selectTable();assert.equal(await evaluate(q(select)+'.value'),direction);
    await d.choose(0,1,2);const cursor=await d.cursor();
    assert.equal(cursor.id,member(orig,0,1).blocks[0].id);assert.ok(cursor.offset>0);
    assert.equal(await d.select(p,p,1,4),source.slice(1,4));
    const layout=await evaluate('(()=>{const p='+q(p)+',r=getSelection().getRangeAt(0).getBoundingClientRect();return {width:r.width,height:r.height,mode:getComputedStyle(p).writingMode}})()');
    d.note(key+'-layout',{cursor,layout});
    assert.equal(layout.mode,mode);
    assert.equal(layout.height>layout.width,direction==='tbRlV');
    await shot(key+'-selection');
    const changed=await d.run(key+'-type',()=>d.typing(input));
    source=source.slice(0,1)+input+source.slice(4);
    assert.equal(texts(changed)[0][1],source);
    assert.deepEqual(member(changed,0,2),neighbor);
    await d.save(key);await d.edit();
  }
  passed('UI-T348');
  const style=async()=>{await d.choose(0,0);await d.click(tab('table-style'))};
  await style();await d.tool('斜线表头');
  const direct=await d.run('t361-down',()=>d.click(item('左上至右下')));
  assert.ok(member(direct,0,0).borders.diagonalDown);
  await style();await d.tool('编辑斜线表头');await d.observe('.word-diagonal-header-preview');
  await d.fill('direction','diagonalUp');await d.fill('top','季度');await d.fill('bottom','设备');
  await d.fill('height',2.6);await d.fill('width',5.7);
  const preview=await evaluate('Array.from(document.querySelectorAll(".word-diagonal-header-preview span"),s=>s.textContent)');
  assert.deepEqual(preview,['季度','设备']);await shot('t361-preview');
  const header=await d.run('t361-edit',()=>d.submit()),head=member(header,0,0);
  assert.ok(head.borders.diagonalUp&&!head.borders.diagonalDown);
  assert.equal(texts(header)[0][0],'季度\n设备');
  assert.ok(number(5.7*72/2.54)(header.columnWidths[0]));
  assert.deepEqual(head.blocks.map(p=>p.paragraphFormat.alignment),['left','right']);
  const geometry=await evaluate('(()=>{const p='+q(cell(header,0,0))+',c=p.closest("td"),box=c.getBoundingClientRect();return {paint:getComputedStyle(c).backgroundImage,width:box.width,height:box.height,labels:Array.from(c.querySelectorAll("p"),node=>{const range=new Range();range.selectNodeContents(node);const b=range.getBoundingClientRect();return {left:b.left-box.left,top:b.top-box.top,bottom:b.bottom-box.top,right:b.right-box.left}})}})()');
  d.note('t361-geometry',{geometry});
  assert.match(geometry.paint,/gradient/);
  const [top,bottom]=geometry.labels;
  assert.ok(top.right<bottom.left&&top.bottom<=bottom.top+1&&bottom.right<=geometry.width&&bottom.bottom<=geometry.height);
  await d.save('t361');passed('UI-T361');
}
export async function checkFormula(context){
  const d=await launch(context,47);
  const {evaluate,shot,passed}=context;
  assert.equal(tables(d.original).length,0);
  const source=[['编号','金额','换算'],['甲','12','9'],['乙','',''],['丙','18','25'],['合计','','']];
  await d.clip.write({'text/plain':source.map(row=>row.join('\t')).join('\n')});
  const start=d.original.blocks.find(p=>p.type==='paragraph' && p.text);
  await d.clickGlyph(para(start),1);await d.click(tab('home'));
  const pasted=await d.run('t349-insert',()=>d.tool('粘贴为表格'));
  assert.deepEqual(texts(pasted),source);
  const get=async(c,result)=>{
    const w=await d.word(),t=d.get(w);
    const field=w.fields.find(f=>f.paragraphId===member(t,4,c).blocks[0].id && f.instruction.startsWith('='));
    assert.equal(field?.result,result);
    assert.equal(texts(t)[4][c],result);
    assert.equal(await evaluate(q(cell(t,4,c))+'.textContent'),result);
    d.note('t34-field',{instruction:field.instruction,result});return field;
  };
  const show=async()=>{
    await d.choose(4,1);await d.selectTable();await d.tool('表格公式');await d.observe(splitSubmit);
    assert.equal(await evaluate(q(pop+'input')+'.value'),'=SUM(ABOVE)');
  };
  await show();
  const preview=()=>evaluate(q(pop+'output')+'.textContent');
  assert.match(await preview(),/B1:B4 → B5.*30/);
  await formValues(context,{2:'AVERAGE'});
  assert.equal(await evaluate(q(pop+'input')+'.value'),'=AVERAGE(ABOVE)');
  assert.match(await preview(),/B1:B4 → B5.*15/);
  await formValues(context,{1:'0.00',2:'SUM'});
  assert.match(await preview(),/B1:B4 → B5.*30\.00/);assert.match(await preview(),/数值 2，跳过空白 1、文本 1/);
  await shot('t349-function');
  await d.run('t349-format',()=>d.click(splitSubmit));await get(1,'30.00');
  await d.save('t349-format',4,1);await get(1,'30.00');await d.edit();
  const num=await d.choose(1,1);assert.equal(await d.select(num,num,0,2),'12');
  await d.run('t349-source',()=>d.typing('20'));
  const before=texts(await d.table())[4][1];
  d.note('t349-current',{before});
  if(before==='30.00'){
    const current=await get(1,'30.00');
    await d.choose(4,1);await d.click(tab('reference'));await d.tool('更新选定域');
    await d.observe(splitSubmit);await formValues(context,{0:current.id});
    assert.match(await evaluate(q(pop+'select')+'.selectedOptions[0].textContent'),/SUM\(ABOVE\)/);
    await shot('t349-refresh');await d.run('t349-update',()=>d.click(splitSubmit));
  }
  await get(1,'38.00');
  await d.choose(4,1);await d.selectTable();await d.tool('快速计算');
  await d.run('t349-currency',()=>d.click(item('人民币大写 (ABOVE)')));
  await get(1,'叁拾捌元整');
  await d.save('t349-currency',4,1);assert.match((await get(1,'叁拾捌元整')).instruction,/DBNUM2/);
  passed('UI-T349');await d.edit();
  const basis=await d.word();
  const unchanged=async()=>assert.deepEqual(texts(await d.table()).slice(0,4),texts(d.get(basis)).slice(0,4));
  const previewRange=async occupied=>{
    await d.drag(1,2,3,2,3);
    const history=await d.status();
    await d.tool('快速计算');
    const label=name=>item(name+' (C2:C4)');
    await d.observe(label('求和'));
    const peek=async(name,result)=>{
      const button=label(name);
      const detail=await evaluate('(()=>{const e='+q(button)+';return {text:e.textContent,disabled:e.disabled}})()');
      d.note('t350-'+name,{occupied,detail});
      assert.ok(detail.text.includes(result+' · '+(occupied?'仅预览':'→ C5')));
      assert.equal(detail.disabled,occupied);
    };
    await peek('求和','34');await peek('平均值','17');
    assert.deepEqual(await d.status(),history);await unchanged();
    return label;
  };
  for(const [op,result,suffix] of [['求和','34','sum'],['平均值','17','average']]){
    const label=await previewRange(false);
    await shot('t350-'+suffix);
    await d.run('t350-'+suffix,()=>d.click(label(op)));
    assert.ok((await get(2,result)).instruction.includes('C2:C4'));
    await unchanged();
    if(op==='求和')await d.reset(basis);
  }
  await d.save('t350',4,2);await get(2,'17');await d.edit();
  await previewRange(true);await shot('t350-occupied');await d.press('Escape','Escape',27);
  await unchanged();await get(2,'17');
  await d.drag(0,2,4,2,5);
  const history=await d.status();await d.tool('快速计算');
  const total=item('求和 (C1:C5)');
  await d.observe(total+':disabled');
  const summary=await evaluate(q(total)+'.textContent');
  assert.ok(summary.includes('51 · 仅预览'));d.note('t350-whole',{summary});
  await shot('t350-whole');await d.press('Escape','Escape',27);
  await unchanged();await get(2,'17');assert.deepEqual(await d.status(),history);
  passed('UI-T350');
}
export async function checkFloating(context){
  const d=await launch(context,107);
  const {evaluate,shot,mousePoint,until,passed}=context;
  const {value}=properties(context,d);
  const initial=await d.table(),body=d.original.blocks.find(p=>p.text?.startsWith('Take the new reading'));
  const p=cell(initial,0,0),anchor=para(body),grip='.word-table-handles:not([hidden]) [data-word-table-handle=move]:not([hidden])';
  const target=buttons('表格定位'),child=d.modal+'[aria-label="表格定位"]';
  const open=async()=>{await d.choose(0,0);await d.selectTable();await d.tool('表格属性');await d.observe(d.modal)};
  const place=async()=>evaluate('('+function(p){
    const t=p.closest('table'),box=t.getBoundingClientRect(),sheet=t.closest('.office-page'),page=sheet.getBoundingClientRect(),s=sheet.offsetWidth*.75/page.width;
    return {floating:t.hasAttribute('data-word-floating-table'),wrap:t.dataset.wordWrap,x:(box.left-page.left)*s,y:(box.top-page.top)*s};
  }+')('+q(p)+')');
  const pt=cm=>Math.round(cm*72/2.54*20)/20;
  await open();assert.equal(await value('floating','checked'),true);
  await d.fill('alignment','center');assert.equal(await value('indent','disabled'),true);
  await d.fill('alignment','left');await d.fill('indent',.25);
  await d.fill('widthType','percent');await d.fill('tableWidth',90);
  await d.fill('floating',false);await d.observe(d.modal+' '+target+':disabled');
  await d.fill('floating',true);await d.click(d.modal+' '+target);
  await d.observe(child);
  for(const [k,v] of Object.entries({xBase:'page',yBase:'page',x:3.5,y:4,gapleft:.2,gapright:.3,gaptop:.1,gapbottom:.4}))await d.fill(k,v);
  await shot('t340-anchor');await d.click(child+' button[type=submit]');
  const positioned=await d.run('t340-properties',()=>d.submit());
  const f=positioned.floatingPosition;
  assert.deepEqual(f.horizontal,{anchor:'page',offset:pt(3.5)});
  assert.deepEqual(f.vertical,{anchor:'page',offset:pt(4)});
  assert.deepEqual(f.distances,{left:pt(.2),right:pt(.3),top:pt(.1),bottom:pt(.4)});
  assert.equal(positioned.width.type,'percent');assert.equal(positioned.width.value,90);
  assert.equal(positioned.indent,pt(.25));
  const pos=await place();d.note('t340-position',{f,pos});
  assert.equal(pos.wrap,'square');assert.ok(number(pt(3.5),1)(pos.x)&&number(pt(4),1)(pos.y));
  await d.save('t340-float');await d.edit();
  const start=async()=>{
    await d.show(p);await d.pointer('mouseMoved',await mousePoint(p),'none');await d.observe(grip);
    const from=await mousePoint(grip);await d.pointer('mouseMoved',from,'none');return from;
  };
  const from=await start();
  await d.observe('.workbench-hint[role=tooltip]');
  const hint=await evaluate(q('.workbench-hint[role=tooltip]')+'.textContent');
  assert.match(hint,/Shift.*行内/);await shot('t340-hint');
  const to={x:from.x+28,y:from.y+24};
  await d.pointer('mousePressed',from,'left',1);await d.pointer('mouseMoved',to,'left',1);
  await d.observe('.word-table-drag-preview[data-word-floating-table-drop]');await shot('t340-normal');
  const dragged=await d.run('t340-normal',()=>d.pointer('mouseReleased',to));
  assert.ok(dragged.floatingPosition);assert.deepEqual(dragged.floatingPosition.distances,f.distances);
  const actual=await place();assert.ok(actual.x>pos.x&&actual.y>pos.y);
  const drop=async()=>{
    const a=await start();
    const b=await evaluate('(()=>{const e='+q(anchor)+',r=e.getBoundingClientRect();return {x:r.right-11,y:r.top+9}})()');
    await d.pointer('mousePressed',{...a,modifiers:8},'left',1);
    await d.pointer('mouseMoved',{...b,modifiers:8},'left',1);await d.idle();
    const preview=await evaluate('(()=>{const el=document.querySelector(".word-table-drag-preview");return {text:el.textContent,drop:'+q(anchor)+'.dataset.wordTableDrop,invalid:el.hasAttribute("data-invalid")}})()');
    d.note('t340-preview',{a,b,hint,actual,preview});assert.equal(preview.drop,'after');assert.match(preview.text,/行内/);
    return b;
  };
  const before=await d.status(),cancel=await drop();
  await d.press('Escape','Escape',27);await d.pointer('mouseReleased',cancel);
  assert.deepEqual(await d.status(),before);assert.ok((await d.table()).floatingPosition);
  const dest=await drop();await shot('t340-inline-drop');
  const inline=await d.run('t340-inline',()=>d.pointer('mouseReleased',dest));
  assert.ok(!inline.floatingPosition);
  assert.deepEqual(texts(inline),texts(initial));
  const w=await d.word();assert.equal(w.blocks[w.blocks.indexOf(d.get(w))-1].id,body.id);
  const embedded=await place();assert.ok(!embedded.floating&&!embedded.wrap);
  await d.save('t340-inline');await d.edit();await open();
  assert.equal(await value('floating','checked'),false);await d.observe(d.modal+' '+target+':disabled');
  assert.equal(await value('widthType'),'percent');assert.equal(await value('tableWidth'),'90');
  assert.equal(await value('indent'),'0.25');await shot('t340-inline-controls');await d.cancel();
  await start();await until(()=>evaluate('!'+q(grip)+'.dataset.hint.includes("Shift")'),'inline grip hint');
  passed('UI-T340');
}
export async function checkStyles(context){
  const d=await launch(context,113);
  const {shot,evaluate,passed,resize}=context;
  const orig=await d.table(),first=cell(orig,0,0);
  const palette='.word-font-palette[role=dialog] ';
  const quick='.word-table-gallery ',full='.word-style-gallery-tiles ';
  const tile=(key,prefix=quick)=>prefix+'button[data-word-table-style="'+key+'"]';
  const tiles=prefix=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(prefix+'button[data-word-table-style]')+'),b=>b.dataset.wordTableStyle)');
  const clickStyle=async(r=1,c=1)=>{await d.choose(r,c);await d.click(tab('table-style'))};
  const shade=async key=>{await d.tool('表格底纹选项');await d.click(palette+key)};
  const display=async()=>evaluate('Array.from('+q(first)+'.closest("table").rows,r=>Array.from(r.cells,c=>getComputedStyle(c).backgroundColor))');
  const preview=async selector=>{
    await hover(context,d,selector);
    const count=await evaluate('document.querySelectorAll("[data-word-table-style-preview]").length');
    assert.equal(count,9);
    return display();
  };
  await resize(2432,1020);await clickStyle(2,2);
  await d.run('t353-direct',()=>shade(buttons('#FFFF00')));
  await clickStyle();
  const cards=await tiles(quick);assert.equal(cards.length,12);
  const current=()=>evaluate('Array.from(document.querySelectorAll(".word-table-gallery button[aria-pressed=true]"),n=>n.dataset.wordTableStyle)');
  assert.deepEqual(await current(),[orig.styleId]);
  for(const [i,key] of cards.entries()){
    await clickStyle();const selector=tile(key);
    const swatch=await evaluate('Array.from('+q(selector)+'.querySelectorAll(".word-table-swatch i"),s=>getComputedStyle(s).backgroundColor)');
    assert.equal(swatch.length,12);
    const history=await d.status(),draft=await preview(selector);
    d.note('t353-preview-'+i,{key,swatch,draft});
    assert.deepEqual(await d.status(),history);
    assert.equal(draft[2][2],'rgb(255, 255, 0)');
    assert.equal(draft[0][1],swatch[1]);assert.equal(draft[1][1],swatch[4]);
    await shot('t353-card-'+i);
    const changed=await d.run('t353-card-'+i,()=>d.click(selector));
    assert.equal(changed.styleId,key);
    assert.equal(member(changed,2,2).directCellProperties.shading.fill,'#FFFF00');
    assert.equal(changed.look.firstRow,true);assert.equal(changed.look.horizontalBanding,true);
    await clickStyle();await hover(context,d,tab('table-style'));
    const actual=await display();
    d.note('t353-result-'+i,{key,actual,active:await current()});
    assert.deepEqual(actual,draft);assert.deepEqual(await current(),[key]);
  }
  const base=await d.save('t353');passed('UI-T353');await d.edit();
  await clickStyle();const before=await d.status(),baseDisplay=await display();
  await d.tool('全部表格样式');
  const gallery='.word-style-gallery ',search=gallery+'input[type=search]',category=gallery+'select[aria-label=表格样式分类]';
  const all=await tiles(full);assert.ok(all.length>cards.length);
  const filter=async(selector,value)=>evaluate('(()=>{const c='+q(selector)+';c.value='+JSON.stringify(value)+';c.dispatchEvent(new Event("input",{bubbles:true}));c.dispatchEvent(new Event("change",{bubbles:true}))})()');
  const categories={};
  for(const kind of ['plain','header','banded']){
    await filter(category,kind);categories[kind]=await tiles(full);
    assert.ok(categories[kind].length>0&&categories[kind].length<all.length);
  }
  assert.ok(categories.plain.includes('TableGrid')&&!categories.banded.includes('TableGrid'));
  await filter(search,'LightShading-Accent1');assert.deepEqual(await tiles(full),['LightShading-Accent1']);
  const filtered=await preview(tile('LightShading-Accent1',full));assert.notDeepEqual(filtered,baseDisplay);
  await shot('t354-preview');await filter(search,'none-T354');
  assert.deepEqual(await tiles(full),[]);await d.observe(gallery+'[role=status]:not([hidden])');
  assert.deepEqual(await display(),baseDisplay);await shot('t354-empty');
  await d.click(gallery+buttons('清除筛选'));
  assert.deepEqual(await tiles(full),all);assert.equal(await evaluate(q(search)+'.value'),'');
  assert.equal(await evaluate(q(category)+'.value'),'all');await shot('t354-clear');
  await d.press('Escape','Escape',27);await d.idle();
  assert.equal(await evaluate('!!'+q(search)),false);assert.deepEqual(await display(),baseDisplay);assert.deepEqual(await d.status(),before);
  d.note('t354-filter',{categories,filtered,count:all.length});passed('UI-T354');
  const mark=async()=>{await d.drag(1,0,1,1,2);await d.click(tab('table-style'))};
  await mark();const theme=await d.run('t356-tint',()=>shade('[data-word-theme-color=accent1][data-word-tint="99"]'));
  for(const i of [0,1]){
    const applied=member(theme,1,i).directCellProperties.shading;
    assert.equal(applied.themeFill,'accent1');assert.equal(applied.themeFillTint,'99');
  }
  const painted=await display();d.note('t356-paper',{baseDisplay,painted});
  assert.equal(painted[1][0],painted[1][1]);assert.notEqual(painted[1][1],baseDisplay[1][1]);assert.equal(painted[1][2],baseDisplay[1][2]);
  await d.save('t356-theme');await d.edit();await mark();
  const erased=await d.run('t356-clear',()=>shade(buttons('无填充颜色')));
  for(const i of [0,1]){
    assert.equal(member(erased,1,i).directCellProperties?.shading,undefined);
    assert.deepEqual(member(erased,1,i).shading,member(base,1,i).shading);
  }
  assert.deepEqual(await display(),baseDisplay);await d.save('t356');passed('UI-T356');await d.edit();
  const last=cell(await d.table(),2,2);
  await d.click(tab('home'));assert.equal(await d.select(last,last,0,7),'Confirm');
  const bold=await d.run('t355-text',()=>d.tool('加粗'));
  const marked=t=>member(t,2,2).blocks[0].runs.some(run=>run.text==='Confirm'&&run.bold);
  assert.ok(marked(bold));
  const merged=await merge(d,'t355-merge',0,0,0,1);
  assert.ok(marked(merged));await d.save('t355-merged');await d.edit();
  const direct=t=>({columns:t.columnWidths,values:texts(t),width:t.width,rows:t.rows.map(r=>r.cells.map(c=>[c.gridColumnIndex,c.colSpan,c.width,c.directCellProperties,c.blocks.map(p=>p.runs.map(run=>run.text))]))});
  assert.equal(member(merged,0,0).colSpan,2);
  await clickStyle(2,2);
  const off=await d.run('t355-clear',()=>d.tool('清除表格样式'));
  assert.notEqual(off.styleId,merged.styleId);
  assert.deepEqual(direct(off),direct(merged));
  assert.equal(member(off,2,2).directCellProperties.shading.fill,'#FFFF00');
  assert.ok(member(off,1,1).directCellProperties.borders);
  const after=await d.save('t355');assert.ok(marked(after));assert.deepEqual(direct(after),direct(merged));
  d.note('t355-unchanged',{style:off.styleId??null,signature:fingerprint(direct(after))});passed('UI-T355');
}

export { sources,member,cell,appearance,signature,number,action,formValues,pop,splitSubmit,cmSelector,pages,prose };
