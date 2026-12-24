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
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
import {attachmentName} from './check-xlsx-worksheet-attachments.mjs';
import {unzipSync} from 'fflate';
export {homeFixtures};
export const assetFixtures=[...homeFixtures,attachmentName];
const tab='.document-ribbon [data-office-tab=insert]';
const form=caption=>'.form-popover [aria-label="'+caption+'"]';
const submit='.form-popover button[type=submit]';
const cell=(t,ref)=>t.grid+' td[data-cell="'+ref+'"]';
const sheet=async t=>(await t.preview('workbench')).workbook.sheets[0];
const ordered=async(t,main,arrow)=>{
  const trigger=t.ui(t.tool(main)),next=t.ui(t.tool(arrow));
  assert.equal(await t.evaluate(trigger+'.closest(".sheet-split")?.lastElementChild==='+next),true);
};
export async function checkInsertGalleries(ctx){
  const t=await homeTools(ctx,'insert-galleries');
  const {click,tool,button,wait,evaluate,ui,esc,roundtrip,shot,prove}=t;
  const art=async()=>((await sheet(t)).drawings??[]);
  const count=async()=>(await art()).length;
  const addAt=async ref=>{await t.select(ref);await click(tab)};
  await addAt('H4');
  const sequence=['数据透视表','透视图','表格','插入文档','形状','柱形图','插入迷你图','链接','数学公式','符号','插入附件','窗体控件','照相机'];
  const ribbon=await evaluate('Array.from(document.querySelectorAll(".sheet-ribbon button"),b=>b.ariaLabel).filter(Boolean)');
  console.log('Insertion sequence',sequence.map(s=>[s,ribbon.indexOf(s)]));
  for(let i=0;i<sequence.length;i++){
    const current=ribbon.indexOf(sequence[i]);
    assert.ok(current>=0&&(!i||current>ribbon.indexOf(sequence[i-1])),sequence[i]);
  }
  await shot('xlsx-insertion-order');
  await prove('U-D01',{sequence,ribbon});
  await click(tool('图标'));
  const search='.sheet-icon-gallery input[type=search]';
  await wait(search);
  const groups=await evaluate('Array.from(document.querySelectorAll(".sheet-icon-gallery strong"),b=>b.textContent)');
  assert.deepEqual(groups,['箭头与方向','字母','公式符号','基础形状','动植物']);
  await shot('xlsx-local-icons');await click(search);await t.type('向日葵');
  assert.equal(await evaluate('document.querySelectorAll(".sheet-icon-grid button").length'),1);
  await shot('xlsx-icons-query');await click('.sheet-icon-gallery '+button('向日葵'));
  await roundtrip(0,1,count);
  const icon=(await art())[0];
  assert.equal(icon.kind,'image');assert.equal(icon.name,'向日葵');
  await prove('U-D14',{groups,icon:icon.name,anchor:icon.anchor});
  await addAt('H10');await ordered(t,'艺术字','艺术字样式');
  await click(tool('艺术字'));await wait(t.grid+'.is-placing-shape');await esc();
  assert.equal(await count(),1);
  await click(tool('艺术字样式'));await wait('.sheet-art-gallery');
  const styles=await evaluate('Array.from(document.querySelectorAll(".sheet-art-gallery button"),b=>b.ariaLabel)');
  assert.ok(styles.includes('上弧')&&styles.includes('双波形'));
  await shot('xlsx-wordart-variants');await click('.sheet-art-gallery '+button('上弧'));await click(cell(t,'H10'));
  await wait(form('艺术字正文'));await ctx.valueOf(form('艺术字正文'),'Sunrise');await click(submit);
  await roundtrip(1,2,count);
  const wordArt=(await art())[1];
  assert.ok(wordArt.tree.wordArtPreset);
  await prove('U-D15',{styles,preset:wordArt.tree.wordArtPreset});
  await addAt('K4');await ordered(t,'数学公式','公式模板');
  await click(tool('公式模板'));await wait('.sheet-math-templates');
  const entries=await evaluate('Array.from(document.querySelectorAll(".sheet-math-templates button"),b=>[b.ariaLabel,b.querySelector("canvas").width])');
  assert.deepEqual(entries.slice(0,2).map(e=>e[0]),['圆的面积','二项式定理']);assert.ok(entries.every(e=>e[1]>60));
  await shot('xlsx-equation-templates');
  const expressions=[];
  for(const [name] of entries.slice(0,2)){
    if(expressions.length){await addAt('K8');await click(tool('公式模板'))}
    await click('.sheet-math-templates '+button(name));
    console.log('Template dialog',name,await evaluate("Array.from(document.querySelectorAll('.form-popover,.sheet-local-dialog'),p=>[p.className,p.ariaLabel,p.textContent])"));
    await shot('xlsx-expression-'+expressions.length);
    await wait(form('数学表达式'));
    const expression=await t.value(form('数学表达式'));expressions.push(expression);
    assert.ok(expression.includes(name==='圆的面积'?'\\pi':'\\sum'));
    await click('.sheet-local-dialog .primary-button');
    await roundtrip(expressions.length+1,expressions.length+2,count);
    assert.equal((await art()).at(-1).alt,'Mokrew Math: '+expression);
  }
  await prove('U-D25',{entries,expressions});
  await addAt('J17');await ordered(t,'符号','常用符号');
  await click(tool('符号'));await wait('.sheet-symbols');await esc();
  await click(tool('常用符号'));await wait(t.menu('★'));await shot('xlsx-symbol-quick');
  await click(t.menu('★'));await t.enter();
  const symbol=async()=>(await t.read({rowStart:17,rowCount:1})).J17?.value??'';
  await roundtrip('','★',symbol);await prove('U-D26',{cell:'J17',symbol:await symbol()});
  await t.finish(async native=>{
    assert.equal(native.drawings.length,4);
    assert.equal(native.drawings[0].name,'向日葵');
    assert.equal(native.drawings[1].tree.wordArtPreset,wordArt.tree.wordArtPreset);
    assert.deepEqual(native.drawings.slice(2).map(d=>d.alt),expressions.map(x=>'Mokrew Math: '+x));
    assert.equal(await symbol(),'★');
    return {artwork:native.drawings.map(d=>[d.name,d.kind,d.alt]),symbol:await symbol()};
  });
}

export async function checkInsertLinks(ctx) {
  const t=await homeTools(ctx,'insert-links');
  const {click,tool,button,wait,evaluate,ui,esc,roundtrip,shot,prove,menu}=t;
  const select=async ref=>{await t.select(ref);await click(tab)};
  await select('C5');
  const mini=async()=>((await sheet(t)).sparklines??[]).map(d=>[d.targetCell,d.group.type,d.dataFormula]);
  const sources=['C4:C8','C9:C13','C14:C18'];
  const types=[['折线','line'],['柱形','column'],['盈亏','stacked']];
  await ordered(t,'插入迷你图','迷你图类型');await click(tool('插入迷你图'));
  await wait(submit);
  assert.equal(await t.value(form('数据区域')),'C5');
  assert.equal(await t.value(form('放置区域')),'');
  assert.equal(await evaluate(ui(form('放置区域'))+'===document.activeElement'),true);
  assert.equal(await evaluate('document.querySelectorAll(".form-popover form select").length'),0);
  await shot('xlsx-sparkline-C5');await esc();
  for(const [i,[caption,type]] of types.entries()){
    await click(tool('迷你图类型'));await click(menu(caption));
    await wait('.form-popover form[data-sparkline-type='+type+']');
    await ctx.valueOf(form('数据区域'),sources[i]);await ctx.valueOf(form('放置区域'),'H'+(4+i));await click(submit);
    await roundtrip(i,i+1,async()=>(await mini()).length);
    assert.equal((await mini()).find(d=>d[0]==='H'+(4+i))?.[1],type);
    await wait(cell(t,'H'+(4+i))+' canvas.worksheet-sparkline');
    await click(tab);
  }
  const sparks=await mini();await prove('U-D23',{defaultData:'C5',defaultTarget:'',sparks});
  const side='.sheet-link-destinations ';
  const links=[['原有文件或网页','external','https://example.org/fixture'],['本文档中的位置','internal',"'Review'!B5"],['电子邮件地址','external','review@example.org']];
  const saved=[];
  for(const [i,[name,kind,target]] of links.entries()){
    const at='J'+(4+i);await select(at);await click(tool('链接'));await wait(side+button(name));
    const labels=await evaluate('Array.from(document.querySelectorAll(".sheet-link-destinations button"),b=>b.ariaLabel)');
    assert.deepEqual(labels,links.map(l=>l[0]));
    await click(side+button(name));await wait(side+button(name)+'[aria-pressed=true]');
    await ctx.valueOf(form('显示文字'),'Link '+i);await ctx.valueOf(form('链接目标'),target);
    await shot('xlsx-insert-link-'+i);await click(submit);
    const marker=cell(t,at)+' button[data-hyperlink-kind='+kind+']';
    const value=()=>evaluate(ui(marker)+'?.dataset.hyperlinkTarget??""');
    const expected=i===2?'mailto:'+target:target;
    await roundtrip('',expected,value);
    saved.push([at,kind,expected]);
  }
  await prove('U-D24',{categories:links.map(l=>l[0]),saved});
  await t.finish(async()=>{
    assert.deepEqual(await mini(),sparks);
    for(const [at,kind,target] of saved){
      const marker=cell(t,at)+' button[data-hyperlink-kind='+kind+']';
      await wait(marker);assert.equal(await evaluate(ui(marker)+'.dataset.hyperlinkTarget'),target);
    }
    return {sparks,saved};
  });
}

export async function checkInsertAttachments(ctx) {
  const t=await homeTools(ctx,'insert-attachments');
  const {click,tool,menu,wait,button,evaluate,ui,esc,shot,roundtrip}=t;
  const pick='.path-picker[open]',address=pick+' .path-picker-toolbar input',idle=pick+' .path-picker-list[aria-busy="false"]';
  const attachments=async()=>((await sheet(t)).drawings??[]).filter(d=>d.kind==='attachment');
  const count=async()=>(await attachments()).length;
  const file=async(cancel=false)=>{
    await wait(idle);
    if(cancel){
      await click(pick+' '+button('取消'));await t.gone(pick);return;
    }
    if(await t.value(address)!==ctx.project){
      await evaluate('(()=>{const dir='+ui(address)+';dir.value='+JSON.stringify(ctx.project)+';dir.form.requestSubmit()})()');
    }
    const row=idle+' .path-picker-row[data-path='+JSON.stringify(join(ctx.project,attachmentName))+']';
    await click(row);await wait(row+'[aria-selected=true]');
    await click(pick+' .path-picker-accept');await t.gone(pick);
  };
  const display=async ref=>{
    const selector='.worksheet-drawing[data-drawing-kind=attachment] img';
    await wait(selector);
    await t.until(()=>evaluate('(()=>{const c='+ui(cell(t,ref))+'.getBoundingClientRect();return Array.from(document.querySelectorAll('+JSON.stringify(selector)+')).some(img=>{const b=img.closest(".worksheet-drawing").getBoundingClientRect();return img.complete&&img.naturalWidth>0&&Math.abs(b.x-c.x)<2&&Math.abs(b.y-c.y)<2})})()'),'attachment icon anchored at '+ref);
  };
  await t.select('H4');await click(tab);await click(tool('插入文档'));
  const panel='.sheet-local-dialog';
  assert.match(await t.text(panel),/本地位置/u);
  await shot('xlsx-insert-local-document');await click(panel+' '+button('取消'));assert.equal(await count(),0);
  await click(tool('插入文档'));await click(panel+' '+button('浏览本地文件'));await file();
  await roundtrip(0,1,count);await display('H4');
  await t.prove('U-D09',{cell:'H4',attachment:attachmentName,localLocation:true,cancelled:true});
  await t.select('H10');await click(tab);await ordered(t,'插入附件','附件选项');
  const options=()=>click(tool('附件选项'));await options();await wait(menu('签名'));
  const actions=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>b.ariaLabel)');
  assert.deepEqual(actions,['附件','对象','签名']);await shot('xlsx-local-attachment-actions');
  await click(menu('签名'));await wait(menu('插入手写签名图片'));await shot('xlsx-local-signature-entry');
  await esc();if(await t.shown(menu('对象')))await esc();
  await options();await click(menu('对象'));await wait(panel);
  assert.match(await t.text(panel),/嵌入对象/u);
  await click(panel+' '+button('浏览本地文件'));await file(true);
  assert.equal(await count(),1);
  await options();await click(menu('附件'));await file();
  await roundtrip(1,2,count);await display('H10');
  await shot('xlsx-attachments-two-icons');await t.prove('U-D27',{actions,cancelled:true,signatureEntryOnly:true,attachment:attachmentName});
  await t.finish(async native=>{
    await display('H4');await display('H10');
    const payload=readFileSync(join(ctx.project,attachmentName));
    const embedded=Object.entries(unzipSync(readFileSync(join(ctx.project,homeFixtures[0])))).filter(([name])=>name.startsWith('xl/embeddings/'));
    assert.equal(embedded.length,2);
    for(const [,data] of embedded)assert.ok(Buffer.from(data).includes(payload));
    const anchors=native.drawings.filter(d=>d.kind==='attachment').map(d=>[d.attachment.name,d.anchor.from.column,d.anchor.from.row]);
    assert.deepEqual(anchors,[[attachmentName,8,4],[attachmentName,8,10]]);
    return {anchors,embedded:embedded.map(([part])=>part),bytes:payload.length};
  });
}

export async function checkNumericTable(ctx) {
  const t=await homeTools(ctx,'numeric-table');
  const {click,tool,wait,evaluate,ui,shot,roundtrip}=t;
  const values=async()=>{
    const r=await t.read({rowStart:4,rowCount:5,columnStart:8,columnCount:2});
    return ['H4','I4','H5','I5','H6','I6','H7','I7'].map(ref=>r[ref]?.rawValue??r[ref]?.value??'');
  };
  for(const [ref,n] of [['H4',5],['I4',8],['H5',12],['I5',4],['H6',3],['I6',15]]){
    await t.select(ref);await ctx.pressEnter(t.bar,String(n));
    await t.until(async()=>String((await t.read())[ref]?.value)===String(n),'numeric source '+ref);
    await t.painted();
  }
  const original=await values();
  const show=async()=>{
    await t.select('H4:I6');await click(tab);await click(tool('表格'));await wait(form('区域'));
    assert.equal(await t.value(form('区域')),'=$H$4:$I$6');
    for(const [name,check] of [['首行是表头',false],['筛选按钮',true]])
      assert.deepEqual(await evaluate('['+ui(form(name))+'.type,'+ui(form(name))+'.checked]'),['checkbox',check]);
  };
  const count=async()=>(await sheet(t)).tables.length;
  const before=await count();
  await show();await shot('xlsx-create-no-header');await t.esc();await t.gone(form('区域'));assert.equal(await count(),before);
  await show();await click(submit);
  await t.frame();console.log('Table message',await evaluate(ui('.form-popover-error')+'?.textContent'));
  await roundtrip(before,before+1,count);
  const expected=['列1','列2',...original.slice(0,6)];
  console.log('Numeric values',JSON.stringify((await t.read()).H5).slice(0,240));
  assert.deepEqual(await values(),expected);
  const created=(await sheet(t)).tables.find(table=>table.name==='Table1');
  console.log('Created',JSON.stringify(created).slice(0,380));
  assert.equal(created.range,'H4:I7');assert.equal(created.filter.reference,'H4:I7');
  await shot('xlsx-created-numeric-table');await t.prove('U-D03',{source:'=$H$4:$I$6',defaultHeaders:false,filter:true,original,created,expected});
  await t.finish(async()=>{
    assert.deepEqual(await values(),expected);
    const restored=(await sheet(t)).tables.find(table=>table.name==='Table1');
    assert.deepEqual(restored,created);
    return {restored,values:expected};
  });
}
