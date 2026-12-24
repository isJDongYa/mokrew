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
import {homeTools,homeFixtures as ruleFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {ruleFixtures};
const dialog='.sheet-rule-dialog[open]',gallery='.sheet-rule-gallery',manager='.sheet-conditional-manager';
const arrow='条件格式选项',highlight='突出显示单元格规则',ranking='项目选取规则';
const choices=['大于','小于','介于','等于','文本中包含','发生日期','重复值','其他规则…'];
const ranks=['前 10 项','前 10%','后 10 项','后 10%','高于平均值','低于平均值','其他规则…'];
const field=name=>dialog+' [aria-label='+JSON.stringify(name)+']';
const control=selector=>dialog+' '+selector;
function summarize(rule) {
  const {ranges,type,operator,formulas,priority,rank,bottom,percent,aboveAverage,text,timePeriod,visual,differentialStyle}=rule;
  return {ranges,type,operator,formulas,priority,rank,bottom,percent,aboveAverage,text,timePeriod,
    fill:differentialStyle?.fill?.background?.rgb,ink:differentialStyle?.font?.color?.rgb,
    icon:visual?.iconSet,solid:visual?.gradient===false,bar:visual?.color?.rgb,colors:visual?.colors?.map(c=>c.rgb)};
}
async function setup(ctx,base){
  const t=await homeTools(ctx,base);
  const {preview,select,painted,tool,click,menu,wait,gone,status,button,ui,evaluate,roundtrip,finish,until,read,bar,grid,frame,shot}=t;
  const model=async()=>(await preview('workbench')).workbook.sheets[0];
  const rules=async()=>(await model()).conditionalFormattingRules.map(summarize).sort((a,b)=>a.priority-b.priority);
  const count=async()=>(await rules()).length;
  const open=async(ref,label)=>{
    await select(ref);await painted();
    await click(tool(arrow));await wait(menu(highlight));await click(menu(label));
  };
  const submenu=async(ref,caption,first)=>{
    await open(ref,caption);await wait(menu(first));
    return evaluate('Array.from('+ui(menu(first))+'.closest("[role=menu]").querySelectorAll("button"),n=>n.ariaLabel)');
  };
  const quick=async(ref,name)=>{
    const branch=choices.includes(name)?highlight:ranking;
    const items=branch===highlight?choices:ranks;
    const actual=await submenu(ref,branch,items[0]);
    assert.deepEqual(actual,items);await click(menu(name));
    await wait(dialog+'[aria-label='+JSON.stringify(name==='其他规则…'?'新建格式规则':name)+']');
  };
  const pick=async(name,value)=>ctx.valueOf(field(name),String(value));
  const cell=async ref=>(await read({rowCount:24}))[ref];
  const color=async ref=>(await cell(ref))?.conditionalFormatting?.style?.backgroundColor?.toUpperCase();
  const edit=async(ref,value)=>{
    await select(ref);await ctx.pressEnter(bar,String(value));
    await until(async()=>String((await cell(ref))?.value)===String(value),'enter '+ref);
    await painted();
  };
  const apply=async(trigger=field('确定'))=>{
    const before=await count();
    await click(trigger);
    if(trigger===field('确定')){
      await until(()=>evaluate('!'+ui(dialog)+'||!!'+ui(dialog+' [role=alert]')+'?.textContent'),'close rule dialog');
      if(await t.shown(dialog))throw new Error('Rule not applied: '+await t.text(dialog+' [role=alert]'));
    }else await gone(gallery);
    await roundtrip(before,before+1,count);
    const top=(await rules())[0];
    console.log('new rule',JSON.stringify(top));return top;
  };
  const cancel=async()=>{
    const before=(await status()).revision;
    await click(field('取消'));await gone(dialog);
    assert.equal((await status()).revision,before);
  };
  const verify=async check=>{
    const expected=await rules();
    await finish(async native=>{
      const copied=native.conditionalFormattingRules.map(summarize).sort((a,b)=>a.priority-b.priority);
      assert.deepEqual(copied,expected);
      const fresh=await rules();assert.deepEqual(fresh,expected);
      return {rules:fresh,...await check?.()};
    });
  };
  return {...t,model,rules,count,open,submenu,quick,pick,cell,color,edit,apply,cancel,verify};
}

export async function checkRulesHighlights(ctx){
  const {quick,shot,submenu,esc,prove,cancel,value,apply,pick,click,wait,button,grid,until,color,verify,ui,evaluate}=await setup(ctx,'rules-highlights');
  const menu=await submenu('C5',highlight,'大于');
  assert.deepEqual(menu,choices);await shot('rules-highlight-options');await esc();await esc();
  for(const name of choices){
    await quick('C5',name);await cancel();
  }
  await prove('U-C45',{menu,cancelled:choices});
  const results=[];
  for(const [name,operator,index,style] of [['大于','greaterThan',0,'#FFC7CE'],['小于','lessThan',2,'#C6EFCE'],['等于','equal',1,'#FFEB9C']]){
    await quick('C5',name);
    assert.equal(await value(field('比较值')),'17.6');assert.equal(await value(field('设置为')),'0');
    assert.ok(await evaluate(ui(field('比较值'))+'.selectionEnd===4'));
    await shot('rules-compare-'+index);
    if(index!==1){
      const ref=index===0?'C4':'C6';
      await click(field('从网格选择 · 比较值'));await wait('.sheet-rule-picker');
      await click(grid+' td[data-cell='+ref+']');
      await until(async()=>await value('.sheet-rule-picker input')==='=$C$'+ref.slice(1),'choose '+ref);
      await shot('rules-pick-'+index);
      await click('.sheet-rule-picker '+button('确定'));await wait(dialog);
    }
    await pick('设置为',index);
    const rule=await apply();
    assert.equal(rule.operator,operator);assert.equal(rule.type,'cellIs');
    assert.deepEqual(rule.formulas,[index===0?'$C$4':index===2?'$C$6':'17.6']);
    assert.equal(rule.fill,'FF'+style.slice(1));
    assert.equal(await color('C5'),style);results.push(rule);
  }
  await prove('U-C46',{defaults:'17.6',results});
  await verify(async()=>{assert.equal(await color('C5'),'#FFEB9C');return {C5:await color('C5')}});
}

export async function checkRulesRanges(ctx){
  const {quick,pick,value,shot,apply,edit,prove,verify,color}=await setup(ctx,'rules-ranges');
  await quick('C5','介于');
  const bounds=await Promise.all(['比较值','第二个比较值'].map(k=>value(field(k))));
  assert.deepEqual(bounds,['17.6','17.6']);await shot('rules-between');await pick('设置为',1);
  const between=await apply();assert.equal(between.operator,'between');assert.deepEqual(between.formulas,bounds);
  assert.equal(await color('C5'),'#FFEB9C');
  await quick('B5','文本中包含');
  assert.equal(await value(field('文本中包含')),'');await pick('文本中包含','uter');await pick('设置为',2);await shot('rules-text');
  const text=await apply();assert.equal(text.type,'containsText');assert.equal(text.text,'uter');
  assert.equal(await color('B5'),'#C6EFCE');
  const now=new Date(),today=Date.UTC(now.getFullYear(),now.getMonth(),now.getDate())/86400000+25569;
  await edit('J5',today);await edit('J6',today-1);
  await quick('J5:J6','发生日期');assert.equal(await value(field('日期范围')),'yesterday');
  await pick('日期范围','today');await shot('rules-date');
  const date=await apply();assert.equal(date.type,'timePeriod');assert.equal(date.timePeriod,'today');
  assert.equal(await color('J5'),'#FFC7CE');assert.equal(await color('J6'),undefined);
  await prove('U-C47',{bounds,between,text,today,date});
  for(const [ref,n] of [['J10',11],['J11',11],['J12',12]])await edit(ref,n);
  await quick('J10:J12','重复值');assert.equal(await value(field('值类型')),'duplicateValues');
  await shot('rules-duplicate');const duplicate=await apply();assert.equal(duplicate.type,'duplicateValues');
  assert.equal(await color('J10'),'#FFC7CE');assert.equal(await color('J12'),undefined);
  await quick('J10:J12','重复值');await pick('值类型','uniqueValues');await pick('设置为',2);
  await shot('rules-unique');const unique=await apply();assert.equal(unique.type,'uniqueValues');
  await prove('U-C48',{duplicate,unique});
  const check=async()=>{
    const cells={C5:'#FFEB9C',B5:'#C6EFCE',J5:'#FFC7CE',J6:undefined,J10:'#FFC7CE',J11:'#FFC7CE',J12:'#C6EFCE'};
    for(const [name,paint] of Object.entries(cells))assert.equal(await color(name),paint,name);
    return {cells};
  };
  await check();await verify(check);
}

export async function checkRulesRanking(ctx){
  const {quick,open,submenu,shot,esc,apply,pick,value,prove,verify,evaluate,ui,wait,rules}=await setup(ctx,'rules-ranking');
  const menu=await submenu('C4:C21',ranking,ranks[0]);assert.deepEqual(menu,ranks);
  await shot('rules-rank-menu');await esc();await esc();
  const results=[];
  for(const name of ranks.slice(0,6)){
    await quick('C4:C21',name);
    if(name.includes('10')){
      assert.equal(await value(field('数量')),'10');await pick('数量',name.includes('%')?20:2);
    }
    await shot('rules-rank-'+results.length);
    const rule=await apply();
    if(name.includes('10')){
      assert.equal(rule.type,'top10');assert.equal(rule.percent,name.includes('%'));assert.equal(rule.bottom,name.startsWith('后'));
      assert.equal(rule.rank,name.includes('%')?20:2);
    }else{
      assert.equal(rule.type,'aboveAverage');assert.equal(rule.aboveAverage,name.startsWith('高'));
    }
    results.push(rule);
  }
  await prove('U-C49',{menu,results});
  await open('J5','新建规则');await wait(dialog+'[aria-label=新建格式规则]');
  assert.ok(!await evaluate('!!'+ui(manager)));
  const types=await evaluate('Array.from('+ui(field('规则类型'))+'.options,x=>x.value)');
  for(const key of ['colorScale','top','above','duplicateValues','expression','between'])assert.ok(types.includes(key));
  await shot('rules-new');await pick('规则类型','expression');await pick('公式','=C5>10');await shot('rules-expression');
  const expression=await apply();assert.equal(expression.type,'expression');assert.deepEqual(expression.formulas,['C5>10']);
  await prove('U-C53',{types,expression});await verify();
}

export async function checkRulesGallery(ctx){
  const {open,shot,apply,verify,wait,prove,evaluate,ui,status,button,cell,grid,select}=await setup(ctx,'rules-gallery');
  const inspect=async(ref,name,expected)=>{
    const before=(await status()).revision;
    await open(ref,name);await wait(gallery);
    const items=await evaluate('Array.from('+ui(gallery)+'.querySelectorAll("[role=group]"),g=>[g.ariaLabel,g.children.length])');
    assert.deepEqual(items,expected);
    assert.equal((await status()).revision,before);
    return items;
  };
  const visual=async ref=>(await cell(ref)).conditionalFormatting?.visuals?.[0];
  const sample=async ref=>{
    const sel=grid+' td[data-cell='+ref+'] .worksheet-conditional-bar';await wait(sel);
    return evaluate('(()=>{const b=getComputedStyle('+ui(sel)+');return [b.backgroundColor,b.backgroundImage]})()');
  };
  const blocks=await inspect('C4:C7','数据条',[['渐变填充',6],['实心填充',6]]);
  await shot('rules-bars');
  const gradient=await apply(gallery+' '+button('渐变填充 1'));
  assert.equal(gradient.type,'dataBar');assert.equal(gradient.solid,false);
  await inspect('C8:C11','数据条',blocks);
  const solid=await apply(gallery+' '+button('实心填充 3'));
  assert.equal(solid.solid,true);assert.equal(solid.bar,'FFD65B4B');
  const gradients=await sample('C5'),solids=await sample('C10');
  assert.match(gradients[1],/linear-gradient/u);assert.deepEqual(solids,['rgb(214, 91, 75)','none']);
  await shot('rules-painted-bars');await prove('U-C50',{blocks,gradient,solid,gradients,solids});
  const scales=await inspect('C12:C15','色阶',[['色阶',12]]);
  await shot('rules-scales');
  const scale=await apply(gallery+' '+button('色阶 1'));
  assert.deepEqual(scale.colors,['FFF8696B','FFFFEB84','FF63BE7B']);
  const ends=[(await visual('C12')).color,(await visual('C15')).color];
  assert.notEqual(ends[0],ends[1]);
  await prove('U-C51',{scales,scale,ends});
  const icons=await inspect('C16:C21','图标集',[['方向',6],['形状',5],['标记',3],['等级',3]]);
  await shot('rules-icons');
  const icon=await apply(gallery+' '+button('4Rating'));
  assert.equal(icon.icon,'4Rating');
  await select('C18');await wait(grid+' td[data-cell=C18] .worksheet-conditional-icon[data-icon-set="4Rating"]');
  await shot('rules-painted-icons');
  await prove('U-C52',{icons,icon});
  await verify(async()=>{
    assert.equal((await visual('C5')).gradient===false,false);assert.equal((await visual('C10')).gradient,false);
    assert.equal((await visual('C18')).iconSet,'4Rating');
    assert.deepEqual([(await visual('C12')).color,(await visual('C15')).color],ends);
    return {gradient:await sample('C5'),solid:await sample('C10'),ends,icon:await visual('C18')};
  });
}

export async function checkRulesManager(ctx){
  const {open,shot,wait,ui,evaluate,prove,esc,quick,apply,rules,submenu,click,menu,roundtrip,verify,button,model}=await setup(ctx,'rules-manager');
  await open('C5','管理规则');await wait(manager);
  const option=manager+' [role=option][data-rule-priority="1"]';
  const row=await evaluate('(()=>{const n='+ui(option)+',s=n.querySelector(".sheet-conditional-swatch");return {description:n.children[2].textContent,range:n.querySelector("small").textContent,fill:getComputedStyle(s).backgroundColor,sample:s.textContent}})()');
  console.log('original rule',JSON.stringify(row));
  assert.equal(row.description,'≥ 24');assert.equal(row.range,'=$C$4:$C$21');
  assert.match(row.sample,/AaBb/u);assert.notEqual(row.fill,'rgba(0, 0, 0, 0)');
  await shot('rules-manager');await click(manager+' '+button('编辑规则'));await wait(manager+' form');
  await shot('rules-manager-edit');await esc();await prove('U-C55',{row});
  await quick('J5','大于');await ctx.valueOf(field('比较值'),'0');await apply();
  const names=['清除所选单元格的规则','清除整个工作表的规则','清除此表格的规则'];
  const list=async ref=>submenu(ref,'清除规则',names[0]);
  const enabled=()=>evaluate('!'+ui(menu(names[2]))+'.disabled');
  assert.deepEqual(await list('J5'),names);assert.equal(await enabled(),false);
  await esc();await esc();
  const ranges=async()=>(await rules()).flatMap(r=>r.ranges).sort().join('|');
  const initial=await ranges();assert.equal(initial,'C4:C21|J5');
  const table=(await model()).tables.find(x=>x.range==='A3:F21');assert.ok(table);
  const steps=[];
  for(const [index,after] of [[0,'C4|C6:C21|J5'],[2,'J5'],[1,'']]){
    const before=await ranges();
    assert.deepEqual(await list('C5'),names);assert.ok(await enabled());
    await shot('rules-clear-'+index);
    await click(menu(names[index]));
    try{await roundtrip(before,after,ranges)}catch(e){throw new Error('Clear '+index+' left '+await ranges(),{cause:e})}
    steps.push({action:names[index],before,after});
  }
  await prove('U-C54',{table:table.name,steps});
  await verify(async()=>{assert.equal((await model()).tables[0].range,'A3:F21');return {rules:[],table:table.name}});
}
