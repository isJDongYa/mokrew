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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,read,sha,sheet} from './xlsx-function-roundtrip.mjs';

const file='xlsx-04-tables-validation-review.xlsx';
export const validationFixtures=[file];
export const checkValidationAlerts=c=>exercise(c,'alerts');
export const checkValidationConditions=c=>exercise(c,'conditions');
export const checkValidationCircles=c=>exercise(c,'circles');
export const checkValidationLists=c=>exercise(c,'lists');
export const checkValidationSource=c=>exercise(c,'source');
const grid='.worksheet-grid:not([hidden])',ribbon='.document-ribbon:not([hidden]) ',box='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const label=name=>'[aria-label="'+name+'"]';
const dialog='.sheet-validation-dialog',warning='.sheet-validation-alert',prompt='.sheet-validation-prompt:not([hidden])';
const tab=s=>dialog+' [role=tab]'+label(s);
const field=s=>dialog+' .sheet-validation-tab:not([hidden]) '+label(s);
const command=s=>ribbon+'button'+label(s);
const menu=s=>'[role=menuitem]'+label(s);
const ok=dialog+' button[type=submit]';
const marker=r=>cell(r)+' .sheet-validation-circle';

async function exercise({activeDocument,host,call,ui,evaluate,until,resize,openOffice,mouseClick,mousePoint,pressEnter,valueOf,
    shot,saveDocument,project,savedChecklistSamples},part){
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const get=(s,key='value')=>evaluate(ui(s)+'?.'+key);
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'show '+s);
  const gone=s=>until(async()=>!await visible(s),'close '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const pic=async s=>{
    await evaluate('Promise.all(document.getAnimations().filter(a=>a.effect.getTiming().duration<=300&&a.effect.getTiming().iterations===1).map(a=>a.finished.catch(()=>{}))).then(()=>true)');
    await frames();
    await shot('validation-'+s);
  };
  const history={part,source:sha(readFileSync(join(project,file))),steps:[],saves:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'validation-'+part+'.json'),JSON.stringify(history,null,2)+'\n')};
  const names=s=>evaluate('[...document.querySelectorAll('+JSON.stringify(s)+')].map(n=>n.textContent.trim())');
  const value=(ref,n)=>until(async()=>String(await get(cell(ref),'textContent')).trim()===String(n),ref+' = '+n);
  const key=async(name,code)=>{
    const args={key:name,code:name,windowsVirtualKeyCode:code};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...args,...(name==='Enter'&&{text:'\r'})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...args});
  };
  const put=async s=>{await call('Input.insertText',{text:s});await key('Enter',13)};
  const select=async ref=>{
    await pressEnter(box,ref);await frames();
    await until(async()=>await get(box)===ref,'active '+ref);
  };
  const write=async(ref,v)=>{await tap(cell(ref));await put(v)};
  const change=async (title,fn,delta=1)=>{
    const before=await status();await fn();
    const after=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},title);
    assert.equal(after.cursor,before.cursor+delta,title+' is one transaction');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    await frames();
    history.steps.push({title,revision:after.revision,selection:await get(box)});
    archive();console.log(title);
  };
  const save=async(name,verify)=>{
    await saveDocument();
    const bytes=readFileSync(join(project,file)),doc=open(file,bytes,{preview:false});
    try{
      const rules=doc.ast().worksheets.get(sheet).dataValidations;
      const list=cell=>doc.readWorkbookView({view:'validationOptions',sheet,cell,includeBlanks:true}).options;
      verify({rules,list,get:ref=>read(doc,ref).value});
      history.saves.push({name,hash:sha(bytes),rules:rules.map(({type,ranges,formula1,formula2})=>({type,ranges,formula1,formula2}))});
    }finally{doc.close()}
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),bytes);
    archive();
  };
  const openMenu=async()=>{
    await tap(command('有效性选项'));
    await wait(menu('有效性'));
    assert.deepEqual(await evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(n=>n.getClientRects().length).map(n=>n.ariaLabel)'),['有效性','圈释无效数据','清除验证标识圈']);
  };
  const show=async (quick=false)=>{
    await tap(command(quick?'下拉列表':'有效性'));await wait(dialog);await frames();
    assert.ok(await evaluate('(()=>{const p='+ui(dialog)+';return p.scrollWidth<=p.clientWidth+1})()'),'no horizontal scroll');
  };
  const cancel=async()=>{await tap(dialog+' button'+label('取消'));await gone(dialog)};
  const commit=title=>change(title,async()=>{await tap(ok);await gone(dialog)});
  const options=async ref=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'validationOptions',sheet,cell:ref,includeBlanks:true})).content.options;
  const undo=()=>change('撤销',()=>tap('.office-quick-actions button'+label('撤销')+':not(:disabled)'),-1);
  const toggleAll=field('对有同样设置的其他单元格应用更改');
  const initial=['Pending','Reviewed','Follow-up'];
  const alertMessage=async s=>until(async()=>String(await get(dialog+' .sheet-validation-status','textContent')).includes(s),'inline error '+s);
  await resize(1728,1000);await openOffice(file,grid);
  if(!await visible(box))await tap('.document-mode[aria-label="编辑"]');
  await wait(box);await tap(ribbon+'[data-office-tab="data"]');await value('C5','17.6');
  const base=await status();
  await select('C5');
  const allow=field('允许'),data=field('数据'),low=field('最小值'),high=field('最大值');
  if(part==='alerts'){
    await change('先录入区间内的整数',()=>write('C5','17'));
    await select('C5');await show();await valueOf(allow,'whole');await valueOf(low,'10');await valueOf(high,'20');
    await tap(tab('输入信息'));await valueOf(field('标题'),'Reading');await valueOf(field('输入信息'),'Whole number 10 to 20');
    await tap(tab('出错警告'));await valueOf(field('标题'),'Outside limit');await valueOf(field('错误信息'),'Use 10 to 20');
    await valueOf(field('样式'),'warning');await pic('warning-style');await commit('选择警告样式');
    const before=await status();
    await write('C5','25');await wait(warning+'[data-severity="warning"]');
    await until(()=>evaluate('document.activeElement==='+ui(warning+' button'+label('仍然输入'))),'Enter confirms the pending value');
    assert.equal((await status()).revision,before.revision);
    await pic('warning');
    await change('再次按 Enter 确认',()=>key('Enter',13));await value('C5','25');await pic('warning-accepted');
    await undo();await value('C5','17');
    await select('C5');await show();await tap(tab('出错警告'));
    assert.equal(await get(field('样式')),'warning');
    await valueOf(field('样式'),'information');await pic('information-style');await commit('选择信息样式');
    await change('信息规则直接录入',()=>write('C5','26'));await value('C5','26');
    const info='.sheet-validation-information[data-cell="C5"]';
    await wait(info);assert.match(await get(info,'textContent'),/Outside limit.*Use 10 to 20/u);
    assert.ok(!await visible(warning));
    assert.equal(await get(box),'C5','the notice stays at the edited cell');
    assert.ok(await evaluate(`(()=>{const node=`+ui(info)+`;
      const [icon,title,close]=[...node.children].map(el=>el.getBoundingClientRect());
      return icon.right<=title.left && title.right<=close.left && title.width>=120 && title.height<32;
    })()`),'information icon, full title and close control fit on one line');
    await pic('information');
    const accepted=await status();
    await key('Escape',27);await gone(info);await value('C5','26');assert.equal((await status()).revision,accepted.revision);
    await pic('information-escaped');
    await save('wxinfoout',({get,rules})=>{
      assert.equal(get('C5'),26);assert.equal(rules.find(r=>r.type==='whole').errorStyle,'information');
    });
    await undo();await value('C5','17');
  }else if(part==='conditions'){
    await openMenu();await pic('menu');await tap(menu('有效性'));await wait(dialog);
    assert.equal(await get(allow),'none');assert.equal(await get(data,'disabled'),true);
    assert.equal(await get(field('忽略空值'),'checked'),true);
    assert.deepEqual(await names(allow+' option'),['任何值','整数','小数','序列','日期','时间','文本长度','自定义']);
    assert.deepEqual(await names(data+' option'),['介于','未介于','等于','不等于','大于','小于','大于或等于','小于或等于']);
    await pic('any');
    for(const [type,required] of [['whole','最小值'],['decimal','最小值'],['list','来源'],['date','开始日期'],
        ['time','开始时间'],['textLength','最小值'],['custom','公式']]){
      await valueOf(allow,type);await wait(field(required));
      assert.equal(await get(data,'disabled'),['list','custom'].includes(type));
      await pic(type);
    }
    await valueOf(allow,'whole');
    for(const op of ['notBetween','equal','notEqual','greaterThan','lessThan','greaterThanOrEqual','lessThanOrEqual','between']){
      await valueOf(data,op);
      assert.equal(await visible(high),['between','notBetween'].includes(op));
    }
    await valueOf(low,'20');await valueOf(high,'10');await tap(ok);await alertMessage('最大值必须');
    await pic('inverted');await cancel();
    await select('D5');await show();
    assert.equal(await get(field('来源')),initial.join(','));
    await tap(tab('输入信息'));assert.equal(await get(field('标题'),'disabled'),true);
    await tap(tab('出错警告'));assert.equal(await get(field('样式'),'disabled'),true);await pic('error-off');await cancel();
    assert.equal((await status()).revision,base.revision);
    await select('C5');await show();await valueOf(allow,'date');
    await valueOf(field('开始日期'),'2025-02-29');await valueOf(field('结束日期'),'2025-12-01');
    await tap(ok);await alertMessage('有效日期');await valueOf(field('开始日期'),'2025-02-28');
    await commit('日期边界');
    await save('vdates',({rules})=>{const r=rules.find(x=>x.type==='date');assert.deepEqual([r.formula1,r.formula2],['45716','45992'])});
    await undo();await select('C5');await show();await valueOf(allow,'time');
    await valueOf(field('开始时间'),'06:00');await valueOf(field('结束时间'),'24:00');await tap(ok);await alertMessage('有效时间');
    await valueOf(field('结束时间'),'18:00');await commit('时间边界');
    await save('vtimes',({rules})=>{const r=rules.find(x=>x.type==='time');assert.deepEqual([r.formula1,r.formula2],['0.25','0.75'])});
    await undo();assert.equal((await status()).cursor,base.cursor);
  }else if(part==='circles'){
    await show();await valueOf(allow,'whole');await valueOf(low,'10');await valueOf(high,'20');
    await tap(tab('输入信息'));await valueOf(field('标题'),'Reading');await valueOf(field('输入信息'),'Whole number 10 to 20');
    await pic('message');await tap(tab('出错警告'));
    assert.equal(await get(field('样式')),'stop');await valueOf(field('标题'),'Outside limit');await valueOf(field('错误信息'),'Use 10 to 20');
    await pic('stop');await commit('整数、输入信息和出错警告');
    await select('D6');await gone(prompt);await select('C5');await wait(prompt);
    assert.match(await get(prompt,'textContent'),/Reading.*Whole number 10 to 20/u);
    assert.ok(await evaluate('('+ui(prompt)+'.getBoundingClientRect().top>='+ui(cell('C5'))+'.getBoundingClientRect().bottom-1)'));
    await pic('prompt');await key('Escape',27);await gone(prompt);
    await openMenu();await tap(menu('圈释无效数据'));await wait(marker('C5'));await pic('circle');
    await select('C76');await gone(marker('C5'));await select('C5');await wait(marker('C5'));await wait(prompt);
    await pic('scroll-back');await save('vaboundout',({get,rules})=>{
      assert.equal(get('C5'),17.6);assert.equal(rules.find(x=>x.type==='whole').errorTitle,'Outside limit')});
    const before=await status();
    await openMenu();await tap(menu('清除验证标识圈'));await gone(marker('C5'));await pic('uncircle');
    await write('C5','25');await wait(warning);
    assert.equal(await get(warning,'dataset.severity'),'stop');assert.match(await get(warning,'textContent'),/Use 10 to 20/u);
    await pic('rejected');await tap(warning+' button'+label('取消'));await gone(warning);
    await value('C5','17.6');assert.equal((await status()).revision,before.revision);
    await openMenu();await tap(menu('圈释无效数据'));await wait(marker('C5'));
    await write('C5','26');await wait(warning);await tap(warning+' button'+label('重试'));
    const editor=grid+' .worksheet-cell-input';await wait(editor);assert.equal(await get(editor),'26');
    await change('重试，改成有效值',()=>pressEnter(editor,'17'));await gone(marker('C5'));await value('C5','17');
    await pic('corrected');await save('vafixed',({get,rules})=>{
      assert.equal(get('C5'),17);assert.equal(rules.find(x=>x.type==='whole').formula2,'20')});
    await undo();await wait(marker('C5'));
  }else{
    await select('D5');await show();await tap(toggleAll);await valueOf(field('来源'),initial.join(',')+',Closed');
    await pic('group');await commit('更改相同设置 D4:D21');
    const shared=[...initial,'Closed'];
    await save('vaallout',({list})=>{for(const r of [4,5,21])assert.deepEqual(list('D'+r),shared)});
    await select('D5');await show(true);
    const rows='.sheet-quick-option';
    assert.deepEqual(await names(rows),shared);
    assert.ok(await get(field('上移'),'disabled'));
    await pic('quick');
    const action=name=>tap(field(name));
    const add=async value=>{
      await action('添加候选项');await wait(rows+' input');if(value)await put(value);else await key('Enter',13);
      await gone(rows+' input');
    };
    await add('');assert.deepEqual(await names(rows),shared);
    await add('Pending');assert.deepEqual(await names(rows),[...shared,'Pending']);await action('删除选项');
    await add('Later');await action('上移');assert.deepEqual(await names(rows),[...initial,'Later','Closed']);
    await action('下移');await action('编辑选项');await wait(rows+' input');await pic('edit');
    await put('Wait');await action('上移');await add('Pending');
    const single=[...initial,'Wait','Closed','Pending'];
    assert.deepEqual(await names(rows),single);
    assert.ok(await get(field('下移'),'disabled'),'last option cannot move down');
    await pic('manual');
    await commit('只改 D5，保留重复项');
    await save('vqout',({list,get})=>{
      assert.deepEqual(list('D5'),single);assert.deepEqual(list('D4'),shared);assert.deepEqual(list('D6'),shared);
      assert.equal(get('D5'),'Pending');
    });
    await select('D5');await tap(grid+' .sheet-validation-picker');
    await wait(menu('Closed'));await pic('choices');
    const menuLabels=()=>evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(n=>n.getClientRects().length).map(n=>n.ariaLabel)');
    assert.deepEqual(await menuLabels(),single);await key('Escape',27);
    if(part==='lists'){
      await undo();assert.deepEqual(await options('D5'),shared);await select('D5');await show(true);
      await tap(toggleAll);await tap(dialog+' button'+label('全部清除'));await cancel();
      assert.deepEqual(await options('D6'),shared);
      await show();await tap(toggleAll);await tap(dialog+' button'+label('全部清除'));await pic('clear-group');
      await commit('批量清除规则');
      await save('vclearall',({get,rules})=>{assert.equal(get('D5'),'Pending');assert.equal(rules.length,0)});
      await undo();assert.deepEqual(await options('D6'),shared);
    }else{
      for(const [ref,v] of [['K4','Red'],['K5','Blue'],['K7','Green']])
        await change('输入 '+ref,()=>write(ref,v));
      await select('D5');await show(true);
      const pick=field('从单元格选择下拉选项');await tap(pick);await pic('reference');
      assert.equal(await get('.sheet-quick-toolbar','inert'),true);
      await tap(field('从工作表选择'));
      const picker='.sheet-setup-picker';
      await wait(picker);
      const a=await mousePoint(cell('K4')),b=await mousePoint(cell('K7'));
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
      for(let n=1;n<=5;n++)
        await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:a.x,y:a.y+(b.y-a.y)*n/5,button:'left',buttons:1});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1});
      await frames();await pic('picker');
      await tap(picker+' button'+label('确定'));await wait(dialog);
      assert.equal(await get(field('下拉选项区域')),'=$K$4:$K$7');
      await pic('picked');await commit('选取绝对地址');
      const expected=['Red','Blue',null,'Green'];
      await save('vqrefout',({list})=>assert.deepEqual(list('D5'),expected));
      await select('D5');await tap(grid+' .sheet-validation-picker');await wait(menu('Green'));
      assert.deepEqual(await menuLabels(),['Red','Blue','','Green']);
      await pic('range-menu');await key('Escape',27);
      await change('更换来源 K5',()=>write('K5','Purple'));
      await select('D5');await tap(grid+' .sheet-validation-picker');await wait(menu('Purple'));await pic('source-update');
      await key('Escape',27);
      await save('vqpurpleout',({list})=>assert.deepEqual(list('D5'),['Red','Purple',null,'Green']));
      await show(true);await tap(dialog+' button'+label('全部清除'));await cancel();
      assert.deepEqual(await options('D5'),['Red','Purple',null,'Green']);
      await show();await tap(dialog+' button'+label('全部清除'));await commit('只清除 D5');
      await save('vaclearout',({get,list})=>{
        assert.equal(get('D5'),'Pending');assert.deepEqual(list('D5'),[]);
        assert.deepEqual(list('D4'),shared);assert.deepEqual(list('D6'),shared);
      });
      await undo();assert.deepEqual(await options('D5'),['Red','Purple',null,'Green']);
    }
  }
  archive();
  console.log('Validation scenario passed',part);
}
