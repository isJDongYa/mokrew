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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { enterSlideFormat,selectSlideText,slideTextEditor,commitSlideText } from './check-pptx-text-input.mjs';

export const pptxTablePickerFixtures=['pptx-28-native-table-valve-handover.pptx'];
const ribbon='.document-ribbon:not([hidden]) ';
const page=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const button=label=>'button[aria-label="'+label+'"]';
const action=label=>'[role=menuitem][aria-label="'+label+'"]';
const table=(n,id)=>page(n)+' [data-slide-shape="'+id+'"]';
const cell=(n,id,r,c)=>table(n,id)+' td[data-slide-cell="'+id+':cell:'+r+':'+c+'"]';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function tableDriver(context,name,file,n,readState) {
  const {evaluate,hit,ui,mouseClick,mousePoint,call,shot,until,resize,openOffice,project,reopenSavedOffice,saveDocument,savedChecklistSamples,passed}=context;
  const {wait,status,deck,history,tab,nextFrame,cancel}=pptxGuideDesktopDriver(context);
  const path=join(project,file),input=readFileSync(path);
  const elements=async()=>(await deck()).slides[n-1].elements;
  const current=async()=>readState(await elements());
  const steps=[];
  const paint=async()=>{
    const rev=String((await status()).revision);
    await until(()=>evaluate(ui(page(n))+'?.dataset.documentRevision==='+JSON.stringify(rev)),'paint slide '+n);
    await nextFrame();
  };
  const edit=async()=>{
    await hit('edit the saved presentation','.document-mode[aria-label="编辑"]');
    await wait('.document-mode[aria-label="只读"]:not([aria-busy])','finish entering edit mode');
    await hit('select slide '+n,'.office-nav [data-slide-number="'+n+'"]');
    await paint();
  };
  const tool=async label=>{
    const item=button(label)+':not(:disabled)';
    await nextFrame();
    const group=await until(()=>evaluate('(()=>{const g='+ui(ribbon+item)+'?.closest(".office-tool-group");'+
      'const mode=g?.closest("[data-office-group]")?.dataset.officeGroup;return mode&&{mode,label:g.getAttribute("aria-label")}})()'),label);
    if(group.mode==='compact') await mouseClick(ribbon+'.office-group-trigger[aria-label="'+group.label+'"]');
    if(group.mode==='hidden') {
      await mouseClick(ribbon+button('更多功能组')+':not([hidden])');
      await mouseClick(action(group.label));
    }
    await mouseClick((group.mode==='inline'?ribbon:'.office-group-popup ')+item);
  };
  const move=async selector=>{
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(selector),buttons:0});
    await nextFrame();
  };
  const commit=async(code,run,verify,reset=false)=>{
    const old=await status(),before=await current();
    await run();
    await until(async()=>(await status()).revision!==old.revision,'commit '+code);
    await paint();
    const after=await current();
    assert.notDeepEqual(before,after);
    assert.equal((await status()).cursor,old.cursor+1);
    const detail=await verify(before,after);
    await shot('pptx-'+name+'-'+code);
    for(const [label,expected] of [['撤销',before],['重做',after],...(reset?[['撤销',before]]:[])]) {
      const rev=(await status()).revision;
      await history(label);
      await until(async()=>(await status()).revision!==rev,label+' '+code);
      await paint();
      assert.deepEqual(await current(),expected);
    }
    steps.push({code,detail,reset,before:sha(JSON.stringify(before)),after:sha(JSON.stringify(after))});
  };
  const finish=async(ids,extra,verifyParts)=>{
    const final=await current();
    await saveDocument();
    const output=readFileSync(path),before=unzipSync(input),after=unzipSync(output);
    const changed=Object.keys(after).filter(k=>!before[k]||Buffer.compare(before[k],after[k]));
    if (verifyParts) verifyParts(changed,before,after,final);
    else assert.deepEqual(changed,['ppt/slides/slide'+n+'.xml']);
    await reopenSavedOffice(file,'.slide-surface:not([hidden])');await edit();
    assert.deepEqual(await current(),final);
    await shot('pptx-'+name+'-cold');
    if(savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(path,join(savedChecklistSamples,name+'.pptx'));
      writeFileSync(join(savedChecklistSamples,name+'.json'),JSON.stringify({file,source:sha(input),steps,final,extra,output:sha(output),changed},null,2));
    }
    if(ids.length)passed(...ids);
  };
  await resize(1840,1040);
  await openOffice(file,'.slide-surface:not([hidden])');
  await edit();
  return {move,wait,tab,tool,commit,finish,nextFrame,paint,status,elements,current,cancel};
}

export async function checkPptxTablePickerDesktop(context) {
  const {evaluate,ui,shot,call,mouseClick,until,waitForForm}=context;
  const n=2;
  const describe=shapes=>shapes.filter(a=>a.type==='table').map(t=>({
    id:t.id,bounds:t.bounds,header:t.firstRow,styleId:t.styleId,columns:t.columns.map(c=>c.width),
    cells:t.rows.map(r=>r.cells.map(c=>[c.text,c.fill?.scheme??null])),
  }));
  const {move,wait,tab,tool,commit,finish,nextFrame,status,cancel}=await tableDriver(context,'tablePicker',pptxTablePickerFixtures[0],n,describe);
  const menu='.office-slide-table-picker ';
  const open=async()=>{
    await tab('插入');await tool('表格');
    await wait(menu+'.office-slide-table-grid','table picker');
  };
  const old=await status(),tile=menu+'[data-rows="3"][data-columns="4"]';
  await open();
  await move(tile);
  const count=()=>evaluate('document.querySelectorAll("'+menu+'.office-slide-table-chosen").length');
  assert.equal(await count(),12);
  assert.equal(await evaluate(ui(menu+'.office-slide-table-size')+'.textContent'),'3 行 × 4 列');
  await shot('pptx-tablePicker-grid');
  await move(menu+button('绘制表格'));
  assert.equal(await count(),0);
  await cancel();
  assert.equal((await status()).revision,old.revision);
  await open();
  const form='.form-popover form';
  const dimensions=async()=>{
    await mouseClick(menu+button('插入表格…'));
    await wait(form+' input[aria-label="行数"]','custom size');
    await until(()=>evaluate('document.activeElement==='+ui(form+' input[aria-label="行数"]')),'focus row count');
  };
  await dimensions();
  await cancel();await waitForForm();
  assert.equal((await status()).cursor,old.cursor);
  await open();
  await commit('24-custom',async()=>{
    await dimensions();
    await evaluate('(()=>{const f='+ui(form)+';f.querySelector("[aria-label=行数]").value="2";f.querySelector("[aria-label=列数]").value="5";f.requestSubmit()})()');
    await waitForForm();
  },async(_,after)=>{
    const [t]=after;
    assert.equal(t.cells.length,2);assert.equal(t.columns.length,5);
    return t;
  },true);
  await open();
  await commit('32-grid',()=>mouseClick(tile),async(_,after)=>{
    const [t]=after;
    assert.equal(t.cells.length,3);assert.equal(t.columns.length,4);
    assert.equal(await evaluate('document.activeElement==='+ui(cell(n,t.id,0,0))),true);
    for(const key of ['表格工具','表格样式']) await wait(ribbon+'[role=tab][aria-label="'+key+'"]',key);
    for(const corner of ['nw','ne','sw','se']) await wait(table(n,t.id)+' .office-slide-resize-handle[data-direction="'+corner+'"]',corner);
    const fill=await evaluate('getComputedStyle('+ui(cell(n,t.id,0,0))+').backgroundColor');
    assert.equal(fill,'rgb(79, 129, 189)');
    await tab('表格样式');await nextFrame();
    assert.ok(await evaluate('document.querySelectorAll("'+ribbon+'.office-mini-table").length>=2'));
    return {t,fill};
  },true);
  await open();
  await mouseClick(menu+'[data-accent="accent2"]');
  await commit('23-content',()=>mouseClick(menu+button('插入内容型表格')),async(_,after)=>{
    const [t]=after;
    assert.deepEqual(t.cells[0].map(c=>c[0]),['项目','负责人','日期','状态']);
    assert.ok(t.cells[0].every(c=>c[1]==='accent2'));
    return t;
  });
  await commit('23-edit',async()=>{
    const td=page(n)+' td[data-slide-cell$=":1:1"]';
    await evaluate(ui(td)+'.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
    const edit=td+slideTextEditor;
    await wait(edit,'edit data in the native sample table');
    await evaluate(selectSlideText(ui(edit),0,2));
    await call('Input.insertText',{text:'测试组'});
    await commitSlideText(context);
  },async(before,after)=>{
    const edited=structuredClone(before);
    edited[0].cells[1][1][0]='测试组';
    assert.deepEqual(after,edited);
    return {cell:after[0].cells[1][1]};
  });
  await finish(['U-D02','U-D23','U-D24','U-D32']);
}

export const tableTrackFixtures=['pptx-07-tables-and-charts.pptx'];
const trackTable=shapes=>shapes.find(t=>t.id==='5');
const trackCell=(r,c)=>cell(1,'5',r,c);
const trackFrame=table(1,'5');
function trackPointer(context) {
  const {ui,evaluate,until,mouseClick}=context;
  const {mouse,box,wait,nextFrame}=pptxGuideDesktopDriver(context);
  const select=async(r,c)=>{
    await mouseClick(trackCell(r,c));
    await wait(ribbon+'[aria-label="表格工具"]','selected table');
    await nextFrame();
  };
  const range=async(r,c,y,x)=>{
    const a=await box(trackCell(r,c)), b=await box(trackCell(y,x));
    const pt=q=>({x:q.x+q.width*.67,y:q.y+q.height*.63});
    await mouse('mousePressed',pt(a));
    await mouse('mouseMoved',pt(b));
    await wait(trackFrame+' [data-slide-cell-range-preview]','preview range');
    await mouse('mouseReleased',pt(b));
    await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(trackFrame+' [data-slide-cell-range]')+').length==='+((1+Math.abs(r-y))*(1+Math.abs(c-x)))),'activate range');
    await nextFrame();
  };
  const visible=async selector=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)');
  return {mouse,box,select,range,visible};
}
const tableLines=t=>t.rows.map(r=>r.cells.map(c=>Object.fromEntries(Object.entries(c.borders??{}).map(([side,v])=>[side,
  v.kind==='none'?'none':[v.width,v.color,v.dash??'solid']]))));
const svgLine=key=>trackFrame+' [data-slide-table-border="'+key+'"]';

export async function checkPptxTableBordersDesktop(context) {
  const {ui,evaluate,mouseClick,shot}=context;
  const {select,range,visible}=trackPointer(context);
  const {wait,tab,tool,commit,finish,status,nextFrame}=await tableDriver(context,'tableBorders',tableTrackFixtures[0],1,shapes=>tableLines(trackTable(shapes)));
  await select(1,1);
  const weights=[.25,.5,.75,1,1.5,2.25,3,4.5,6];
  const modes=['无框线','所有框线','外侧框线','内部框线','上框线','下框线','左框线','右框线','内部横框线','内部竖框线','斜下框线','斜上框线'];
  const checks=['ThBLvRdu','ThBLvR','TBLR','hv','T','B','L','R','h','v','d','u'];
  const menu='.slide-table-pen-list ';
  for(let i=0;i<modes.length;i++) {
    await range(2,2,1,1);
    await tab('表格样式');
    const rev=(await status()).revision;
    const width=weights[(i+weights.length-1)%weights.length];
    if(i) {
      await tool('画笔粗细');
      const item=menu+button(width+' 磅');
      await wait(item,'pen weight '+width);
      const samples=await evaluate('Array.from(document.querySelectorAll("'+menu+'line"),line=>parseFloat(getComputedStyle(line).strokeWidth))');
      assert.deepEqual(samples.map(v=>Math.round(v*750)/1000),weights);
      if(i>1)assert.ok(await visible(menu+button(weights[(i-2)%weights.length]+' 磅')+'[aria-checked=true]'));
      if(i===1)await shot('pptx-tableBorders-weights');
      await mouseClick(item);
      await nextFrame();
    }
    assert.equal((await status()).revision,rev);
    await tool('应用到边框');
    const item=action(modes[i]);
    await wait(item,'border menu '+modes[i]);
    if(!i) {
      for(const label of modes)assert.ok(await visible(action(label)));
      await shot('pptx-tableBorders-menu');
    }
    await commit('M'+(27+i),()=>mouseClick(item),async(before,after)=>{
      const expected=structuredClone(before), value=i?[width,'#20373B','solid']:'none';
      const targets=[];
      for(const kind of checks[i]) {
        if('du'.includes(kind)) {
          for(const r of [1,2])for(const c of [1,2]) {
            expected[r][c][kind==='u'?'diagonalUp':'diagonalDown']=value;
            targets.push('diag-'+(kind==='u'?'up':'down')+':'+r+':'+c);
          }
        } else if('ThB'.includes(kind)) {
          const r=1+'ThB'.indexOf(kind);
          for(const c of [1,2]) {
            expected[r-1][c].bottom=value;
            expected[r][c].top=value;
            targets.push('h:'+r+':'+c);
          }
        } else {
          const c=1+'LvR'.indexOf(kind);
          for(const r of [1,2]) {
            expected[r][c-1].right=value;
            expected[r][c].left=value;
            targets.push('v:'+r+':'+c);
          }
        }
      }
      assert.deepEqual(after,expected);
      const shown=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(trackFrame+' [data-slide-table-border]')+'),el=>[el.dataset.slideTableBorder,parseFloat(getComputedStyle(el).strokeWidth)])');
      for(const id of targets)assert.equal(shown.some(([k])=>k===id),!!i,id);
      if(i===11)assert.ok(shown.some(([k])=>k==='diag-down:1:1'));
      return {mode:modes[i],value,targets,shown:shown.filter(([k])=>targets.includes(k))};
    });
  }
  await finish(Array.from({length:21},(_,i)=>'U-M'+(27+i)));
}

function tableTracks(shapes) {
  const t=trackTable(shapes);
  return {bounds:t.bounds,cols:t.columns.map(c=>c.width),rows:t.rows.map(r=>r.height),
    cells:t.rows.map(r=>r.cells.map(c=>[c.text??'',!!c.horizontalMerge,!!c.verticalMerge,c.columnSpan??1,c.rowSpan??1])),
    lines:tableLines(t)};
}
export async function checkPptxTableMergeDesktop(context) {
  const {ui,evaluate,mouseClick,waitForForm,until}=context;
  const {select,range,visible}=trackPointer(context);
  const {wait,tab,tool,commit,finish,status,cancel}=await tableDriver(context,'tableMerge',tableTrackFixtures[0],1,tableTracks);
  const merge=ribbon+button('合并所选单元格');
  await select(1,1);
  await tab('表格工具');
  assert.ok(await evaluate(ui(merge)+'.disabled'));
  await range(1,1,1,2);
  assert.ok(!await evaluate(ui(merge)+'.disabled'));
  await commit('M48',()=>tool('合并所选单元格'),async(before,after)=>{
    assert.equal(before.cells[1][1][0],'42');assert.equal(before.cells[1][2][0],'2');
    assert.equal(after.cells[1][1][0],'42\n2');assert.equal(after.cells[1][1][3],2);
    assert.ok(after.cells[1][2][1]);assert.deepEqual(after.rows,before.rows);
    assert.deepEqual(after.cols,before.cols);
    const lines=await evaluate('Array.from('+ui(trackCell(1,1))+'.querySelectorAll(".slide-table-paragraph"),e=>e.textContent)');
    assert.deepEqual(lines,['42','2']);
    assert.equal(await visible(svgLine('v:1:2')),false);
    return {lines,heights:after.rows};
  },true);
  await wait(trackCell(1,2),'restore Alarms');
  assert.equal(await evaluate(ui(trackCell(1,2))+'.textContent.trim()'),'2');
  await select(2,1);
  await tab('表格工具');
  const form='.form-popover form';
  const initial=(await status()).revision;
  await tool('拆分单元格');
  await wait(form,'split form');
  assert.deepEqual(await evaluate('Array.from('+ui(form)+'.querySelectorAll("input"),el=>el.value)'),['1','2']);
  for(const [rows,columns] of [[0,2],[2,101],[3.2,2],[1,1]]) {
    await evaluate('(()=>{const f='+ui(form)+';f.querySelector("[aria-label=行数]").value="'+rows+'";f.querySelector("[aria-label=列数]").value="'+columns+'";f.requestSubmit()})()');
    await wait(form+' [role=alert]:not([hidden])','invalid split stays in form');
    assert.equal((await status()).revision,initial);
  }
  const cancelButton=form+' '+button('取消');
  await evaluate(ui(cancelButton)+'.scrollIntoView({block:"nearest"})');
  await evaluate('Promise.all('+ui(form)+'.closest(".form-popover").getAnimations().map(a=>a.finished.catch(()=>{}))).then(()=>{})');
  await mouseClick(cancelButton);await waitForForm();
  assert.equal((await status()).revision,initial);
  await commit('M49',async()=>{
    await tool('拆分单元格');
    await wait(form,'split current cell');
    await mouseClick(form+' button[type=submit]');await waitForForm();
  },async(before,after)=>{
    assert.equal(before.cells[2][1][0],'38');
    assert.deepEqual(after.cells[2].map(c=>c[0]),['Outer Bay','38','','4','Follow-up']);
    assert.deepEqual(before.rows,after.rows);assert.deepEqual(before.bounds,after.bounds);
    assert.equal(before.cols[1],after.cols[1]+after.cols[2]);
    assert.ok(Math.abs(after.cols[1]-after.cols[2])<=1);
    for(const r of [0,1,3,4]) {
      assert.equal(after.cells[r][1][3],2);
      assert.equal(after.cells[r][2][1],true);
    }
    await wait(trackCell(2,2),'split right part');
    return {widths:after.cols,row:after.cells[2]};
  },true);
  await select(1,1);await range(1,1,1,2);await tab('表格工具');
  await commit('M48-save',()=>tool('合并所选单元格'),async(_,after)=> {
    assert.equal(after.cells[1][1][0],'42\n2');return after.cells[1];
  });
  await select(1,1);await tab('表格工具');
  assert.ok(!await evaluate(ui(ribbon+button('拆分合并单元格'))+'.disabled'));
  assert.equal(await visible(ribbon+button('拆分单元格')),false);
  await tab('表格样式');
  await commit('M38',async()=>{await tool('应用到边框');await mouseClick(action('斜上框线'))},async(before,after)=>{
    assert.ok(after.lines[1][1].diagonalUp);
    assert.deepEqual(before.lines[1][2],after.lines[1][2]);
    const line=svgLine('diag-up:1:1');
    await wait(line,'merged upward diagonal');
    const rect=await evaluate(ui(line)+'.getBoundingClientRect().toJSON()');
    const box=await evaluate(ui(trackCell(1,1))+'.getBoundingClientRect().toJSON()');
    assert.ok(Math.abs(rect.width-box.width)<2&&Math.abs(rect.height-box.height)<2);
    assert.ok(await evaluate(ui(line)+'.y1.baseVal.value > '+ui(line)+'.y2.baseVal.value'));
    return {rect,box};
  });
  await finish(['U-M08','U-M48','U-M49','U-M38']);
  await until(()=>visible(svgLine('diag-up:1:1')),'retain merged diagonal');
}

export async function checkPptxTableInsertDesktop(context) {
  const {select}=trackPointer(context);
  const describe=shapes=>{
    const t=trackTable(shapes);
    return {...tableTracks(shapes),styles:t.rows.map(r=>r.cells.map(c=>[c.fill??null,c.verticalAlignment??null,
      c.marginLeft??null,c.marginTop??null,c.marginRight??null,c.marginBottom??null]))};
  };
  const {tab,tool,commit,finish}=await tableDriver(context,'tableInsert',tableTrackFixtures[0],1,describe);
  for(const [i,label] of ['向上插入行','向下插入行','向左插入列','向右插入列'].entries()) {
    const row=i<2, pos=1+i%2;
    await select(1,1);
    await tab('表格工具');
    await commit('M0'+(i+4),()=>tool(label),async(before,after)=>{
      const check=structuredClone(before.cells);
      const blank=['',false,false,1,1];
      if(row){
        check.splice(pos,0,Array(4).fill(blank));
        assert.deepEqual(after.styles[pos],before.styles[1]);
        assert.deepEqual(after.cols,before.cols);
        assert.equal(after.rows[pos],before.rows[1]);
        assert.equal(after.bounds.height,before.bounds.height+before.rows[1]);
      } else {
        check.forEach(r=>r.splice(pos,0,blank));
        for(let r=0;r<5;r++)assert.deepEqual(after.styles[r][pos],before.styles[r][1]);
        assert.deepEqual(before.rows,after.rows);
        assert.deepEqual(before.bounds,after.bounds);
        assert.equal(after.cols[1]+after.cols[2],before.cols[1]);
      }
      assert.equal(before.bounds.width,after.bounds.width);
      assert.deepEqual(after.cells,check);
      return {label,pos,rows:after.rows,cols:after.cols,bounds:after.bounds};
    },i!==3);
  }
  await finish(['U-M04','U-M05','U-M06','U-M07']);
}

export async function checkPptxTablePenDesktop(context) {
  const {ui,evaluate,mouseClick,until,valueOf,shot}=context;
  const {select,mouse,box,visible}=trackPointer(context);
  const {wait,tab,tool,commit,finish,status,cancel,nextFrame}=await tableDriver(context,'tablePen',tableTrackFixtures[0],1,shapes=>tableLines(trackTable(shapes)));
  const layer=trackFrame+' .office-slide-table-tool', menu='.slide-table-pen-list ';
  const weights=[.25,.5,.75,1,1.5,2.25,3,4.5,6];
  const zoom=async percent=>{
    await valueOf('.slide-status-tools input[data-zoom]',percent+'%');
    await until(()=>evaluate(ui('.slide-status-tools input[data-zoom]')+'.value=== "'+percent+'%"'),'set '+percent+'% zoom');
    await nextFrame();
  };
  const segment=async(r,c,side)=>{
    const b=await box(trackCell(r,c));
    const point=side==='diagonalDown'?{x:b.left+b.width*.3,y:b.top+b.height*.3}:
      {x:side==='left'?b.left+.7:b.right-.7,y:b.top+b.height/2};
    const key=side==='diagonalDown'?side+':'+r+':'+c:'column:'+(side==='left'?c:c+1)+':'+r;
    await mouse('mouseMoved',point);
    await wait(layer+'[data-table-tool-edge="'+key+'"]','identify '+key);
    await mouse('mousePressed',point);await mouse('mouseReleased',point);
  };
  await zoom(90);
  await select(1,1);await tab('表格样式');
  const initial=await status();
  await tool('画笔线型');
  await wait(menu+button('虚线'),'line styles');
  const dashes=await evaluate('Array.from(document.querySelectorAll("'+menu+'line"),l=>l.getAttribute("stroke-dasharray"))');
  assert.deepEqual(dashes,[null,'7 3','2 3','7 3 2 3']);
  await shot('pptx-tablePen-styles');
  await mouseClick(menu+button('虚线'));
  await nextFrame();
  await valueOf(ribbon+'input[type=color][aria-label="画笔颜色"]','#7e084c');
  await nextFrame();
  assert.equal((await status()).revision,initial.revision);
  assert.equal(await visible(layer),false);
  await tool('绘制边框');
  await wait(layer+'[data-table-tool=border]','pen');
  await tool('绘制边框');
  await until(async()=>!await visible(layer),'toggle off');
  await tool('绘制边框');
  const widths=async()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(trackFrame+' [data-slide-table-border]')+'),el=>[el.dataset.slideTableBorder,parseFloat(getComputedStyle(el).strokeWidth)])');
  const targets=[];
  for(const [i,width] of weights.entries()){
    const r=1+Math.floor(i/3), c=i%3;
    const edge='v:'+r+':'+(c+1);
    targets.push(edge);
    await tool('画笔粗细');
    await wait(menu+button(width+' 磅'),'weight');
    await mouseClick(menu+button(width+' 磅'));
    await nextFrame();
    await wait(layer+'[data-table-tool=border]','keep pen active');
    await tool('画笔粗细');
    await wait(menu+button(width+' 磅')+'[aria-checked=true]','selected weight '+width);
    await mouseClick(menu+button(width+' 磅'));
    await wait(layer+'[data-table-tool=border]','keep weight');
    await commit('M'+(39+i),()=>segment(r,c,'right'),async(before,after)=>{
      const copy=structuredClone(before);
      copy[r][c].right=copy[r][c+1].left=[width,'#7E084C','dash'];
      assert.deepEqual(after,copy);
      const stroke=Object.fromEntries(await widths())[edge];
      assert.ok(stroke>0);
      return {r,c,width,stroke};
    });
  }
  const measure=async percent=>{
    const lines=Object.fromEntries(await widths());
    const values=targets.map(id=>lines[id]);
    for(let i=0;i<9;i++)assert.ok(Math.abs(values[i]/weights[i]-values[3])<.015,percent+' '+JSON.stringify(values));
    return values;
  };
  const large=await measure(90);
  for(const [side,c] of [['diagonalDown',1],['left',0]]) {
    await commit('M25-draw-'+side,()=>segment(1,c,side),async(before,after)=>{
      const copy=structuredClone(before);copy[1][c][side]=[6,'#7E084C','dash'];assert.deepEqual(after,copy);return copy[1][c];
    });
  }
  await cancel();
  await until(async()=>!await visible(layer),'Esc pen');
  await tool('擦除边框');
  for(const [side,c] of [['diagonalDown',1],['left',0]]) {
    await commit('M25-erase-'+side,()=>segment(1,c,side),async(before,after)=>{
      const copy=structuredClone(before);copy[1][c][side]='none';assert.deepEqual(after,copy);return copy[1][c];
    });
  }
  await cancel();
  await until(async()=>!await visible(layer),'Esc eraser');
  await zoom(60);
  const small=await measure(60);
  for(let i=0;i<9;i++)assert.ok(Math.abs(large[i]/small[i]-1.5)<.02,JSON.stringify({large,small}));
  await finish(['U-M24','U-M25',...weights.map((_,i)=>'U-M'+(39+i))],{large,small,weights,dashes});
}

export const tableOptionFixtures=['regressions/table-styles/pptx-76-rtl-table-style-layers.pptx'];
export async function checkPptxTableOptionsDesktop(context) {
  const {ui,evaluate,mouseClick,until,shot}=context;
  const captions=['标题行','末行','隔行底色','隔列底色','首列','末列'];
  const names=['firstRow','lastRow','bandedRows','bandedColumns','firstColumn','lastColumn'];
  const medium='{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}',plain='{5940675A-B579-460E-94D1-54222C63F5DA}';
  const source='{76A140E5-9A47-40FE-8E93-AEB739DBEB90}';
  const describe=shapes=>{
    const t=shapes.find(t=>t.id==='6');
    return {flags:names.map(field=>!!t[field]),styleId:t.styleId,
      cells:t.rows.map(r=>r.cells.map(c=>[c.text,c.fill?.kind??'',Object.keys(c.borders??{})]))};
  };
  const {tab,tool,commit,finish,wait,nextFrame,cancel,current}=await tableDriver(context,'tableOptions',tableOptionFixtures[0].split('/').pop(),1,describe);
  const frame=table(1,'6');
  const check=i=>ribbon+'input[type=checkbox][aria-label="'+captions[i]+'"]';
  const checked=async()=>Promise.all(captions.map((_,i)=>evaluate(ui(check(i))+'.checked')));
  const appearance=()=>evaluate('Array.from('+ui(frame)+' .querySelectorAll("tr"),row=>Array.from(row.cells,c=>getComputedStyle(c).backgroundColor))');
  const grid=()=>evaluate('Array.from('+ui(frame)+'.querySelectorAll("[data-slide-table-border]"),e=>[e.dataset.slideTableBorder,e.getAttribute("stroke")])');
  const at=(colors,i)=>[colors[0][1],colors[4][1],colors[1][1],colors[1][1],colors[1][0],colors[1][4]][i];
  const measure=async()=>({flags:await checked(),colors:await appearance(),grid:await grid()});
  await mouseClick(cell(1,'6',1,1));
  await tab('表格样式');
  await nextFrame();
  assert.deepEqual(await checked(),Array(6).fill(true));
  const original=await current();
  const before=await measure();
  assert.equal(before.colors[0][4],'rgb(200, 64, 85)');
  assert.equal(before.colors[0][0],'rgb(74, 121, 175)');
  assert.equal(before.colors[1][1],'rgb(118, 193, 167)');
  const menu='.slide-table-style-list ';
  const card=id=>'.office-mini-table[data-table-style="'+id+'"]';
  const open=async(id)=>{
    await tool('更多表格样式');
    await wait(menu+card(id)+'[aria-pressed=true]','selected style '+id);
    assert.equal(await evaluate('document.querySelectorAll("'+menu+'.office-mini-table").length'),5);
    assert.equal(await evaluate('document.querySelectorAll("'+menu+'.office-mini-table > span").length'),100);
    await nextFrame();
  };
  await open(source);await shot('pptx-tableOptions-gallery');await cancel();
  const snapshots=[];
  for(const i of [0,1,3,2,4,5]) {
    const state=await measure();
    await commit('M'+(16+i),()=>mouseClick(check(i)),async(old,after)=>{
      const expected=structuredClone(old);expected.flags[i]=false;
      assert.deepEqual(after,expected);
      const actual=await measure();
      assert.deepEqual(actual.flags,after.flags);
      assert.notEqual(at(actual.colors,i),at(state.colors,i),'region '+captions[i]);
      assert.equal(actual.colors[2][2],'rgba(0, 0, 0, 0)');
      snapshots.push({label:captions[i],colors:actual.colors,flags:actual.flags});
      return {from:at(state.colors,i),to:at(actual.colors,i)};
    });
  }
  const preset=async(name,id,prior)=>{
    await commit(name,async()=>{await open(prior);await mouseClick(menu+card(id))},async(old,after)=>{
      assert.deepEqual(after,{...old,styleId:id});
      assert.deepEqual(await checked(),old.flags);
      return measure();
    });
  };
  await preset('M15',plain,source);
  await preset('M15-blue',medium,plain);
  for(const i of [0,2]){
    await commit('M22-flag-'+i,()=>mouseClick(check(i)),async(before,after)=>{
      assert.equal(after.flags[i],true);return after.flags;
    });
  }
  const blue=await measure();
  assert.notEqual(blue.colors[0][0],blue.colors[1][0]);
  assert.notEqual(blue.colors[1][1],blue.colors[2][1]);
  await mouseClick(cell(1,'6',1,3));await tab('表格样式');
  await commit('M22-cell',()=>tool('清除本格填充与边框'),async(old,after)=>{
    const expected=structuredClone(old);expected.cells[1][3][1]='';
    assert.deepEqual(after,expected);return after.cells[1][3];
  },true);
  await commit('M22-direct',()=>tool('清除直接样式'),async(old,after)=>{
    assert.equal(after.styleId,medium);assert.deepEqual(after.flags,old.flags);
    assert.ok(after.cells.flat().every(c=>!c[1]&&!c[2].length));return measure();
  },true);
  await commit('M22',()=>tool('清除表格样式'),async(old,after)=>{
    assert.equal(after.styleId,plain);assert.deepEqual(after.flags,Array(6).fill(false));
    assert.ok(after.cells.flat().every(c=>!c[1]&&!c[2].length));
    assert.deepEqual(after.cells.flat().map(c=>c[0]),original.cells.flat().map(c=>c[0]));
    const cleared=await measure();
    assert.notDeepEqual(cleared.grid,blue.grid);
    assert.equal(cleared.colors[0][0],cleared.colors[1][0]);
    assert.equal(cleared.colors[1][0],cleared.colors[2][0]);
    return cleared;
  });
  await finish(Array.from({length:8},(_,i)=>'U-M'+(15+i)),{snapshots,before,blue});
  await until(async()=>!(await current()).flags.some(Boolean),'reopen unstyled grid');
}

function cellProperties(shapes) {
  const t=trackTable(shapes);
  return {order:shapes.map(shape=>shape.id),bounds:t.bounds,rows:t.rows.map(r=>r.height),
    cells:t.rows.map(r=>r.cells.map(c=>({text:c.text,rotation:c.textDirection??'horizontal',anchor:c.verticalAlignment??null,
      alignment:c.textBody?.paragraphs[0]?.alignment??'left',size:c.textBody?.paragraphs[0]?.runs[0]?.fontSize??null,
      margins:[c.marginLeft,c.marginRight,c.marginTop,c.marginBottom].map(v=>v??null)})))};
}

export async function checkPptxTablePositionDesktop(context) {
  const {ui,evaluate,mouseClick,until,shot}=context;
  const {select,mouse,box,visible}=trackPointer(context);
  const {wait,tab,tool,commit,finish,status,nextFrame}=await tableDriver(context,'tablePosition',tableTrackFixtures[0],1,cellProperties);
  const merge=ribbon+button('合并所选单元格');
  await select(0,1);await tab('表格工具');
  const b=await box(trackCell(0,1));
  const point={x:b.left+b.width*.33,y:b.bottom},end={x:point.x,y:point.y+16};
  const actual=await evaluate('document.elementFromPoint('+point.x+','+point.y+')?.closest("[data-table-edge]")?.dataset.tableEdge');
  assert.equal(actual,'row');
  await commit('M09',async()=>{
    await mouse('mousePressed',point);await mouse('mouseMoved',end);
    await wait(trackFrame+' .office-slide-table-edge-preview[data-table-edge=row]','drag header row only');
    await mouse('mouseReleased',end);
  },async(before,after)=>{
    assert.ok(after.rows[0]>before.rows[0]);
    assert.deepEqual(after.cells,before.cells);
    assert.equal(await visible(trackFrame+' [data-slide-cell-range]'),false);
    assert.equal(await evaluate(ui(merge)+'.disabled'),true);
    const old=await status();
    await evaluate(ui(merge)+'.click()');
    assert.equal((await status()).revision,old.revision);
    return {before:before.rows,after:after.rows};
  },true);
  await select(1,0);await tab('表格工具');
  const pressed=label=>evaluate(ui(ribbon+button(label))+'.ariaPressed');
  const position=()=>box(trackCell(1,0)+' .slide-table-paragraph span');
  const left=await position();
  await commit('M11-h',()=>tool('居中'),async(before,after)=>{
    const expected=structuredClone(before);expected.cells[1][0].alignment='center';
    assert.deepEqual(after,expected);
    const center=await position();
    assert.ok(center.x-left.x>15);
    assert.equal(await pressed('居中'),'true');
    return {left,center};
  });
  await commit('M11-top',()=>tool('顶端对齐'),async(before,after)=>{
    assert.equal(after.cells[1][0].anchor,'top');
    assert.equal(await pressed('居中'),'true');
    return position();
  });
  const top=await position();
  await commit('M11-v',()=>tool('垂直居中'),async(before,after)=>{
    const expected=structuredClone(before);expected.cells[1][0].anchor='middle';
    assert.deepEqual(after,expected);
    const middle=await position();
    assert.ok(middle.y>top.y+1,JSON.stringify({top,middle}));
    assert.equal(await pressed('居中'),'true');
    assert.equal(await pressed('垂直居中'),'true');
    return {top,middle};
  });
  await select(1,0);await tab('表格工具');await nextFrame();
  await commit('M14-align',async()=>{
    await tool('整表对齐');await mouseClick(action('左对齐'));
  },async(before,after)=>{
    assert.ok(before.bounds.x>0);
    const expected=structuredClone(before);expected.bounds.x=0;
    assert.deepEqual(after,expected);
    return {old:before.bounds,new:after.bounds};
  });
  for(const up of [false,true]){
    await tab('表格工具');
    await commit(up?'M14-up':'M14-down',()=>tool(up?'上移一层':'下移一层'),async(before,after)=>{
      const expected=structuredClone(before);
      const [table]=expected.order.splice(expected.order.indexOf('5'),1);
      expected.order.splice(up?4:3,0,table);
      assert.deepEqual(after,expected);
      return after.order;
    });
  }
  await shot('pptx-tablePosition-order');
  await finish(['U-M09','U-M11','U-M14']);
}

export async function checkPptxTableMarginsDesktop(context) {
  const {ui,evaluate,mouseClick,waitForForm}=context;
  const {select,range}=trackPointer(context);
  const {tab,tool,commit,finish,wait}=await tableDriver(context,'tableMargins',tableTrackFixtures[0],1,cellProperties);
  const presets=[['无',0,0,0,0],['窄',1,1,3.6,1.8],['宽',4,3,14.4,7.2],['正常',4,3,7.2,3.6]];
  for(const [label,r,c,x,y] of presets) {
    await select(r,c);await tab('表格工具');
    await commit('M13-'+label,async()=>{
      await tool('预设边距');await mouseClick(action(label));
    },async(before,after)=>{
      const expected=structuredClone(before);expected.cells[r][c].margins=[x,x,y,y];
      assert.deepEqual(after,expected);return {r,c,margins:after.cells[r][c].margins};
    });
  }
  await select(1,1);await range(2,2,1,1);await tab('表格工具');
  await commit('M13-custom',async()=>{
    await tool('单元格边距');
    const form='.form-popover form';
    await wait(form,'custom margins');
    await evaluate('(()=>{const f='+ui(form)+';Array.from(f.querySelectorAll("input"),(el,i)=>el.value=[1,3,5,7][i]);f.requestSubmit()})()');
    await waitForForm();
  },async(before,after)=>{
    const expected=structuredClone(before);
    for(const r of [1,2])for(const c of [1,2])expected.cells[r][c].margins=[1,3,5,7];
    assert.deepEqual(after,expected);
    return after.cells[1][1];
  });
  await finish(['U-M13']);
}

export async function checkPptxTableTextDesktop(context) {
  const {ui,evaluate,mouseClick,until,shot,call,mousePoint,waitForForm,valueOf}=context;
  const {select,mouse,visible,box}=trackPointer(context);
  const read=shapes=>trackTable(shapes).rows.map(r=>r.cells.map(c=>c.textBody.paragraphs.flatMap(p=>p.runs.map(run=>({
    text:run.text,color:run.color??null,line:run.textOutline?.kind??null,width:run.textOutline?.width??null,
    effects:(run.textEffects??[]).map(effect=>effect.type),
  })))));
  const {wait,tab,tool,commit,finish,status,cancel,nextFrame}=await tableDriver(context,'tableText',tableTrackFixtures[0],1,read);
  const right=async point=>{
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await nextFrame();
  };
  const border=()=>until(()=>evaluate('(()=>{const e='+ui(trackFrame+' .office-slide-move-border > rect')+';const b=e?.getBoundingClientRect();if(!b)return;'+
    'return [[.23,0],[.66,1],[1,.27],[0,.58]].map(([x,y])=>({x:b.x+x*b.width,y:b.y+y*b.height})).find(p=>document.elementFromPoint(p.x,p.y)===e)})()'),'table border');
  const target=trackCell(1,0), initial=await status();
  await select(1,0);
  for(const key of ['表格工具','表格样式'])await wait(ribbon+'[role=tab][aria-label="'+key+'"]',key);
  await right(await mousePoint(target));
  await wait(action('向上插入行'),'cell context');
  await shot('pptx-tableText-cell');
  await cancel();
  const frame=await border();
  await right(frame);
  await wait(action('删除对象'),'whole table context');
  assert.equal(await visible(action('向上插入行')),false);
  await shot('pptx-tableText-frame');
  await cancel();
  await tab('表格样式');
  const glyph=target+' .slide-table-paragraph span';
  const point=await mousePoint(glyph);
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:2});
  const editor=target+slideTextEditor;
  await wait(editor,'double click cell text');
  await evaluate(selectSlideText(ui(editor),0,5));
  await nextFrame();
  await right(await mousePoint(glyph));
  await wait(action('清除文字格式'),'text context');
  assert.equal(await visible(action('删除行')),false);
  assert.equal(await visible(action('删除对象')),false);
  await shot('pptx-tableText-text');
  await cancel();
  for(let n=0;n<3&&await visible(editor);n++){await cancel();await nextFrame()}
  assert.equal(await visible(editor),false);
  assert.ok(await visible(trackFrame+'.office-active-object'));
  assert.equal((await status()).revision,initial.revision);
  await select(1,0);await tab('表格样式');
  await commit('M26-cell',()=>tool('紫色艺术字'),async(before,after)=>{
    const expected=structuredClone(before);
    expected[1][0]=[{text:'North Pier',color:'#9A76C2',line:'solid',width:1,effects:['outerShdw']}];
    assert.deepEqual(after,expected);
    return after[1][0];
  });
  await commit('M26-clear',()=>tool('清除艺术字样式'),async(before,after)=>{
    const run=after[1][0][0];
    assert.equal(run.color,null);assert.equal(run.line,'none');assert.deepEqual(run.effects,[]);
    return run;
  });
  const form='.form-popover form';
  for(const [i,label] of ['更多艺术字设置','文字轮廓','文字效果'].entries()){
    await commit('M26-form-'+i,async()=>{
      await tool(label);
      await wait(form,label);
      if(i===1)await valueOf(form+' input[type=number]','2');
      await evaluate(ui(form)+'.requestSubmit()');await waitForForm();
    },async(before,after)=>{
      const run=after[1][0][0];
      if(i===0)assert.equal(run.color,'#27679D');
      if(i===1)assert.equal(run.width,2);
      if(i===2)assert.deepEqual(run.effects,['outerShdw']);
      return run;
    });
  }
  const outer=await border();await mouse('mousePressed',outer);await mouse('mouseReleased',outer);
  await tab('表格样式');
  await commit('M26-all',()=>tool('橙色艺术字'),async(_,after)=>{
    assert.ok(after.flat(2).every(run=>run.color==='#ED913D'&&run.line==='solid'&&run.width===1));
    return {cells:after.flat().length};
  });
  await select(1,0);await tab('表格样式');
  await evaluate(ui(target)+'.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
  await wait(editor,'restore text editing');
  await evaluate(selectSlideText(ui(editor),0,5));
  await nextFrame();
  await commit('M26-part',()=>tool('蓝色艺术字'),async(before,after)=>{
    const local=after[1][0];
    assert.deepEqual(local.map(run=>[run.text,run.color]),[['North','#27679D'],[' Pier','#ED913D']]);
    assert.deepEqual(before[1][1],after[1][1]);
    return local;
  });
  await finish(['U-M01','U-M26']);
}

export async function checkPptxTableDirectionDesktop(context) {
  const {ui,evaluate,valueOf}=context;
  const {select,range}=trackPointer(context);
  const {tab,commit,finish,nextFrame}=await tableDriver(context,'tableDirection',tableTrackFixtures[0],1,cellProperties);
  const td=trackCell(1,0),control=ribbon+'select[aria-label="单元格文字方向"]';
  await select(1,0);await tab('表格工具');
  const values=['horizontal','vertical','vertical270','eastAsianVertical','mongolianVertical','wordArtVertical','wordArtVerticalRtl'];
  assert.deepEqual(await evaluate('Array.from('+ui(control)+'.options,o=>o.value)'),values);
  assert.equal(await evaluate(ui(ribbon+'input[aria-label="字号"]')+'.value'),'17');
  assert.match(await evaluate('getComputedStyle('+ui(td+' .slide-table-paragraph span')+').fontFamily'),/Arial/u);
  for(const value of [...values.slice(1),'horizontal']){
    await commit('M12-'+value,()=>valueOf(control,value),async(before,after)=>{
      const expected=structuredClone(before);expected.cells[1][0].rotation=value;
      assert.deepEqual(after,expected);
      const mode=await evaluate('getComputedStyle('+ui(td+' .slide-table-cell-content')+').writingMode');
      assert.equal(mode,value==='horizontal'?'horizontal-tb':['vertical270','mongolianVertical'].includes(value)?'vertical-lr':'vertical-rl');
      return {value,mode};
    });
    if(value==='vertical'){
      await range(1,0,1,1);await tab('表格工具');await nextFrame();
      assert.equal(await evaluate(ui(control)+'.value'),'');
      await select(1,0);await tab('表格工具');
    }
  }
  await commit('M12-size',()=>enterSlideFormat(context,ribbon+'input[aria-label="字号"]','70'),async(before,after)=>{
    assert.equal(after.cells[1][0].size,70);
    assert.deepEqual(after.rows,before.rows);
    const sizes=await evaluate('(()=>{const c='+ui(td)+';return [c.getBoundingClientRect().height,c.querySelector("span").getBoundingClientRect().height]})()');
    assert.ok(sizes[1]>sizes[0],JSON.stringify(sizes));
    return sizes;
  });
  await finish(['U-M12']);
}

export const tableAppearanceFixtures=[...tableTrackFixtures,'pptx-73-shape-picture-fill-source.png'];
export async function checkPptxTableAppearanceDesktop(context) {
  const {ui,evaluate,mouseClick,until,waitForForm,project,hit}=context;
  const {select}=trackPointer(context);
  const read=shapes=>{
    const t=trackTable(shapes);
    return {cells:t.rows.map(row=>row.cells.map(cell=>{
      const f=cell.fill;
      if(!f)return null;
      if(f.kind==='gradient')return [f.kind,f.angle,f.stops.map(s=>[s.position,s.color])];
      if(f.kind==='pattern')return [f.kind,f.preset,f.foreground.color,f.background.color];
      if(f.kind==='image')return [f.kind,f.mode,f.relationshipId,f.partPath];
      return [f.kind,f.color??null];
    })),effects:(t.tableEffects??[]).map(e=>[e.type,e.distance,e.radius,e.color??e.startOpacity,e.endPosition??null])};
  };
  const {tab,tool,commit,finish,wait}=await tableDriver(context,'tableAppearance',tableTrackFixtures[0],1,read);
  const form='.form-popover form',picture=join(project,tableAppearanceFixtures[1]);
  const submit=async(label,effect=false)=>{
    if(effect){
      await tool('表格效果');
      await mouseClick('.menu '+button(label));
    }else await tool(label);
    await wait(form,label);
    await evaluate(ui(form)+'.requestSubmit()');
    await waitForForm();
  };
  const pick=async()=>{
    await tool('单元格图片填充');
    const picker='.path-picker[open]';
    const address=ui(picker+' .path-picker-toolbar input');
    const row=ui(picker+' .path-picker-row[data-path='+JSON.stringify(picture)+']');
    await wait(picker+' .path-picker-toolbar input','choose cell picture');
    await evaluate('(()=>{const input='+address+',target='+JSON.stringify(project)+';if(input.value!==target){input.value=target;input.form.requestSubmit()}})()');
    await until(()=>evaluate(row+'?.closest("[aria-busy]")?.getAttribute("aria-busy")==="false"'),'table picture source');
    await evaluate(row+'.click()');
    await hit('place cell picture',picker+' .path-picker-accept:not(:disabled)');
    await until(()=>evaluate('!'+ui(picker)),'cell picture chosen');
  };
  const specs=[
    ['单元格渐变',['gradient',0,[[0,'#204984'],[100,'#76BAD2']]],'linear-gradient'],
    ['单元格图案',['pattern','cross','#296454','#F3D98B'],'data:image/svg'],
    ['单元格图片填充',['image','stretch'],'data:image/png'],
  ];
  for(const [c,[label,fill,paint]] of specs.entries()){
    await select(1,c);await tab('表格样式');
    await commit('M23-'+fill[0],c===2?pick:()=>submit(label),async(before,after)=>{
      const local=after.cells[1][c];
      assert.deepEqual(local.slice(0,fill.length),fill);
      const expected=structuredClone(before);expected.cells[1][c]=local;
      assert.deepEqual(after,expected);
      const css=await until(()=>evaluate('getComputedStyle('+ui(trackCell(1,c))+').backgroundImage.includes('+JSON.stringify(paint)+')'),'render '+label);
      return {r:1,c,local,paint,css};
    });
  }
  await commit('M23-shadow',()=>submit('表格阴影',true),async(before,after)=>{
    assert.deepEqual(after.cells,before.cells);
    assert.deepEqual(after.effects,[['outerShdw',6,8,'#253A56',null]]);
    const css=await evaluate('getComputedStyle('+ui(trackFrame)+').boxShadow');
    assert.notEqual(css,'none');
    return {effects:after.effects,css};
  });
  await commit('M23-reflection',()=>submit('表格倒影',true),async(before,after)=>{
    assert.deepEqual(after.cells,before.cells);
    assert.deepEqual(after.effects,[...before.effects,['reflection',6,2,45,55]]);
    const css=await evaluate('getComputedStyle('+ui(trackFrame+' .slide-table-frame')+').webkitBoxReflect');
    assert.match(css,/below .*linear-gradient/u);
    return {effects:after.effects,css};
  });
  await finish(['U-M23'],{picture:sha(readFileSync(picture))},(changed,before,after,final)=>{
    const [, ,id,path]=final.cells[1][2];
    const slide='ppt/slides/slide1.xml',rels='ppt/slides/_rels/slide1.xml.rels';
    assert.match(id,/^rIdMokrewTable/u);
    assert.match(path,/^ppt\/media\/mokrew-table-.*\.png$/u);
    assert.deepEqual(changed.filter(k=>k!=='[Content_Types].xml').sort(),[slide,rels,path].sort());
    assert.equal(sha(after[path]),sha(readFileSync(picture)));
    const text=k=>Buffer.from(after[k]).toString();
    assert.ok(text(rels).includes('Id="'+id+'"')&&text(rels).includes(path.substring(4)));
    assert.ok(text(slide).includes('r:embed="'+id+'"'));
    assert.match(text(slide),/<a:tblPr\b[^>]*>[\s\S]*?<a:effectLst\b[^>]*><a:outerShdw\b[\s\S]*?<a:reflection\b[\s\S]*?<\/a:effectLst>[\s\S]*?<\/a:tblPr>/u);
  });
}
