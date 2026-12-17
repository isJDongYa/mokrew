import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sha} from './xlsx-function-roundtrip.mjs';

const run=process.env.MOKREW_XLSX_ZOOM_RUN??'standard';
const file=run==='frozen'?'xlsx-06-frozen-panes-merged-grid.xlsx':'xlsx-04-tables-validation-review.xlsx';
export const zoomGeometryFixtures=[file];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const top=name=>'.worksheet-grid-controls button[aria-label="'+name+'"]';
const zoom='.sheet-status-tools .zoom-controls:not([hidden]) input[data-zoom]';
const dialog='dialog.sheet-zoom-dialog:not(.sheet-zoom-warning)[open]';

export async function checkZoomGeometry({openOffice,evaluate,ui,until,mouseClick,hit,activeDocument,host,pressEnter,resize,
  shot,savedChecklistSamples,project,call,valueOf}){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const read=(s,prop='value')=>evaluate(ui(s)+'?.'+prop);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const state=async()=>{
    const {cursor,revision,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {cursor,revision,dirty,sha256:sha(readFileSync(join(project,file)))};
  };
  const trace={run,steps:[]};
  const saveTrace=()=>{
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'zoom-geometry.json'),JSON.stringify(trace,null,2)+'\n');
  };
  const frozenSample=async pct=>{
    const key='freeze'+pct+'-'+trace.steps.length;
    await valueOf(zoom,String(pct));
    await until(async()=>await read(zoom)===pct+'%','frozen scale '+pct);await frames();
    const geometry=await evaluate('(()=>{const g='+ui(grid+' .worksheet-scroll')+',pane=g.parentElement,'+
      'x=getComputedStyle(pane,"::before"),y=getComputedStyle(pane,"::after"),s=g.getBoundingClientRect().width/g.offsetWidth;'+
      'return {width:g.clientWidth,height:g.clientHeight,endX:parseFloat(x.width),endY:parseFloat(y.height),'+
      'vertical:(g.offsetWidth-g.clientWidth)*s,horizontal:(g.offsetHeight-g.clientHeight)*s,'+
      'frozenX:pane.hasAttribute("data-frozen-columns"),frozenY:pane.hasAttribute("data-frozen-rows")}})()');
    const entry={key,pct,...geometry};
    trace.steps.push(entry);await shot('zoom-geometry-'+key);saveTrace();
    console.log('zoom-geometry '+JSON.stringify(entry));
    assert.ok(geometry.frozenX&&geometry.frozenY);
    assert.ok(Math.abs(geometry.width-geometry.endX)<=1&&Math.abs(geometry.height-geometry.endY)<=1);
    for(const edge of ['horizontal','vertical'])assert.ok(Math.abs(geometry[edge]-12)<=pct/100+0.01);
  };
  const sample=async(key,ref,manual=false)=>{
    const [first,last=first]=ref.split(':');
    const visibleEnd=key==='h8'?'F8':last; // A1:F1 is merged.
    await tap(top('100%'));
    await until(async()=>await read(zoom)==='100%','reset scale');await frames();
    await pressEnter(names,ref);await frames();
    // Before fitting, a large range can extend beyond the virtual rows.
    await until(async()=>await visible(cell(first)+'.worksheet-active-cell')&&await read(names)===first,'selected '+ref);

    await tap(top('显示比例'));
    if(manual){
      const field=dialog+' input[type=text]';
      await tap(field);await evaluate(ui(field)+'.select()');await call('Input.insertText',{text:'400'});
    }else await tap(dialog+' input[value="fit"]');
    await frames();
    const prefill=Number(await read(dialog+' input[type=text]'));
    assert.equal(prefill,400);
    if(!manual)await shot('zoom-geometry-'+key+'-pick');
    await tap(dialog+' button[aria-label="确定"]');
    await until(async()=>!await visible(dialog),'apply '+key);
    await frames();
    const candidate=parseInt(await read(zoom),10);
    if(!manual){
      await wait(cell(first)+'.worksheet-active-cell');await wait(cell(visibleEnd));
      assert.equal(await read(names),first);
    }
    const geometry=await evaluate('(()=>{const g='+ui(grid+' .worksheet-scroll')+',a='+ui(cell(first))+'?.getBoundingClientRect(),b='+
      ui(cell(visibleEnd))+'?.getBoundingClientRect(),v=g.getBoundingClientRect(),s=v.width/g.offsetWidth;'+
      'const corner='+ui(grid+' .worksheet-corner')+'?.getBoundingClientRect();'+
      'const tl=document.elementFromPoint((corner?.right??v.left)+2,(corner?.bottom??v.top)+2)?.closest("td[data-cell]");'+
      'return {left:a?.left-v.left,top:a?.top-v.top,right:v.left+g.clientWidth*s-b?.right,bottom:v.top+g.clientHeight*s-b?.bottom,'+
      'x:g.scrollLeft,y:g.scrollTop,width:v.width,height:v.height,scrollbar:(g.offsetWidth-g.clientWidth)*s,topLeft:tl?.dataset.cell}})()');
    const entry={key,ref,visibleEnd,prefill,candidate,active:await read(names),...geometry};
    trace.steps.push(entry);await shot('zoom-geometry-'+key);saveTrace();
    console.log('zoom-geometry '+JSON.stringify(entry));
    if(!manual)for(const edge of ['left','top','right','bottom'])assert.ok(geometry[edge]>=-2,ref+' '+JSON.stringify(geometry));
  };
  try{
    await resize(1728,1000);await openOffice(file,grid);
    if(!await visible(names))await hit('edit workbook','.document-mode[aria-label="编辑"]');
    await wait(names);await frames();await tap('.document-ribbon [data-office-tab="view"]');await wait(top('显示比例'));
    trace.initial=await state();
    if(run==='frozen'){
      for(const pct of [100,333,75,175,100])await frozenSample(pct);
    }else if(run==='extended'){
      for(const [key,ref] of [
        ['u82','C4:C85'],['u24','C4:C27'],['u31','C4:C34'],['u35','C4:C38'],['u40','C4:C43'],
        ['u56','C4:C59'],['u65','C4:C68'],['u112','B4:C115'],['u140','D7:G146'],['u4c','A4:D7'],
        ['u9c','B4:J6'],['u12c','A4:L7'],['u16c','A4:P8'],['u24c','G5:AD7'],['u36c','G5:AP7'],
        ['u55c','A4:BC6'],['u190','R5:BJ194'],['u90c','D5:CO7'],['distant','C4:C10'],
        ['origin','A1'],['nearby','C4:C10'],['short','C4:C7'],['full','A1:AM197'],
      ])await sample(key,ref);
    }else for(const [key,ref] of [
      ['c4','C4:C7'],['h1','C5'],['h7','C4:C10'],['h10','C4:C13'],['h12','C4:C15'],['h19','A3:F21'],
      ['manual400','A3:F21'],['w6','A1:F2'],['w8','A4:H5'],['h11','C4:C14'],['h16','C4:C19'],
      ['h30','B4:E33'],['far','M42:N43'],['sm4','C4:C7'],['sm10','C4:C13'],['sm19','A3:F21'],
      ['h8','A1:A8'],['h18','C4:C21'],['h20','C4:C23'],['h50','B4:E53'],['h48','A1:O20'],
    ]){
      if(key==='sm4'||key==='h8'){await resize(1728,key==='sm4'?862:1000);await frames()}
      if(key==='sm4'){
        // The short-window External run starts from A1 at 100%, not the
        // preceding full-height capture's distant scroll position.
        await tap(top('100%'));await frames();
        await pressEnter(names,'A1');await wait(cell('A1')+'.worksheet-active-cell');await frames();
        await shot('zoom-geometry-short-origin');
      }
      await sample(key,ref,key==='manual400');
    }
    trace.final=await state();assert.deepEqual(trace.initial,trace.final);
    const byId=Object.fromEntries(trace.steps.map(s=>[s.key,s]));
    if(run==='extended'){
      assert.equal(byId.distant.topLeft,'C4');
      assert.equal(byId.nearby.topLeft,'A2');
      assert.equal(byId.short.topLeft,'A2');
    }else if(run==='standard'){
      assert.equal(byId.manual400.candidate,400);
      assert.equal(byId.h8.candidate,byId.w6.candidate);
      for(const key of ['c4','h1','h7','far','sm4'])assert.equal(byId[key].candidate,333);
      assert.ok(byId.h12.candidate>byId.h19.candidate&&byId.h19.candidate>byId.h30.candidate);
      assert.ok(byId.h19.candidate>byId.sm19.candidate);
      assert.equal(byId.h7.topLeft,'A2');
      assert.equal(byId.sm4.topLeft,'A2');
    }
    saveTrace();
    console.log('Zoom geometry passed');
  }catch(error){await shot('zoom-geometry-failure').catch(()=>{});throw error}
}
