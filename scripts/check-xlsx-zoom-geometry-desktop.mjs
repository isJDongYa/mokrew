import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sha} from './xlsx-function-roundtrip.mjs';

const file='xlsx-04-tables-validation-review.xlsx';
export const zoomGeometryFixtures=[file];
const grid='.worksheet-grid:not([hidden])',names='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const top=name=>'.worksheet-grid-controls button[aria-label="'+name+'"]';
const zoom='.sheet-status-tools .zoom-controls:not([hidden]) input[data-zoom]';
const dialog='dialog.sheet-zoom-dialog:not(.sheet-zoom-warning)[open]';

export async function checkZoomGeometry({openOffice,evaluate,ui,until,mouseClick,hit,activeDocument,host,pressEnter,resize,
  shot,savedChecklistSamples,project,call}){
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const read=(s,prop='value')=>evaluate(ui(s)+'?.'+prop);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const state=async()=>{
    const {cursor,revision,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {cursor,revision,dirty,sha256:sha(readFileSync(join(project,file)))};
  };
  const trace={steps:[]};
  const sample=async(key,ref,manual=false)=>{
    const [first,last=first]=ref.split(':');
    const visibleEnd=key==='h8'?'F8':last; // A1:F1 is merged.
    await tap(top('100%'));
    await until(async()=>await read(zoom)==='100%','reset scale');await frames();
    await pressEnter(names,ref);await frames();
    // Before fitting, a large range can extend beyond the virtual rows.
    await until(async()=>await visible(cell(last)+'.worksheet-active-cell')||await read(names)===ref,'selected '+ref);

    await tap(top('显示比例'));
    if(manual){
      const field=dialog+' input[type=text]';
      await tap(field);await evaluate(ui(field)+'.select()');await call('Input.insertText',{text:'400'});
    }else await tap(dialog+' input[value="fit"]');
    await frames();
    const candidate=Number(await read(dialog+' input[type=text]'));
    await tap(dialog+' button[aria-label="确定"]');
    await until(async()=>await read(zoom)===candidate+'%','apply '+key);
    await frames();
    if(!manual){
      await wait(cell(first)+'.worksheet-active-cell');await wait(cell(visibleEnd));
      assert.equal(await read(names),first);
    }
    const geometry=await evaluate('(()=>{const g='+ui(grid+' .worksheet-scroll')+',a='+ui(cell(first))+'?.getBoundingClientRect(),b='+
      ui(cell(visibleEnd))+'?.getBoundingClientRect(),v=g.getBoundingClientRect(),s=v.width/g.offsetWidth;'+
      'const corner='+ui(grid+' .worksheet-corner')+'?.getBoundingClientRect();'+
      'const tl=document.elementFromPoint((corner?.right??v.left)+2,(corner?.bottom??v.top)+2)?.closest("td[data-cell]");'+
      'return {left:a?.left-v.left,top:a?.top-v.top,right:v.left+g.clientWidth*s-b?.right,bottom:v.top+g.clientHeight*s-b?.bottom,'+
      'x:g.scrollLeft,y:g.scrollTop,width:v.width,height:v.height,topLeft:tl?.dataset.cell}})()');
    const entry={key,ref,visibleEnd,candidate,active:await read(names),...geometry};
    trace.steps.push(entry);await shot('zoom-geometry-'+key);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'zoom-geometry.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('zoom-geometry '+JSON.stringify(entry));
    if(!manual)for(const edge of ['left','top','right','bottom'])assert.ok(geometry[edge]>=-2,ref+' '+JSON.stringify(geometry));
  };
  try{
    await resize(1728,1000);await openOffice(file,grid);
    if(!await visible(names))await hit('edit workbook','.document-mode[aria-label="编辑"]');
    await wait(names);await frames();await tap('.document-ribbon [data-office-tab="view"]');await wait(top('显示比例'));
    trace.initial=await state();
    for(const [key,ref] of [
      ['c4','C4:C7'],['h1','C5'],['h7','C4:C10'],['h10','C4:C13'],['h12','C4:C15'],['h19','A3:F21'],
      ['manual400','A3:F21'],['w6','A1:F2'],['w8','A4:H5'],['h11','C4:C14'],['h16','C4:C19'],
      ['h30','B4:E33'],['far','M42:N43'],['sm4','C4:C7'],['sm10','C4:C13'],['sm19','A3:F21'],
      ['h8','A1:A8'],['h18','C4:C21'],['h20','C4:C23'],['h50','B4:E53'],['h48','A1:O20'],
    ]){
      if(key==='sm4'||key==='h8'){await resize(1728,key==='sm4'?862:1000);await frames()}
      await sample(key,ref,key==='manual400');
    }
    trace.final=await state();assert.deepEqual(trace.initial,trace.final);
    const byId=Object.fromEntries(trace.steps.map(s=>[s.key,s]));
    assert.equal(byId.manual400.candidate,400);
    assert.equal(byId.h8.candidate,byId.w6.candidate);
    for(const key of ['c4','h1','h7','far','sm4'])assert.equal(byId[key].candidate,333);
    assert.ok(byId.h12.candidate>byId.h19.candidate&&byId.h19.candidate>byId.h30.candidate);
    assert.ok(byId.h19.candidate>byId.sm19.candidate);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'zoom-geometry.json'),JSON.stringify(trace,null,2)+'\n');
    console.log('Zoom geometry passed');
  }catch(error){await shot('zoom-geometry-failure').catch(()=>{});throw error}
}
