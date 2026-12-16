import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {sha} from './xlsx-function-roundtrip.mjs';

const file='xlsx-85-native-sheet-operations.xlsx';
const frozenFile='xlsx-06-frozen-panes-merged-grid.xlsx';
export const outlineFixtures=[file,frozenFile];
const grid='.worksheet-grid:not([hidden])',box='.worksheet-formula-editing > input:first-child';
const label=name=>'[aria-label="'+name+'"]';
const group='.office-tool-group'+label('分组');
const command=name=>group+' button'+label(name);
const dialog='.sheet-outline-dialog';
const field=name=>dialog+' '+label(name);
const menu=name=>'[role=menuitem]'+label(name);
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const level=(axis,n)=>grid+' .worksheet-outline-control'+label(axis+'大纲级别 '+n);

export async function checkOutline({activeDocument,host,call,ui,evaluate,until,resize,openOffice,mouseClick,mousePoint,
    pressEnter,shot,saveDocument,toggleMax,project,savedChecklistSamples}) {
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const view=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets[0];
  const state=async()=>((await view()).outlineGroups??[]).map(g=>[g.axis,g.first,g.last,g.level,g.collapsed]);
  const get=(s,key='value')=>evaluate(ui(s)+'?.'+key);
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'show '+s);
  const gone=s=>until(async()=>!await visible(s),'close '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{
    await wait(s);await frames();
    await until(()=>evaluate(`(()=>{const el=`+ui(s)+`;if(!el)return false;
      const r=el.getBoundingClientRect();return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))})()`),'reachable '+s);
    await mouseClick(s);
  };
  const tool=async name=>{
    const mode=await evaluate(ui(group)+'?.closest(".office-group-slot")?.dataset.officeGroup');
    if(mode==='hidden'){await tap('.office-group-overflow');await tap(menu('分组'))}
    if(mode==='compact')await tap('.office-group-trigger'+label('分组'));
    await tap(command(name));
  };
  const pic=async name=>{
    await frames();
    if(await visible(dialog))assert.ok(await evaluate('(()=>{const p='+ui(dialog)+';return p.scrollWidth<=p.clientWidth+1})()'),'fit '+name);
    await shot('outline-'+name);
  };
  const select=async ref=>{
    await pressEnter(box,ref);await frames();
    await until(async()=>await get(box)===ref,'active '+ref);
  };
  let currentFile=file;
  const history={source:sha(readFileSync(join(project,file))),steps:[],saves:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'outline.json'),JSON.stringify(history,null,2)+'\n')};
  const change=async(title,fn,expected,delta=1)=>{
    const before=await status();await fn();
    const after=await until(async()=>{const s=await status();return s.revision!==before.revision&&s},title);
    assert.equal(after.cursor,before.cursor+delta,title+' is one transaction');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    await frames();
    const groups=await state();
    assert.deepEqual(groups,expected,title);
    history.steps.push({title,revision:after.revision,selection:await get(box),groups});
    archive();console.log(title);
  };
  const save=async name=>{
    await saveDocument();
    const bytes=readFileSync(join(project,currentFile));
    const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    if(name.endsWith('del'))assert.doesNotMatch(xml,/\b(?:outlineLevel(?:Row|Col)?|collapsed|manualHidden)=/u);
    else assert.match(xml,/outlineLevel="1"/u);
    if(currentFile===frozenFile){
      const hidden=[...xml.matchAll(/<(?:\w+:)?row\b[^>]*>/gu)].filter(m=>/\bhidden="(?:1|true)"/u.test(m[0]))
        .map(m=>Number(/\br="(\d+)"/u.exec(m[0])[1]));
      assert.deepEqual(hidden,name==='frone'?[3,4,5,6,7,10,13,14,15]:[5,10,13,14,15]);
      assert.match(xml,/\bySplit="3"/u);assert.match(xml,/\bxSplit="1"/u);
    }
    history.saves.push({name,hash:sha(bytes),groups:await state()});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),bytes);
    archive();
  };
  const row=(level=1,hidden=false)=>['row',3,5,level,hidden];
  const col=(hidden=false)=>['column',3,4,1,hidden];
  const both=[row(),row(2),col()];
  const hidden=[row(1,true),row(2,true),col(true)];
  const justRows=[row(1,true),row(2,true),col()];
  const choose=async name=>{
    await tool(name);await wait(field('行'));assert.equal(await get(field('行'),'checked'),true);
  };
  const confirm=()=>tap(field('确定'));
  const openMenu=async()=>{
    await tool('取消组合选项');await wait(menu('清除分级显示'));
    assert.deepEqual(await evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(n=>n.getClientRects().length).map(n=>n.ariaLabel)'),['取消组合','清除分级显示']);
  };
  await resize(1800,1000);await openOffice(file,grid);
  if(!await visible(box))await tap('.document-mode[aria-label="编辑"]');
  await wait(box);await tap('.document-ribbon [data-office-tab="data"]');await select('C5');
  assert.deepEqual(await state(),[]);
  const initial=await status();
  for(const name of ['展开','折叠'])assert.equal(await get(command(name),'disabled'),true);
  await pic('grfirstsel');await openMenu();await pic('grmen');
  await tap(menu('取消组合'));await wait(dialog+'[role=alertdialog]');await pic('grnoset');await confirm();await gone(dialog);
  await select('C3:C5');await choose('创建组');await pic('grcreate');await tap(field('取消'));await gone(dialog);
  assert.equal((await status()).revision,initial.revision);
  await choose('创建组');
  await change('创建行组',confirm,[row()]);
  await wait(level('行',2));await pic('grrow');
  await change('折叠行组',()=>tool('折叠'),[row(1,true)]);
  await gone(cell('A3'));await pic('grhide');await save('grrowhide');
  await change('展开行组',()=>tool('展开'),[row()]);
  await wait(cell('A3'));await pic('grshow');
  await choose('取消组合');await pic('grcancel');await change('取消行组',confirm,[]);
  await gone(level('行',1));await pic('grgone');

  const header=n=>grid+' span[data-axis=row][data-index="'+n+'"]';
  const selectRows=async(first,last)=>{
    await wait(header(first));await wait(header(last));await frames();
    const start=await mousePoint(header(first)),end=await mousePoint(header(last));
    const pointer=(type,point)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await pointer('mousePressed',start);await pointer('mouseMoved',end);await pointer('mouseReleased',end);
    await until(async()=>await get(box)==='A'+first+':XFD'+last,'whole rows '+first+':'+last);
  };
  await selectRows(3,5);
  await change('整行直接创建组',()=>tool('创建组'),[row()]);await pic('grfull');
  await change('整行重复创建两层',()=>tool('创建组'),[row(),row(2)]);
  await wait(level('行',3));await pic('grnested');
  await select('C3:D4');await choose('创建组');await tap(field('列'));await pic('grcolumn');
  await change('交叉选区创建列组',confirm,both);
  await wait(level('列',2));await pic('grcross');
  await change('交叉选区同步折叠行列',()=>tool('折叠'),hidden);
  await gone(cell('A3'));await gone(cell('C2'));await pic('grchide');await save('grboth');
  await change('交叉选区同步展开行列',()=>tool('展开'),both);
  await wait(cell('C3'));await pic('grback');
  await select('A1');const previous=await status();
  assert.equal(await get(command('折叠'),'disabled'),false);
  await tool('折叠');await pic('grfroma1');
  assert.equal((await status()).revision,previous.revision);assert.deepEqual(await state(),both);
  await select('A3');await pic('gra3sel');
  await change('行内单格仅折叠行组',()=>tool('折叠'),justRows);
  await gone(cell('A3'));await wait(cell('C2'));await pic('grarow');
  await openMenu();await pic('grclearment');
  await change('清除所有分级并恢复可见性',()=>tap(menu('清除分级显示')),[]);
  await gone(level('行',1));await gone(level('列',1));await wait(cell('C3'));await pic('grclear');await save('grdel');
  const quick=name=>tap('.office-quick-actions button'+label(name)+':not(:disabled)');
  await change('一次撤销恢复两轴分组',()=>quick('撤销'),justRows,-1);
  await change('重做清除分级',()=>quick('重做'),[]);
  // The secondary sample starts with one frozen column, three frozen rows and
  // manually hidden rows 13:15. Preserve both hidden sets across the outline.
  currentFile=frozenFile;
  history.frozenSource=sha(readFileSync(join(project,currentFile)));
  await toggleMax(false);
  await openOffice(currentFile,grid);
  if(!await visible(box))await tap('.document-mode[aria-label="编辑"]');
  await wait(box);await tap('.document-ribbon [data-office-tab="data"]');await select('B4');
  await pic('frfirst');
  for(const n of [5,10]){
    await wait(header(n));await frames();
    const at=await mousePoint(header(n));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'right',clickCount:1});
    await change('手动隐藏行 '+n,()=>tap(menu('隐藏行')),[]);
    await gone(header(n));
  }
  await pic('frhidden');await selectRows(3,7);
  await change('跨冻结边界创建组',()=>tool('创建组'),[['row',3,7,1,false]]);
  await wait(level('行',2));await pic('frgroup');
  await change('级别 1 隐藏全部明细',()=>tap(level('行',1)),[['row',3,7,1,true]]);
  await gone(header(3));await gone(header(7));await wait(header(8));
  await pic('frlvlone');await save('frone');
  await change('级别 2 保留手动隐藏',()=>tap(level('行',2)),[['row',3,7,1,false]]);
  await wait(header(3));await wait(header(7));await gone(header(5));
  await pic('frlvltwo');await save('frtwo');
  await openMenu();await change('清除跨冻结分级',()=>tap(menu('清除分级显示')),[]);
  await gone(level('行',1));await gone(header(5));await gone(header(10));
  await pic('frclear');await save('frdel');
  archive();
}
