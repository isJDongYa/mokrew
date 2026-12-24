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
import { selectNameBoxRange } from './xlsx-name-box-selection.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,read,sha} from './xlsx-function-roundtrip.mjs';

const file='xlsx-32-manifest-and-deposit-ledger.xlsx';
export const splitWizardFixtures=[file];
const grid='.worksheet-grid:not([hidden])',ribbon='.document-ribbon:not([hidden]) ',box='.worksheet-formula-editing > input:first-child';
const label=name=>'[aria-label="'+name+'"]';
const dialog='.sheet-split-wizard',preview=dialog+' .sheet-data-preview';
const field=name=>dialog+' '+label(name);
const command=name=>ribbon+'button'+label(name);
const menu=name=>'[role=menuitem]'+label(name);
const output=ref=>dialog+' [data-data-split-cell="'+ref+'"]';
const confirm=dialog+' [role=alertdialog]:not([hidden])';
const mark=n=>dialog+' [data-split-break="'+n+'"]';

export async function checkSplitWizard({activeDocument,host,call,ui,evaluate,until,resize,openOffice,mouseClick,mousePoint,pressEnter,
    shot,saveDocument,project,savedChecklistSamples}){
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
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
  const pic=async s=>{
    await frames();
    if(await visible(dialog))assert.ok(await evaluate('(()=>{const p='+ui(dialog)+';return p.scrollWidth<=p.clientWidth+1})()'),'no horizontal overflow '+s);
    await shot('split-'+s);
  };
  const history={source:sha(readFileSync(join(project,file))),steps:[],saves:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'split.json'),JSON.stringify(history,null,2)+'\n')};
  const select=ref=>selectNameBoxRange({pressEnter,evaluate,ui,until},box,ref);
  const change=async(title,fn,delta=1)=>{
    const before=await status();await fn();
    const after=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},title);
    assert.equal(after.cursor,before.cursor+delta,title+' is one transaction');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    await frames();
    history.steps.push({title,revision:after.revision,selection:await get(box)});
    archive();console.log(title);
  };
  const save=async(name,expected)=>{
    await saveDocument();
    const bytes=readFileSync(join(project,file)),doc=open(file,bytes,{preview:false});
    try{
      for(const [cell,value] of Object.entries(expected)){
        const stored=read(doc,cell);
        assert.equal(stored?.value??null,value,name+' '+cell);
      }
      history.saves.push({name,hash:sha(bytes),expected});
    }finally{doc.close()}
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),bytes);
    archive();
  };
  const shown=async(ref,value)=>until(async()=>await get(output(ref),'textContent')===value,'preview '+ref+' '+value);
  const ready=()=>wait(dialog+' [type=submit]:not(:disabled)');
  const next=()=>tap(field('下一步'));
  const back=()=>tap(field('上一步'));
  const finish=async()=>{await ready();await tap(field('完成'))};
  const picker=async()=>{
    await tap(command('分列选项'));await wait(menu('分列'));
    assert.deepEqual(await evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(n=>n.getClientRects().length).map(n=>n.ariaLabel)'),['分列','智能分列','高级分列']);
  };
  const valueOf=(selector,value)=>evaluate(`(()=>{
    const el=`+ui(selector)+`;el.value=`+JSON.stringify(value)+`;el.dispatchEvent(new Event('input',{bubbles:true}));
  })()`);
  const target=async ref=>{await valueOf(field('目标首格'),ref);await ready()};
  const choose=async()=>{
    await select('B5:B6');
    await tap(command('分列'));await ready();await pic('s1');
    assert.equal(await get(field('上一步'),'disabled'),true);
    await next();await ready();
    if(!(await get(field('逗号'),'checked'))){
      assert.ok(await get(field('Tab键'),'checked'));await pic('s2');
      await tap(field('逗号'));
    }
    if(await get(field('Tab键'),'checked'))await tap(field('Tab键'));
    await shown('C5','Dock, east');await pic('scomma');
    await next();await ready();await pic('s3');
    assert.ok(await evaluate('(()=>{const p='+ui(preview)+';return p.scrollWidth<=p.clientWidth+1})()'),'all six columns fit in the preview');
    await tap(field('文本'));await ready();await target('D5');
    await back();await ready();await pic('sback');
    await next();await ready();assert.equal(await get(field('目标首格')),'D5');
    assert.equal(await get(field('文本'),'checked'),true);
    await pic('sreturn');await finish();await wait(confirm);
  };
  await resize(1728,1000);await openOffice(file,grid);
  if(!await visible(box))await tap('.document-mode[aria-label="编辑"]');
  await wait(box);await tap(ribbon+'[data-office-tab="data"]');
  const initial=await status();
  await picker();await pic('menu');await tap(menu('分列'));await tap(field('取消'));await gone(dialog);
  await choose();await pic('sresult');await tap(field('否'));await gone(dialog);
  assert.equal((await status()).revision,initial.revision);
  await choose();
  await change('普通分列，确认目标',()=>tap(field('是')));await gone(dialog);await pic('snorm');
  const ordinary={D5:'00017',E5:'Dock, east',F5:12,G5:46029,H5:'Gate "A"',I5:true,
    D6:'00018',E6:'West',F6:null,G6:46030,H6:null,I6:false,I11:'Existing value'};
  await save('snormal',ordinary);

  await select('A5:A6');await tap(command('分列'));await ready();
  await tap(field('固定宽度'));await next();await ready();
  const pointer=async(type,point,clickCount=1)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount});
  const create=async()=>{
    await wait(dialog+' [data-tick="4"]');await frames();
    const point=await mousePoint(dialog+' [data-tick="4"]');
    point.x-=6;
    await pointer('mousePressed',point);await pointer('mouseReleased',point);await wait(mark(4));
  };
  await create();await pic('sfline');
  const start=await mousePoint(mark(4));
  const end={x:start.x-15,y:start.y};
  await pointer('mousePressed',start);await pointer('mouseMoved',end);await pointer('mouseReleased',end);
  await wait(mark(3));await pic('sfmove');
  const moved=await mousePoint(mark(3));
  for(const n of [1,2]){await pointer('mousePressed',moved,n);await pointer('mouseReleased',moved,n)}
  await gone(mark(3));await pic('sfclear');
  await create();
  await next();await ready();await target('D5');await shown('D5','RAW-');await pic('sf3');
  await finish();await wait(confirm);await pic('sfoverlap');
  await change('固定宽度覆盖已有内容',()=>tap(field('是')));
  await gone(dialog);await pic('sfout');
  const fixed={...ordinary,D5:'RAW-',E5:5,D6:'RAW-',E6:6};
  await save('sfixed',fixed);

  await select('B13');await picker();await tap(menu('智能分列'));await ready();
  await shown('C13',';"Wharf; gate');await shown('D13','";007');await pic('smart');
  await tap(field('分列线 1'));await ready();assert.equal(await get(field('分列线 1'),'ariaPressed'),'false');await pic('sautoclick');
  await tap(field('分列线 1'));await ready();await pic('sautoreopen');
  await tap(field('自定义分列'));await ready();await pic('smartcustom');
  await tap(field('数字'));await shown('C13',';"Wharf; gate";007');await pic('snum');
  await tap(field('分隔符号'));await ready();await pic('ssep');
  await tap(field('按关键字'));await valueOf(field('关键字 1'),';');await shown('B13','00024;');await pic('skeyopt');
  await tap(field('关键字前'));await shown('C13',';"Wharf');await pic('skeybef');
  await tap(field('保留分列关键字'));await shown('C13','"Wharf');await pic('skeyoff');
  await tap(field('固定宽度'));await ready();await pic('swidth');
  await tap(field('自动分列'));await ready();await next();await ready();
  await shown('C13',';"Wharf; gate');await pic('soptions');
  await change('智能分列三列',async()=>{await finish();await wait(confirm);await tap(field('是'))});
  await gone(dialog);await pic('sautoout');
  await save('ssmart',{...fixed,B13:'00024',C13:';"Wharf; gate',D13:'";007'});
  await change('撤销智能分列',()=>tap('.office-quick-actions button'+label('撤销')+':not(:disabled)'),-1);
  await select('B13');
  assert.equal((await get(grid+' td[data-cell="B13"]','textContent')).trim(),'00024;"Wharf; gate";007');
  archive();
}
