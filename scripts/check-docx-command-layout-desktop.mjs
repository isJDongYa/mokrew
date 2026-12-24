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
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

import {readFileSync} from 'node:fs';
import {join} from 'node:path';
export const fixtures=['docx-03-repeated-table-headers.docx','docx-04-multilingual-formatting.docx'];
const [ledger,mixed]=fixtures;
const page='.document-body .office-page[data-document-page]';
const clean=x=>JSON.parse(JSON.stringify(x));
const tab=w=>w.blocks.find(b=>b.type==='table');
const shape=w=>clean({
  tables:w.blocks.filter(b=>b.type==='table').map(t=>({width:t.width,layout:t.layout,borders:t.borders,indent:t.indent,
    widths:t.columnWidths,floating:t.floatingPosition,rows:t.rows.map(row=>[row.id,row.repeatHeader,row.cantSplit,row.height,
      row.cells.map(c=>[c.id,c.colSpan,c.width,c.borders,c.blocks.map(b=>[b.text,b.runs?.map(r=>r.image?.drawingId)])])])})),
  sections:w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout]),
});
async function start(c,name,key){
  const context={...c,passed:(...ids)=>c.passed(...ids.map(id=>id.replace(/^UI-/u,'')))};
  const d=await layoutRibbonScenario(context,key,name,shape);
  const read=(fn,...args)=>c.evaluate('('+fn+')('+args.map(o=>JSON.stringify(o)).join(',')+')');
  const update=async(label,command)=>{
    const before=await d.status(),id=await c.activeDocument();
    const {after,paper}=await d.edit(label,async()=>{
      let result=await c.host.runtime.dispatch('tool.invoke',{workspace:c.workspace.id,name:'document_edit',input:{id,revision:before.revision,command}});
      if(result.detailResource)result=JSON.parse(c.host.runtime.resources.bytes(result.detailResource).toString());
      assert.ok(result.ok,result.text);
      const receipt=JSON.parse(result.text);assert.equal(receipt.change.origin,'agent');
      d.note(label+'-agent',{command,base:before.revision,changed:receipt.change.changedParts});
    });
    assert.deepEqual(shape(await d.word()),shape(after));return {after,paper};
  };
  const show=async(key,s=page)=>{
    await read(s=>{const n=document.querySelector(s);n?.scrollIntoView({block:'center'});return !!n},s);
    await d.idle();await c.shot(dkey+'-'+key);
  };
  const dkey=key;
  return {...d,update,read,show};
}

const grid=page+' table[data-word-table]';
const prepare=async(d,text='A\tB\tC\tD\nE\tF\tG\tH\nI\tJ\tK\tL\nM\tN\tO\tP')=>{
  const {after}=await d.update('matrix',{kind:'word.pasteTable',text,afterParagraphId:d.original.blocks[0].id});
  return tab(after);
};
const act=(t,k,params)=>({kind:'word.'+k,tableId:t.id,...params});
const header=async d=>d.read(s=>[...document.querySelectorAll(s)].map(t=>{
  const p=t.closest('[data-document-page]'),box=p.getBoundingClientRect();
  return {n:+p.dataset.documentPage,head:t.rows[0]?.cells[0]?.textContent,rows:[...t.rows].map(r=>{
    const b=r.getBoundingClientRect();
    return {id:r.dataset.wordRow,part:r.dataset.wordRowFragment,repeated:r.hasAttribute('data-word-repeated-header'),
      height:Math.round(b.height),bottom:Math.round(box.bottom-b.bottom),text:r.cells[0].textContent};
  })};
}),grid);
export async function qcHeader(c){
  const d=await start(c,ledger,'qc-header'),t=tab(d.original);
  const toggle=enabled=>act(t,'setTableRowProperties',{rowId:t.rows[0].id,properties:{repeatHeader:enabled,cantSplit:enabled}});
  const tall=t.rows[1],p=tall.cells[0].blocks[0],label=t.rows[0].cells[0].blocks[0].text;
  const summary=async key=>{
    const pages=await header(d);
    d.note(key+'-layout',{pages});assert.ok(pages.length>=2);assert.ok(pages.every(p=>p.head===label));
    const source=pages.flatMap(page=>page.rows.filter(r=>r.id===tall.id));
    assert.ok(pages.every(p=>p.rows.every(r=>r.bottom>=0)));
    await d.show(key+'-repeat',page+'[data-document-page="'+pages[1].n+'"]');
    return source;
  };
  await d.update('disable',toggle(false));await d.update('enable',toggle(true));
  assert.equal((await summary('short')).length,1);
  const text='Long line in the registry.\n'.repeat(95)+'END';
  await d.update('extend',{kind:'word.setParagraph',paragraphId:p.id,runs:[{text}]});
  const fragments=await summary('tall');assert.ok(fragments.length>1);
  assert.equal(fragments.map(row=>row.text).join('').replace(/\s/gu,''),text.replace(/\s/gu,''));
  await d.cold('tall');assert.deepEqual(await summary('reopened'),fragments);d.finish('WC-060');
}
const bounds=async d=>d.read(s=>[...document.querySelectorAll(s)].map(t=>{
  const p=t.closest('[data-document-page]'),box=p.getBoundingClientRect(),b=t.getBoundingClientRect();
  const pt=n=>Math.round(n*p.offsetWidth/box.width*75)/100;
  const next=[...p.querySelectorAll('p[data-paragraph]')].find(n=>!n.closest('table')&&t.compareDocumentPosition(n)&Node.DOCUMENT_POSITION_FOLLOWING);
  const q=next?.getBoundingClientRect();
  return {n:+p.dataset.documentPage,w:pt(b.width),left:pt(b.left-box.left),right:pt(box.right-b.right),top:pt(b.top-box.top),
    bottom:pt(b.bottom-box.top),next:q&&[pt(q.left-box.left),pt(q.top-box.top)],cells:[...t.rows[0].cells].map(c=>{
      const r=c.getBoundingClientRect(),a=c.querySelector('img')?.getBoundingClientRect();
      return {w:pt(r.width),over:c.scrollWidth-c.clientWidth,image:a&&[pt(a.left-r.left),pt(r.right-a.right)]};
    })};
}),grid);
export async function qcResize(c){
  const d=await start(c,mixed,'qc-resize'),t=await prepare(d);
  await d.update('resize',act(t,'resizeTable',{measuredColumns:[75,85,95,105],measuredRows:[],widthScale:1.15,heightScale:1}));
  const actual=await bounds(d);d.note('widths',{actual});const a=actual[0];
  assert.ok(Math.abs(a.w-414)<2);assert.ok(a.left>=0&&a.right>=0);assert.ok(Math.abs(a.cells.reduce((x,c)=>x+c.w,0)-414)<2);
  const h='.word-table-handles:not([hidden]) [data-word-table-handle="resize"]:not([hidden])';
  const mouse=e=>c.call('Input.dispatchMouseEvent',e);
  const {after}=await d.edit('drag',async()=>{
    await d.read(s=>{document.querySelector(s).scrollIntoView({block:'center'})},grid);await d.idle();
    await mouse({type:'mouseMoved',...await c.mousePoint(grid+' tr:last-child td:last-child')});
    await d.observe(h);const from=await c.mousePoint(h),to={x:from.x+250,y:from.y+14};
    await mouse({type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
    await mouse({type:'mouseMoved',...to,button:'left',buttons:1});
    await d.observe('.word-table-drag-preview[data-word-table-resize-limit]');
    await c.shot('qc-resize-guide');
    await mouse({type:'mouseReleased',...to,button:'left',buttons:0,clickCount:1});
  });
  const model=tab(after),limit=d.original.sections[0].pageLayout;
  const max=limit.width-limit.margins.left-limit.margins.right,dragged=await bounds(d);
  d.note('drag-limit',{max,dragged,width:model.width,widths:model.columnWidths});
  assert.ok(Math.abs(model.width.value-model.columnWidths.reduce((n,w)=>n+w,0))<.05);
  assert.ok(Math.abs(model.width.value-max)<1.5);assert.ok(Math.abs(dragged[0].w-max)<2);
  await d.cold('resize');assert.deepEqual(await bounds(d),dragged);d.finish('WC-066');
}


const edge=(color='#376598',size=2,style='single')=>({style,color,size});
const patch=(t,r,c,borders)=>act(t,'patchTableCellBorders',{cellId:t.rows[r].cells[c].id,borders});
const lines=d=>d.read(s=>{
  const edge=td=>{
    const style=getComputedStyle(td);
    return {text:td.innerText,rowSpan:td.rowSpan,colSpan:td.colSpan,edges:['Top','Right','Bottom','Left'].map(k=>style['border'+k]),
      shared:[...td.querySelectorAll('[data-word-table-shared-border]')].map(e=>e.style.cssText)};
  };
  const table=document.querySelector(s);
  return {collapse:getComputedStyle(table).borderCollapse,rows:[...table.rows].slice(0,2).map(r=>[...r.cells].map(edge))};
},grid);
export async function qcEdges(c){
  const d=await start(c,mixed,'qc-edges'),t=await prepare(d);
  await d.update('red',patch(t,0,0,{right:edge('#CF3939',1)}));
  await d.update('blue',patch(t,0,1,{left:edge('#26568A',3)}));
  await d.update('interior',act(t,'setTableBorderEdge',{edge:'insideVertical',border:edge('#245919',2)}));
  const actual=await lines(d);d.note('conflict',actual);
  assert.equal(actual.rows[0][1].edges[3],'4px solid rgb(38, 86, 138)');
  assert.equal(actual.rows[0][0].edges[1],actual.rows[0][1].edges[3]);
  assert.ok(actual.rows[0][1].edges[1].includes('36, 89, 25'));
  await d.cold('edge',true);assert.deepEqual(await lines(d),actual);
  const cells=tab(await d.word()).rows[0].cells;
  await d.update('merged',act(t,'mergeTableCells',{cellIds:cells.slice(0,2).map(x=>x.id),startCellId:cells[0].id,endCellId:cells[1].id}));
  const merged=tab(await d.word()),before=await lines(d);
  await d.update('shared',patch(merged,0,0,{right:edge('#376598',3),bottom:edge()}));
  const result=await lines(d);d.note('merged-border',{before,result});
  assert.equal(result.rows[0][0].colSpan,2);
  assert.equal(result.rows[0][0].edges[1],'4px solid rgb(55, 101, 152)');
  assert.equal(result.rows[0][1].edges[3],result.rows[0][0].edges[1]);
  assert.ok(result.rows[0][0].edges[2].includes('55, 101, 152'));
  assert.deepEqual(result.rows[0][2],before.rows[0][2]);
  assert.equal(result.rows[0][0].text.replace(/\s/gu,''),'AB');
  await d.cold('shared');assert.deepEqual(await lines(d),result);d.finish('WC-062','WC-064');
}
export async function qcFloat(c){
  const d=await start(c,mixed,'qc-float'),t=await prepare(d);
  const move=v=>act(t,'positionTable',{position:{horizontal:v,vertical:v,x:28,y:64,left:8,right:9,top:10,bottom:11}});
  await d.update('page',move('page'));const a=await bounds(d);
  await d.update('margin',move('margin'));const b=await bounds(d);
  const m=d.original.sections[0].pageLayout.margins;
  d.note('placement',{a,b,m});
  assert.ok(Math.abs((b[0].top-a[0].top)-m.top)<1);
  assert.ok(Math.abs((b[0].left-a[0].left)-m.left)<1);
  assert.ok(a[0].next[1]>a[0].bottom+11);assert.ok(b[0].next[1]<b[0].top-10);
  await d.cold('floating');assert.deepEqual(await bounds(d),b);d.finish('WC-070');
}


export async function qcAutoFit(c){
  const d=await start(c,mixed,'qc-auto'),word='OperatingLogWithoutBreaks'.repeat(6);
  const t=await prepare(d,word+'\tImage\tGate\nDelta\tPrivate\tLast');
  await d.update('indent',act(t,'setTableProperties',{properties:{indent:18}}));
  const fileName='docx-72-berth-route.png';
  const base64=readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx',fileName)).toString('base64');
  await d.update('image',{kind:'word.insertImage',paragraphId:t.rows[0].cells[1].blocks[0].id,offset:0,width:36,height:28,fileName,mimeType:'image/png',base64});
  const margins=d.original.sections[0].pageLayout.margins;
  let actual;
  for(const mode of ['contents','window']){
    await d.update(mode,act(t,'autoFitTable',{mode,measuredColumns:[150,110,120]}));
    actual=await bounds(d);d.note(mode+'-layout',{actual,margins});
    const a=actual[0];
    assert.ok(a.left>=margins.left+17&&a.right>=margins.right-1);
    assert.ok(a.cells.every(c=>c.over<=1));
    assert.ok(a.cells[1].image?.every(inset=>inset>=0));
  }
  await d.cold('window');assert.deepEqual(await bounds(d),actual);d.finish('WC-065');
}
