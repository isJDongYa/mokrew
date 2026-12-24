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
import {strFromU8} from 'fflate';
import {gridFiles} from './check-docx-flow-metrics-desktop.mjs';
import {open,q} from './check-docx-story-paper-desktop.mjs';
import {gridDocument,gridId,gridSteps} from './docx-grid-samples.mjs';

export {gridFiles};
export const units=c=>check(c,false);
export const unitsTable=c=>check(c,true);

const ids=Array.from({length:10},(_,i)=>gridId(i+1));
const close=(a,b,delta,what)=>assert.ok(Math.abs(a-b)<delta,what+' '+a+' vs '+b);
function expected(n,adjust){
  const pitch=n?28.05:24.05, increment=n<2?6144:9216, char=increment/4096;
  const grids=[[pitch,increment],[n<6?23:21.05,undefined],[n<7?23:21.05,0],[22.5,8192],[20.5,-2048]];
  const lines=n<3?undefined:n>=5, first=n<4?undefined:false;
  // The columns are the effective line grid, the two character increments,
  // and the authored or inherited switches in the paragraph and each run.
  const cases=[
    [lines===false?0:pitch,first===false?0:char,0,lines,first,false],
    [0,char,0,undefined,undefined,false],
    [0,0,char,false,false,true],
    [Math.ceil(27.5/pitch)*pitch,char,0,true,true,false],
    [adjust?pitch:0,char,0,undefined,undefined,false],
    [0,char,0,false,undefined,false],
    [grids[1][0],0,0,undefined,undefined,false],
    [grids[2][0],0,0,undefined,undefined,false],
    [22.5,2,0,undefined,undefined,false],
    [20.5,-.5,0,undefined,undefined,false],
  ];
  return {grids,cases};
}

function model(w,want,adjust){
  const sections=w.sections.map(s=>s.pageLayout);
  assert.equal(w.settings.legacyCompatibility?.adjustLineHeightInTable===true,adjust);
  assert.equal(sections.length,want.grids.length);
  for(const [i,{grid}] of sections.entries()){
    const [pitch,space]=want.grids[i];
    assert.equal(grid.type,'linesAndChars');
    assert.equal(grid.linePitch,pitch);
    assert.equal(grid.characterSpace,space);
    assert.equal(Object.hasOwn(grid,'characterSpace'),space!==undefined);
  }
  assert.equal(sections[3].textDirection,'tbRl');
  assert.equal(sections[4].bidi,true);
  const blocks=w.blocks.flatMap(b=>b.type==='table'?b.rows.flatMap(r=>r.cells.flatMap(c=>c.blocks)):[b]);
  const paragraphs=ids.map(id=>blocks.find(b=>b.id===id));
  for(const [i,p] of paragraphs.entries()){
    const fmt=p.paragraphFormat;
    const flags=[fmt.snapToGrid,p.runs[0].snapToGrid,p.runs[1].snapToGrid];
    assert.deepEqual(flags,want.cases[i].slice(3),p.id);
    assert.equal(p.text,'甲乙丙丁戊己\n壬癸');
    assert.deepEqual(p.runs.slice(0,2).map(r=>r.fontSize),[10,10]);
  }
  assert.equal(paragraphs[9].paragraphFormat.bidi,true);
  for(const [i,rule,size] of [[1,'exact',17.5],[3,'atLeast',27.5]]){
    const fmt=paragraphs[i].paragraphFormat;
    assert.equal(fmt.lineRule,rule);assert.equal(fmt.lineSpacing,size);
  }
  return {adjust,sections:sections.map(({grid,textDirection,bidi})=>({grid,textDirection,bidi})),
    switches:paragraphs.map(p=>[p.id,p.styleId,p.paragraphFormat.snapToGrid,...p.runs.slice(0,2).map(r=>r.snapToGrid)])};
}

// A line step is measured between identical-size glyphs on different lines.
// The two adjacent pairs on line one isolate the extra space added to each run.
function painted(ids){
  return ids.map(id=>{
    const p=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
    if(!p)return null;
    const frame=p.closest('.office-page'),style=getComputedStyle(p);
    const scale=frame.getBoundingClientRect().width/parseFloat(frame.style.inlineSize);
    const pt=px=>Math.round(px*.75/scale*100)/100;
    const vertical=style.writingMode!=='horizontal-tb';
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),range=new Range(),glyphs={};
    for(let t=walker.nextNode();t;t=walker.nextNode()){
      for(let i=0;i<t.length;i++){
        if(!'甲乙丁戊壬'.includes(t.data[i]))continue;
        range.setStart(t,i);range.setEnd(t,i+1);
        const r=range.getBoundingClientRect();
        if(!r.width||!r.height)continue;
        glyphs[t.data[i]]={along:vertical?r.top:r.left,cross:vertical?r.right:r.top,
          spacing:(parseFloat(getComputedStyle(t.parentElement.closest('.word-run')||t.parentElement).letterSpacing)||0)*.75};
      }
    }
    if(Object.keys(glyphs).length!==5)return null;
    const {甲:a,乙:b,丁:d,戊:e,壬:z}=glyphs;
    return {id,page:Number(frame.dataset.documentPage),cell:!!p.closest('td,th'),mode:style.writingMode,
      dir:style.direction,vertical,pitch:Number(p.dataset.wordGridPitch||0),step:pt(Math.abs(a.cross-z.cross)),
      spacing:[a.spacing,d.spacing],advance:[pt(Math.abs(a.along-b.along)),pt(Math.abs(d.along-e.along))]};
  });
}

function verifyRows(rows,want){
  for(const [i,p] of rows.entries()){
    const [pitch,a,b]=want.cases[i];
    assert.equal(p.cell,i===4||i===5,p.id);
    assert.equal(p.vertical,i===8,p.id);
    assert.equal(p.dir,i===9?'rtl':'ltr',p.id);
    assert.equal(p.pitch,pitch,p.id);
    assert.ok(p.advance.every(v=>v>0),p.id);
    close(p.spacing[0],a,.01,p.id+' first run');
    close(p.spacing[1],b,.01,p.id+' second run');
    close(p.advance[0]-p.advance[1],a-b,.2,p.id+' painted run difference');
    if(pitch||i===1)close(p.step,pitch||17.5,.25,p.id+' baselines');
    else assert.ok(p.step>0 && p.step<22,p.id+' free lines '+p.step);
  }
  if(rows[6].pitch===rows[7].pitch) {
    close(rows[6].step,rows[7].step,.05,'zero and omitted line pitch');
    assert.deepEqual(rows[6].advance,rows[7].advance);
  }
}

function savedGrid(parts,want,adjust){
  const xml=strFromU8(parts['word/document.xml']);
  const elements=xml.match(/<w:docGrid\b[^>]*>/gu);
  assert.equal(elements.length,want.grids.length);
  for(const [i,tag] of elements.entries()){
    const [pitch,space]=want.grids[i];
    assert.match(tag,/w:type="linesAndChars"/u);
    assert.equal(tag.match(/w:linePitch="(\d+)"/u)?.[1],String(Math.round(pitch*20)));
    assert.equal(tag.match(/w:charSpace="(-?\d+)"/u)?.[1],space===undefined?undefined:String(space));
  }
  assert.match(xml,/<w:textDirection w:val="tbRl"\/>/u);
  assert.match(xml,/<w:bidi\/>\s*<w:docGrid/u);
  assert.equal(/<w:adjustLineHeightInTable\/>/u.test(strFromU8(parts['word/settings.xml'])),adjust);
  return elements;
}

async function check(c,adjust){
  const key=adjust?'grid-table':'grid-units';
  const t=await open(c,gridFiles[0],key,(xml,parts)=>gridDocument(xml,parts,adjust));
  const steps=gridSteps(t.word),states=[];
  const inspect=async(label,n,compare=false)=>{
    const want=expected(n,adjust),data=model(await t.d.word(),want,adjust);
    let rows;
    try{
      await c.until(async()=>{
        rows=await c.evaluate('('+painted+')('+q(ids)+')');
        return rows.every((p,i)=>p && p.pitch===want.cases[i][0] &&
          p.spacing.every((v,j)=>Math.abs(v-want.cases[i][j+1])<.01));
      },key+' '+label+' all ten grid paragraphs');
    }finally{t.log(label,{...data,rows})}
    verifyRows(rows,want);
    if(compare)assert.deepEqual(rows,states[n],label);
    else states[n]=rows;
  };
  await inspect('original',0);
  await c.shot(key+'-original');
  for(const [i,[label,command]] of steps.entries()){
    await t.edit(()=>t.test.edit(command));
    await inspect(label,i+1);
    if(i===1||i===2||i===4)await c.shot(key+'-'+label);
    await t.round((action,n)=>inspect(label+'-'+action,n,true),i+1);
  }
  const {a,b,changed}=await t.save();
  assert.deepEqual(changed,['word/document.xml']);
  t.log('grid attributes',{input:savedGrid(a,expected(0,adjust),adjust),saved:savedGrid(b,expected(steps.length,adjust),adjust)});
  await inspect('reopened',steps.length,true);
  await c.shot(key+'-reopened');
  c.passed('WM-14','FL-06');
}
