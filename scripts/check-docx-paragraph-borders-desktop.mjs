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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,statSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {chooseWorkbenchTheme,localDocxDriver} from './check-docx-visual-desktop.mjs';
export const fixtures=['docx-01-operations-handbook.docx'];
const file=fixtures[0],main='word/document.xml';
const ribbon='.document-ribbon:not([hidden])',modal='dialog.word-settings[open]';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]',action=label=>ribbon+' button[aria-label="'+label+'"]:enabled';
const button=label=>modal+' button[aria-label="'+label+'"]';
const item=name=>'.menu button[aria-label="'+name+'"]';
const edgeMenu=action('段落边框选项'),palette='.word-font-palette[role=dialog]';
const sha=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const build=buildId;
const clean=o=>JSON.parse(JSON.stringify(o));
const para=b=>({style:b.styleId,fmt:b.paragraphFormat,direct:b.directParagraphFormat,runs:b.runs.map(r=>[r.text,r.highlight,r.color,r.border])});
const visible=b=>!!b&&!['none','nil'].includes(b.style);
async function setup(context,key,prepare){
  const d=localDocxDriver(context);
  const {project,mediaFixture,evaluate,mouseClick,ui,activeDocument,until}=context;
  const source=join(mediaFixture,'__echoink_document_fixtures__','docx',file),copy=join(project,file);
  assert.notEqual(statSync(source).ino,statSync(copy).ino);assert.equal(sha(source),sha(copy));
  const report={build:build(),file,source:sha(source),steps:[]};
  if(prepare){
    const parts=unzipSync(readFileSync(copy));parts[main]=strToU8(prepare(strFromU8(parts[main])));
    writeFileSync(copy,zipSync(parts,{mtime:new Date(2001,0,1)}));
  }
  report.input=sha(copy);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async q=>{await d.observe(q);await mouseClick(q);await idle()};
  await context.resize(1760,980);await d.scenario(file);await click(tab('home'));
  const original=await d.word();
  const p=i=>d.line(original.blocks[i].id.split(':').at(-1));
  const pick=async i=>{await d.clickGlyph(p(i),2);await idle();assert.equal((await d.cursor())?.id,original.blocks[i].id)};
  const note=(step,data)=>{
    console.log(step,JSON.stringify(data).slice(0,210));
    report.steps.push({step,...data});d.record(key,undefined,report);
  };
  const edit=async(step,read,act)=>{
    const before=clean(read(await d.word())),depth=(await d.status()).cursor;
    await act();
    await until(async()=>(await d.status()).cursor===depth+1,'single transaction '+step);await idle();
    const after=clean(read(await d.word()));
    assert.notDeepEqual(after,before,step);
    const same=(w,s)=>{assert.deepEqual(clean(read(w)),s);return true};
    await d.roundtrip(w=>same(w,before),w=>same(w,after));
    note(step,{depth,before,after,undo:true,redo:true});
    return {before,after};
  };
  const cold=async(step,read,selector=p(0),more=false)=>{
    const expected=clean(read(await d.word())),prior=await activeDocument();
    await context.saveDocument();await context.reopenSavedOffice(file,selector);
    const current=await d.word();assert.notEqual(await activeDocument(),prior);
    assert.deepEqual(clean(read(current)),expected);assert.equal(sha(source),report.source);
    assert.deepEqual(current.blocks.map(b=>b.text),original.blocks.map(b=>b.text));
    note(step,{expected,saved:sha(copy),reopened:true,inputIntact:true});
    if(more){
      if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))await click('button.document-mode[aria-label="编辑"]');
      await click(tab('home'));
    }else{
      report.finishBuild=build();d.record(key,file,report);
      await evaluate(ui(selector)+'.scrollIntoView({block:"center"})');await idle();
      await context.shot(key+'-cold');
    }
  };
  const paper=i=>evaluate('('+function(node){
    const b=node.getBoundingClientRect(),origin=node.closest('.office-page').getBoundingClientRect(),s=getComputedStyle(node);
    const r=n=>Math.round(n*100)/100;
    const rect=n=>({x:r(n.x-origin.x),y:r(n.y-origin.y),w:r(n.width),h:r(n.height)});
    return {...rect(b),fill:s.backgroundColor,lines:Object.fromEntries([...node.querySelectorAll('[data-word-border-edge]')].map(n=>[
      n.dataset.wordBorderEdge,{...rect(n.getBoundingClientRect()),color:getComputedStyle(n).color}]))};
  }+')('+ui(p(i))+')');
  const menu=async label=>{await click(edgeMenu);await click(item(label)+':enabled')};
  return {...d,pick,click,p,note,edit,cold,original,menu,paper,idle,copy};
}
export async function edges(context){
  const d=await setup(context,'paragraph-edges');
  const {pick,paper,edit,menu,click,cold,note}=d;
  const {shot,evaluate,passed}=context;
  const title=w=>[0,1].map(i=>para(w.blocks[i]));
  const read=w=>[3,4,5].map(i=>para(w.blocks[i]));
  await pick(0);const origin=await paper(0);
  assert.equal(title(d.original)[0].fmt.borders.bottom.color,'#4F81BD');
  await click(edgeMenu);
  const labels=await evaluate('Array.from(document.querySelectorAll(".menu [role^=menuitem]"),n=>n.ariaLabel)');
  assert.deepEqual(labels,['下框线','上框线','左框线','右框线','无框线','所有框线','外侧框线','内部框线','内部横框线','内部竖框线','边框和底纹…']);
  await shot('border-menu');
  const off=await edit('H061-clear-title',title,()=>click(item('下框线')));
  const removed=await paper(0);
  assert.ok(origin.lines.bottom&&!removed.lines.bottom&&!visible(off.after[0].fmt.borders.bottom));
  assert.deepEqual(off.before[1],off.after[1]);
  assert.ok(!(await paper(1)).lines.top);
  note('H061-visual',{origin,removed,adjacent:await paper(1),labels});
  await cold('H061-reopened',title,d.p(0),true);
  await pick(0);
  await edit('H061-restore',title,()=>menu('下框线'));
  await pick(0);
  const top=await edit('H062-top',title,()=>menu('上框线'));
  assert.deepEqual(top.after[0].fmt.borders.bottom,top.before[0].fmt.borders.bottom);
  assert.ok(visible(top.after[0].fmt.borders.top));
  assert.deepEqual(top.before[1],top.after[1]);
  await shot('border-h062');
  await pick(4);
  await edit('H062-predecessor',read,()=>menu('上框线'));
  await pick(4);await edit('H063-left',read,()=>menu('左框线'));
  const left=await paper(4);
  await pick(4);await edit('H063-indent',read,()=>click(action('增加缩进')));
  const shifted=await paper(4);
  assert.ok(shifted.lines.left.x>left.lines.left.x);
  assert.ok(Math.abs(shifted.lines.left.x-left.lines.left.x-(shifted.x-left.x))<.2);
  await pick(4);await edit('H064-right',read,()=>menu('右框线'));
  const right=await paper(4);
  await pick(4);await edit('H064-indent',read,async()=>{
    await click(action('段落设置'));await d.fill('rightIndentUnit','chars');await d.fill('rightIndent',7);await d.submit();
  });
  const inset=await paper(4);
  note('H063-H064-visual',{left,shifted,right,inset});
  assert.ok(inset.lines.right.x<right.lines.right.x&&inset.lines.right.h>=inset.h-1);
  assert.ok(inset.h>25);
  await shot('border-h064');
  await pick(4);await edit('H065-shade',read,()=>click(action('应用段落底纹')));
  await cold('H063-H064-reopened',read,d.p(4),true);
  await pick(4);
  const cleared=await edit('H065-clear',read,()=>menu('无框线'));
  assert.deepEqual(cleared.after[1].fmt.shading,cleared.before[1].fmt.shading);
  for(const n of [0,2])assert.deepEqual(cleared.after[n],clean(read(d.original)[n]));
  assert.deepEqual((await paper(4)).lines,{});
  await cold('H065-cold',read,d.p(4));
  passed('UI-H061','UI-H062','UI-H063','UI-H064','UI-H065');
}

export async function shading(context){
  const d=await setup(context,'paragraph-shading',xml=>xml.replace(/<w:b\/><\/w:rPr>(?=<w:t xml:space="preserve">设备交接 )/,
    '<w:b/><w:color w:val="7A1142"/><w:highlight w:val="yellow"/></w:rPr>'));
  const {pick,paper,edit,menu,click,cold,note,idle}=d;
  const {shot,evaluate,passed,ui,call}=context;
  const read=w=>[3,4,5].map(i=>para(w.blocks[i]));
  const view=()=>Promise.all([3,4,5].map(paper));
  const shade=async()=>{await pick(4);await click(action('段落底纹选项'))};
  const base=clean(read(d.original));
  note('highlight',{before:base});
  assert.equal(base[1].runs[0][1],'#FFFF00');
  assert.equal(base[1].runs[0][2],'#7A1142');
  await pick(4);await edit('H057-add-bottom',read,()=>menu('下框线'));
  await shade();
  const swatches=await evaluate('('+function(panel){
    return {first:panel.firstElementChild.innerText,mark:getComputedStyle(panel.firstElementChild.firstElementChild).backgroundImage,
      sets:[...panel.querySelectorAll('fieldset')].map(f=>({size:f.querySelectorAll('button').length,cols:new Set([...f.querySelectorAll('button')].map(b=>Math.round(b.getBoundingClientRect().x))).size}))};
  }+')('+ui(palette)+')');
  note('H057-H059-palette',swatches);
  assert.equal(swatches.first.trim(),'无填充颜色');
  assert.ok(swatches.mark.includes('gradient')&&swatches.mark.includes('rgb'));
  assert.deepEqual(swatches.sets.slice(0,2),[{size:60,cols:10},{size:10,cols:10}]);
  await shot('border-h057-palette');
  const fixed=await edit('H059-fixed',read,()=>click(palette+' fieldset:nth-of-type(2) button[aria-label="#FFC000"]'));
  assert.equal(fixed.after[1].fmt.shading.fill.toUpperCase(),'#FFC000');
  assert.ok(!fixed.after[1].fmt.shading.themeFill);
  for(const i of [0,2])assert.deepEqual(fixed.after[i],base[i]);
  assert.deepEqual(fixed.after[1].runs,base[1].runs);
  const rendered=await view();note('H059-paper',{rendered});
  assert.deepEqual(rendered.map(p=>p.fill),['rgba(0, 0, 0, 0)','rgb(255, 192, 0)','rgba(0, 0, 0, 0)']);
  await shot('border-h059-fixed');
  await cold('H059-cold',read,d.p(4),true);
  await shade();
  const off=await edit('H057-clear',read,()=>click(item('无填充颜色')));
  assert.deepEqual(off.after[1].runs,base[1].runs);
  assert.deepEqual(off.after[1].fmt.borders,off.before[1].fmt.borders);
  const cleared=await view();note('H057-paper',{cleared});
  assert.equal(cleared[1].fill,'rgba(0, 0, 0, 0)');
  assert.ok(cleared[1].lines.bottom);
  await shot('border-h057-clear');
  await cold('H057-cold',read,d.p(4),true);
  const hex=palette+'.word-more-colors input[aria-label="十六进制颜色"]';
  const more=async()=>{await shade();await click(item('其他填充颜色…'));await d.observe(hex)};
  const input=async()=>{await call('Input.insertText',{text:'#2FA697'});await idle();assert.equal(await evaluate(ui(hex)+'.value.toUpperCase()'),'#2FA697')};
  const initial=clean(read(await d.word())),before=(await d.status()).cursor;
  await more();await input();await shot('border-h060-custom');await click(item('取消'));
  assert.deepEqual(clean(read(await d.word())),initial);assert.equal((await d.status()).cursor,before);
  note('H060-cancel',{initial,before,surface:await view()});
  await more();await input();const custom=await edit('H060-confirm',read,()=>click(item('确定')));
  assert.equal(custom.after[1].fmt.shading.fill.toUpperCase(),'#2FA697');
  assert.equal((await paper(4)).fill,'rgb(47, 166, 151)');
  await cold('H060-cold',read,d.p(4),true);
  await more();const echo=await evaluate(ui(hex)+'.value.toUpperCase()');
  assert.equal(echo,'#2FA697');note('H060-echo',{echo});
  await shot('border-h060-echo');await click(item('取消'));
  await shade();
  const tone=palette+' [data-word-theme-color="accent2"][data-word-tint="CC"]';
  const chosen=await evaluate(ui(tone)+'.style.getPropertyValue("--word-swatch")');
  const ref=await edit('H058-slot',read,()=>click(tone));
  assert.equal(ref.after[1].fmt.shading.fill.toUpperCase(),chosen.toUpperCase());
  const refView=await view();await shot('border-h058-slot');
  await click(tab('design'));await click(action('文档主题'));
  const changed=await edit('H058-theme',read,()=>click(item('山林')));
  const shade1=ref.after[1].fmt.shading,shade2=changed.after[1].fmt.shading;
  for(const fmt of [shade1,shade2]){
    assert.equal(fmt.themeFill,'accent2');assert.equal(fmt.themeFillTint,'CC');
  }
  assert.notEqual(shade1.fill,shade2.fill);
  const changedView=await view();assert.notEqual(refView[1].fill,changedView[1].fill);
  note('H058-rendered',{chosen,refView,changedView,shade1,shade2});
  await cold('H058-cold',read,d.p(4));
  const xml=strFromU8(unzipSync(readFileSync(d.copy))[main]);
  assert.ok(xml.includes('w:themeFillTint="CC"')&&xml.includes('w:themeFill="accent2"'));
  passed('UI-H057','UI-H058','UI-H059','UI-H060');
}


const sides=['top','right','bottom','left'];
function tables(xml){
  // One independent case per grid. Author a contrasting blue dashed line on
  // each cell side so a mistaken outer/inner overwrite cannot pass as a no-op.
  const side=s=>'<w:'+s+' w:val="dashed" w:color="356899" w:sz="12"/>';
  const cell=(value,merge='',span=1)=>'<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="'+span*3100+'"/>'+
    (span>1?'<w:gridSpan w:val="'+span+'"/>':'')+(merge?'<w:vMerge w:val="'+merge+'"/>':'')+
    '<w:tcBorders>'+sides.map(side).join('')+'</w:tcBorders></w:tcPr>'+
    '<w:p><w:r><w:t>'+value+'</w:t></w:r></w:p></w:tc>';
  const row=(...cells)=>'<w:tr>'+cells.join('')+'</w:tr>';
  const grid=(id,rows)=>'<w:p><w:r><w:t>'+id+'</w:t></w:r></w:p>'+
    '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="6200"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
    '<w:tblGrid><w:gridCol w:w="3100"/><w:gridCol w:w="3100"/></w:tblGrid>'+rows+'</w:tbl>';
  const plain=row(cell('Alpha'),cell('Bravo'))+row(cell('Charlie'),cell('Delta'));
  const vertical=row(cell('One','restart'),cell('Bravo'))+row(cell('','continue'),cell('Delta'));
  const horizontal=row(cell('One','',2))+row(cell('Charlie'),cell('Delta'));
  const body=[grid('H066',plain),grid('H067',plain),grid('H068',plain),grid('H069',vertical),grid('H070',horizontal)].join('');
  return xml.replace('<w:body>','<w:body>'+body);
}
const grids=w=>w.blocks.filter(b=>b.type==='table').slice(0,5);
const tableQuery=t=>'.office-page table[data-word-table="'+t.id+'"]';
const cells=w=>grids(w).map(t=>t.rows.flatMap(r=>r.cells.map(c=>({span:c.colSpan,merge:c.verticalMerge,borders:c.directCellProperties?.borders}))));
async function dragGrid(context,d,q){
  const {evaluate,ui,call}=context;
  await evaluate(ui(q)+'.scrollIntoView({block:"center"})');await d.idle();
  const [a,b]=await evaluate('('+function(table){
    return [table.rows[0].cells[0],Array.from(table.rows[1].cells).at(-1)].map((c,i)=>{
      const r=c.getBoundingClientRect();return {x:r.x+(i?r.width*.6:8),y:r.y+12};
    });
  }+')('+ui(q)+')');
  const move=(type,p,buttons)=>call('Input.dispatchMouseEvent',{type,...p,buttons,button:'left',clickCount:1});
  await move('mousePressed',a,1);await move('mouseMoved',b,1);await move('mouseReleased',b,0);
  await d.idle();
  const count=()=>evaluate(ui(q)+'.querySelectorAll("[data-word-cell-selected]").length');
  const chosen=await count();
  assert.ok(chosen>=3,JSON.stringify({q,a,b,chosen}));
  await d.click(tab('home'));assert.equal(await count(),chosen);
  return {a,b,chosen};
}
export async function shared(context){
  const d=await setup(context,'paragraph-shared',tables);
  const {shot,evaluate,ui,passed}=context;
  const labels=['所有框线','外侧框线','内部框线','内部横框线','内部竖框线'];
  const before=clean(cells(d.original));
  d.note('grid-source',{before});
  const queries=grids(d.original).map(tableQuery);
  assert.equal(queries.length,5);
  const inspect=q=>evaluate('('+function(table){
    return {collapse:getComputedStyle(table).borderCollapse,cells:[...table.querySelectorAll('td')].map(td=>{
      const r=td.getBoundingClientRect(),s=getComputedStyle(td);
      return {text:td.textContent,cols:td.colSpan,rows:td.rowSpan,w:r.width,h:r.height,x:r.x,y:r.y,
        borders:['Top','Right','Bottom','Left'].map(k=>s['border'+k])};
    })};
  }+')('+ui(q)+')');
  for(const [t,label] of labels.entries()){
    const id='H0'+(66+t),q=queries[t];
    const selection=await dragGrid(context,d,q);
    d.note(id+'-selection',{q,selection,view:await inspect(q)});
    await d.click(edgeMenu);await shot('border-'+id+'-menu');
    const edit=await d.edit(id,cells,()=>d.click(item(label)+':enabled'));
    for(const n of [0,1,2,3,4])if(t!==n)assert.deepEqual(edit.before[n],edit.after[n]);
    const changes=edit.after[t].map((c,n)=>{
      const old=edit.before[t][n];
      assert.equal(c.span,old.span);assert.equal(c.merge,old.merge);
      return sides.filter(k=>{
        assert.equal(old.borders[k].style,'dashed');
        const fresh=c.borders[k];
        if(fresh.style==='single'){
          assert.equal(fresh.color,'#000000');assert.equal(fresh.size,.5);return true;
        }
        assert.deepEqual(fresh,old.borders[k]);return false;
      }).join(' ');
    });
    const after=await inspect(q);d.note(id+'-rendered',{changes,after});
    const expected=[
      [0,1,2,3].map(()=>sides.join(' ')),
      ['top left','top right','bottom left','right bottom'],
      ['right bottom','bottom left','top right','top left'],
      ['','bottom','','top'],
      ['','right','left'],
    ];
    assert.deepEqual(changes,expected[t]);
    assert.equal(after.collapse,'collapse');
    const c=after.cells;
    if(t<3){
      assert.equal(c.length,4);
      for(const [i,j,v,h] of [[0,1,1,3],[2,3,1,3],[0,2,2,0],[1,3,2,0]]){
        assert.equal(c[i].borders[v],c[j].borders[h]);
        assert.ok(c[i].borders[v].includes(t===1?'dashed':'solid'));
        assert.ok(Math.abs(v===1?c[i].x+c[i].w-c[j].x:c[i].y+c[i].h-c[j].y)<.2);
      }
    }else{
      assert.equal(c.length,3);
      assert.equal(t===3?c[0].rows:c[0].cols,2);
      const a=t===3?'h':'w';assert.ok(Math.abs(c[0][a]-c[1][a]-c[2][a])<.2);
      assert.equal(c[1].borders[t===3?2:1],c[2].borders[t===3?0:3]);
    }
    await shot('border-'+id+'-applied');
  }
  await d.cold('H066-H070-cold',cells,queries[0]);
  for(const [i,q] of queries.entries())assert.ok((await inspect(q)).cells.length===(i<3?4:3));
  passed('UI-H066','UI-H067','UI-H068','UI-H069','UI-H070');
}


export async function dialog(context){
  const d=await setup(context,'paragraph-dialog',tables);
  const {click,menu,note,fill,idle}=d;
  const {shot,evaluate,ui,passed}=context;
  const details=()=>evaluate('('+function(form){
    const value=k=>form.elements.namedItem(k);
    const scope=value('surface').value;
    const sample=form.querySelector('.word-border-sample');
    return {scope,scopes:[...value('surface').options].map(o=>o.value),shadeScope:value('shadeSurface').value,
      mode:value(scope+'mode').value,modes:[...value(scope+'mode').options].map(o=>o.value),
      stroke:value(scope+'style').value,weight:value(scope+'width').value,
      style:sample.style.borderTopStyle,width:sample.style.borderTopWidth,surface:sample.dataset.surface,
      active:[...form.querySelectorAll('select[name$=style]:enabled')].map(n=>n.name),
      buttons:form.querySelectorAll('[data-side]:not([hidden])').length};
  }+')('+ui(modal+' form')+')');
  const inspect=async(id,scope)=>{
    const result=await details();
    note('H071-'+id,result);
    assert.equal(result.scope,scope);assert.equal(result.surface,scope);assert.equal(result.shadeScope,scope);
    assert.deepEqual(result.active,[scope+'style']);
    assert.deepEqual(result.modes,scope==='text'?['none','box']:['none','box','custom']);
    assert.equal(result.buttons,scope==='text'?0:4);
    await shot('border-h071-'+id);return result;
  };
  const start=await d.status(),original=sha(d.copy);
  // Exercise the same public AST command contract as a non-UI caller.
  const {createDocxDocumentSession:open}=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
  const bytes=readFileSync(d.copy),scratch=open(file,bytes);
  const apply=format=>scratch.apply({kind:'word.setRunFormat',paragraphId:scratch.ast().word.blocks[0].id,
    startOffset:0,endOffset:3,format});
  const base={style:'single',width:.5,space:0};
  const invalid=[{style:'unregistered'},{width:0},{width:.31},{width:12.125},{space:-1},{space:32},{color:'red'},{unmodeled:0}]
    .map(change=>({border:{...base,...change}}));
  invalid.push({shading:{pattern:'nil',fill:'#123456'}},{shading:{pattern:'pct25',fill:'none'}});
  for(const value of invalid){
    assert.throws(()=>apply(value),/Invalid DOCX character format property/);
    assert.deepEqual(scratch.serialize(),bytes);
  }
  note('H071-native-reject',{invalid,unchanged:true});
  const cancel=async key=>{
    await click(button('取消'));await idle();
    assert.equal((await d.status()).cursor,start.cursor);
    assert.equal(sha(d.copy),original);assert.deepEqual((await d.word()).blocks,d.original.blocks);
    note('H071-cancel-'+key,{cursor:start.cursor,unchangedBlocks:true,unchangedFile:original});
  };
  await d.pick(0);await menu('边框和底纹…');
  assert.deepEqual((await inspect('caret','paragraph')).scopes,['paragraph']);
  await cancel('caret');
  assert.equal(await d.select(d.p(0),d.p(0),0,3),'H06');
  await menu('边框和底纹…');
  await fill('paragraphmode','box');await fill('paragraphstyle','double');await fill('paragraphwidth','2.25');
  const boxed=await inspect('paragraph','paragraph');
  assert.deepEqual(boxed.scopes,['paragraph','text']);assert.equal(boxed.style,'double');assert.equal(boxed.width,'4.5px');
  await fill('surface','text');await fill('textmode','box');await fill('textstyle','dotted');
  const text=await inspect('text','text');assert.equal(text.style,'dotted');
  await fill('surface','paragraph');assert.deepEqual(await details(),boxed);
  await cancel('text');
  const table=tableQuery(grids(d.original)[0]),p=table+' td p[data-paragraph]';
  await d.clickGlyph(p,1);await idle();await click(tab('home'));
  assert.equal(await d.select(p,p,0,4),'Alph');
  await menu('边框和底纹…');
  const cell=await inspect('table','table');assert.equal(cell.style,'dashed');
  assert.deepEqual(cell.scopes,['paragraph','text','table']);
  await fill('tablestyle','double');await fill('tablewidth','3');
  const modified=await inspect('table-change','table');assert.equal(modified.style,'double');
  await fill('surface','text');await inspect('table-text','text');
  await fill('surface','paragraph');await inspect('table-paragraph','paragraph');
  await fill('surface','table');assert.deepEqual(await details(),modified);
  await cancel('table');
  const read=w=>({caption:para(w.blocks[0]),shading:w.blocks[0].runs.map(r=>r.shading),table:cells(w)[0]});
  await d.pick(0);await menu('边框和底纹…');
  await fill('paragraphmode','box');await fill('paragraphstyle','double');await fill('paragraphwidth','2.25');
  await fill('paragraphcolor','#1557a6');
  const box=await d.edit('H071-commit-paragraph',read,d.submit);
  for(const side of sides)assert.equal(box.after.caption.fmt.borders[side].style,'double');
  assert.deepEqual(box.before.table,box.after.table);
  await d.select(d.p(0),d.p(0),0,3);await menu('边框和底纹…');
  await fill('paragraphmode','none');await fill('surface','text');await fill('textmode','box');
  await fill('textstyle','dotted');await fill('textwidth','1.5');
  await fill('textcolor','#b63020');
  await click(button('底纹'));await fill('textfill','#ffe8a4');await fill('textpattern','pct25');
  const dotted=await d.edit('H071-commit-text',read,d.submit);
  assert.deepEqual(dotted.before.table,dotted.after.table);
  assert.deepEqual(dotted.before.caption.fmt,dotted.after.caption.fmt);
  const runs=dotted.after.caption.runs;note('H071-bounded',{runs});
  assert.equal(runs[0][0],'H06');assert.equal(runs[0][3].style,'dotted');assert.equal(runs[0][3].width,1.5);
  assert.equal(runs[1][3],null);
  assert.equal(runs[0][3].color.toUpperCase(),'#B63020');
  assert.equal(dotted.after.shading[0].pattern,'pct25');assert.equal(dotted.after.shading[1],null);
  await d.clickGlyph(p,1);await idle();await click(tab('home'));await menu('边框和底纹…');
  await fill('tablestyle','double');await fill('tablewidth','3');
  const painted=await d.edit('H071-commit-cell',read,d.submit);
  assert.deepEqual(painted.before.caption,painted.after.caption);
  assert.deepEqual(painted.before.table[3],painted.after.table[3]);
  for(const key of sides){
    const b=painted.after.table[0].borders[key];
    assert.equal(b.style,'double');assert.equal(b.size,3);
  }
  assert.equal(painted.after.table[1].borders.left.style,'double');
  assert.equal(painted.after.table[2].borders.top.style,'double');
  const themes=async()=>{
    const prior=await evaluate('document.documentElement.dataset.theme');
    const readColor=()=>evaluate('('+function(caption,td){
      const edge=caption.querySelector('[data-word-border-edge=top]'),text=caption.querySelector('[data-word-run-border]');
      const color=n=>getComputedStyle(n).borderTopColor;
      return {paragraph:color(edge),text:color(text),cell:color(td),fill:getComputedStyle(text).backgroundColor,
        pattern:getComputedStyle(text).backgroundImage.includes('gradient')};
    }+')('+ui(d.p(0))+','+ui(table+' td')+')');
    for(const theme of ['light','dark']){
      await chooseWorkbenchTheme(context,theme);await d.observe(d.p(0)+' [data-word-run-border]');await idle();
      const colors=await readColor();note('H071-authored-'+theme,{colors});
      assert.deepEqual(colors,{paragraph:'rgb(21, 87, 166)',text:'rgb(182, 48, 32)',cell:'rgb(53, 104, 153)',
        fill:'rgb(255, 232, 164)',pattern:true});
      await shot('border-h071-'+theme);
    }
    if(prior!=='dark')await chooseWorkbenchTheme(context,prior);await idle();
  };
  await themes();
  await d.cold('H071-cold',read,d.p(0));
  passed('UI-H071');
}
