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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const tablePageFlowFixtures=['docx-90-spillway-separate-stories.docx','docx-03-repeated-table-headers.docx'];
const labels=Array.from({length:41},(_,i)=>'Line-'+String(i+1).padStart(3,'0'));
const headers=['Check-A','Check-B'];
const main='word/document.xml';
const note='word/annotations/field-notes.xml';
const lines='<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/>';
export function fixture(xml,parts,guards=false) {
  if (!guards) assert.match(strFromU8(parts[note]),/<w:footnote w:id="9">/u);
  let count=0;
  const p=(text,ref=false)=>'<w:p w14:paraId="AC'+String(++count).padStart(6,'0')+'"><w:pPr>'+lines+'</w:pPr>'+
    '<w:r><w:t>'+text+'</w:t></w:r>'+(ref?'<w:r><w:footnoteReference w:id="9"/></w:r>':'')+'</w:p>';
  const cell=(width,body,props='')=>'<w:tc><w:tcPr><w:tcW w:w="'+width+'" w:type="dxa"/>'+props+'</w:tcPr>'+body+'</w:tc>';
  const row=(cells,props='')=>'<w:tr><w:trPr>'+props+'</w:trPr>'+cells+'</w:tr>';
  const table=(widths,rows)=>'<w:tbl><w:tblPr><w:tblW w:w="'+widths.reduce((a,b)=>a+b)+'" w:type="dxa"/><w:tblBorders>'+
    ['top','left','bottom','right','insideH','insideV'].map(k=>'<w:'+k+' w:val="single" w:sz="12" w:color="27486A"/>').join('')+
    '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'+
    widths.map(w=>'<w:gridCol w:w="'+w+'"/>').join('')+'</w:tblGrid>'+rows+'</w:tbl>';
  const nested=table([2160],row(cell(2160,p('Nested-1')))+row(cell(2160,p('Nested-2'))));
  const ordinary=(text,props='')=>row(cell(1800,p(text))+cell(2400,p(text+'-2'))+cell(3000,p(text+'-3')),props);
  const headerOnly=()=>table([7200],Array.from({length:17},(_,i)=>
    row(cell(7200,p('Only-'+i)),'<w:tblHeader/>')).join(''));
  const mergedHeader=()=>table([1800,5400],
    row(cell(1800,p('Shared'),'<w:vMerge w:val="restart"/>')+cell(5400,p('Upper')),'<w:tblHeader/>')+
    row(cell(1800,'<w:p/>','<w:vMerge/>')+cell(5400,p('Lower')),'<w:tblHeader/>')+
    row(cell(1800,p('Item'))+cell(5400,labels.slice(0,19).map(t=>p(t)).join('')),'<w:cantSplit/>'));
  const body=guards ? headerOnly()+p('Boundary')+mergedHeader() : table([1800,2400,3000],
    headers.map(t=>ordinary(t,'<w:tblHeader/>')).join('')+ordinary('Before')+
    row(cell(1800,p('Merged'),'<w:vMerge w:val="restart"/>')+cell(2400,p('Inset')+nested+p('Inset-end'))+
      cell(3000,labels.map((t,i)=>p(t,i===17)).join('')),'<w:cantSplit/>')+
    row(cell(1800,'<w:p/>','<w:vMerge/>')+cell(2400,p('End-2'))+cell(3000,p('End-3')))+ordinary('After'));
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+p('Finish')+
    '<w:sectPr><w:pgSz w:w="8640" w:h="6720"/>'+
    '<w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body>');
}

function inspect() {
  return [...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(page=>{
    const box=page.getBoundingClientRect(), scale=box.width/page.offsetWidth;
    const pos=el=>[(el.getBoundingClientRect().top-box.top)/scale,(el.getBoundingClientRect().bottom-box.top)/scale];
    const table=page.querySelector('table[data-word-table]');
    const notes=page.querySelector('.word-page-notes');
    return {page:Number(page.dataset.documentPage),capacity:box.height/scale-parseFloat(getComputedStyle(page).paddingBottom),
      notes:notes&&pos(notes),refs:page.querySelectorAll('[data-word-note-ref]').length,
      entries:page.querySelectorAll('[data-word-note-key="footnote:9"]').length,
      rows:Array.from(table?.rows??[],r=>({id:r.dataset.wordRow,repeated:r.hasAttribute('data-word-repeated-header'),
        fragment:r.dataset.wordRowFragment,span:pos(r),cells:Array.from(r.cells,c=>({id:c.dataset.wordCell,col:c.dataset.wordColumn,
          border:getComputedStyle(c).borderBottomWidth,rows:c.rowSpan,span:pos(c),
          paragraphs:Array.from(c.querySelectorAll('p[data-paragraph]'),p=>({id:p.dataset.paragraph,
            text:p.innerText.replaceAll('\u200b',''),span:pos(p)}))}))}))};
  });
}

export async function checkTablePageFlow(context) {
  const {project,until,evaluate,shot,passed}=context;
  const name=tablePageFlowFixtures[0], copy=assertTestCopy(project,name);
  const test=probe(context,name);
  const {clickGlyph,select,typing,cursor,status,history,word}=localDocxDriver(context);
  test.prepare(fixture);
  const input=copy.check();
  assert.notEqual(input,copy.hash);
  const parts=()=>unzipSync(readFileSync(join(project,name)));
  const original=parts();
  await test.open();
  const snapshot=()=>evaluate('('+inspect.toString()+')()');
  const first=await snapshot();
  test.report('flow-initial',first);
  const pages=await test.pages('flow-metrics');
  const reasons=pages.flatMap(p=>p.metrics.decisions.map(d=>d.reason));
  console.log('Initial',first.map(p=>[p.page,p.rows.length,p.rows.at(-1)?.span,p.capacity]),reasons);
  await shot('table-page-flow-initial');
  assert.ok(reasons.includes('cant-split-relaxed'));
  assert.ok(!reasons.includes('row-overflow'));
  assert.ok(first.length>=4&&first.length<9);
  const data={name,source:copy.hash,input,reasons,edits:[],layouts:{}};
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const unchanged=first[0].rows.slice(0,2).map(r=>({id:r.id,cells:r.cells.map(c=>c.id)}));
  const ids=first[0].rows.slice(0,2).map(r=>r.cells[0].paragraphs[0].id);
  const entries=pages.flatMap(p=>p.items);
  const editTarget=entries.find(i=>i.text==='Line-029');
  assert.ok(editTarget.physical>2);
  const targets=[...ids.map((paragraphId,i)=>({paragraphId,physical:2,text:headers[i],replacement:'Audit'})),
    {...editTarget,replacement:'Read'}];
  const selector=(id,page)=>'.document-body .office-page'+(page?'[data-document-page="'+page+'"]':'')+' p[data-paragraph="'+id+'"]';
  const expected=new Map();
  const verify=(current,metrics,label)=>{
    const decisions=metrics.flatMap(p=>p.metrics.decisions);
    assert.ok(!decisions.some(d=>d.reason==='row-overflow'));
    assert.ok(decisions.some(d=>d.reason==='merge-split'));
    assert.equal(metrics.length,current.length);
    assert.equal(current.length,first.length);
    const values=metrics.flatMap(p=>p.items).filter(i=>!i.repeated);
    const originals=entries.filter(i=>!i.repeated);
    assert.deepEqual(values.map(i=>[i.paragraphId,i.cellId,i.text]),originals.map(i=>[i.paragraphId,i.cellId,expected.get(i.paragraphId)??i.text]));
    const all=values.map(i=>i.text);
    assert.deepEqual(all.filter(t=>/^(Line|Read)-/u.test(t)),labels.map(t=>t==='Line-029'&&expected.has(editTarget.paragraphId)?'Read-029':t));
    assert.deepEqual(all.filter(t=>/^(Merged|Inset|Nested|End-|After|Before|Finish)/u.test(t)),
      ['Before','Before-2','Before-3','Merged','Inset','Nested-1','Nested-2','Inset-end','End-2','End-3','After','After-2','After-3','Finish']);
    const summary=[];
    for (const page of current) {
      const items=metrics[page.page-1].items;
      const start=page.rows.slice(0,2);
      assert.ok(Math.abs(page.capacity-408)<1,'page '+page.page+' expanded to '+page.capacity);
      if (!page.rows.length) {assert.deepEqual(items.map(i=>i.text),['Finish']);continue}
      assert.equal(page.rows.filter(r=>r.repeated).length,page.page===1?0:2);
      assert.deepEqual(start.map(r=>({id:r.id,cells:r.cells.map(c=>c.id)})),unchanged);
      for(const [i,row] of start.entries()){
        const head=row.cells[0].paragraphs[0];
        assert.equal(head.id,ids[i]);
        assert.equal(head.text,expected.get(head.id)??headers[i]);
        assert.ok(items.some(item=>item.paragraphId===ids[i]&&item.repeated===(page.page>1)&&item.rowId===row.id&&item.cellId===row.cells[0].id));
      }
      const stop=page.notes?.[0]??page.capacity;
      let bottom=0;
      for (const row of page.rows) {
        assert.ok(row.span[0]>=bottom-.1 && row.span[1]<=stop+.1,'table exceeds page '+page.page+' or overlaps footnote');
        assert.deepEqual(row.cells.map(c=>c.col),['0','1','2']);
        for (const cell of row.cells) for(const para of cell.paragraphs){
          assert.ok(para.span[0]>=row.span[0] && para.span[1]<=row.span[1]);
          const source=items.find(i=>i.paragraphId===para.id);
          assert.ok(source&&source.text.length);
          assert.equal(para.text,source.text+(source.text==='Line-018'?'1':''));
        }
        bottom=row.span[1];
      }
      const matches=items.filter(i=>/^(Line|Read)-/u.test(i.text));
      summary.push({page:page.page,headerIds:start.map(r=>r.id),first:matches.at(0)?.text,last:matches.at(-1)?.text,
        lines:matches.length,bottom,stop,entries:page.entries,refs:page.refs});
    }
    const notes=current.filter(p=>p.entries||p.refs);
    assert.equal(notes.length,1);
    assert.ok(notes[0].entries===1&&notes[0].refs===1&&notes[0].notes[1]<=409);
    const physicalRows=current.flatMap(p=>p.rows).filter(r=>!r.repeated);
    const long=physicalRows.filter(r=>r.id===editTarget.rowId);
    assert.equal(long[0].fragment,'start');
    assert.ok(long.length>2&&long.slice(1).every(r=>r.fragment==='continuation'));
    for(const row of long) {
      assert.equal(row.cells[2].id,editTarget.cellId);
      assert.equal(row.cells[2].border,'2px');
      assert.equal(row.cells[0].border,'0px');
      assert.equal(row.cells[0].id,long[0].cells[0].id);
    }
    const tail=physicalRows[physicalRows.indexOf(long.at(-1))+1];
    assert.equal(tail.cells[0].id,long[0].cells[0].id);
    assert.equal(tail.cells[0].border,'2px');
    assert.equal(tail.cells[0].paragraphs.length,0);
    assert.equal(tail.cells[1].paragraphs[0].text,'End-2');
    data.layouts[label]=summary;
    if (label!=='initial') assert.deepEqual(summary,data.layouts.initial);
  };
  verify(first,pages,'initial');
  const copies=(id,text,count)=>until(async()=>{
    const values=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector(id))+'),e=>e.innerText)');
    return values.length===count&&values.every(v=>v===text);
  },'all '+count+' paper copies of '+text);
  for(const {paragraphId:id,physical:page,text,replacement} of targets) {
    const key=selector(id,page);
    const length=text.indexOf('-');
    const after=replacement+text.slice(length);
    const count=entries.filter(e=>e.paragraphId===id).length;
    const target=entries.find(e=>e.paragraphId===id&&!e.repeated);
    assert.equal(entries.filter(e=>e.paragraphId===id&&!e.repeated).length,1);
    const baseline=(await status()).cursor;
    await clickGlyph(key,2);
    assert.equal((await cursor()).page,page);
    assert.equal(await select(key,key,0,length),text.slice(0,length));
    const selection=await evaluate(`(()=>{const s=getSelection(),p=s.focusNode.parentElement.closest('p');return {
      page:Number(p.closest('[data-document-page]').dataset.documentPage),
      id:p.dataset.paragraph,rowId:p.closest('tr').dataset.wordRow,cellId:p.closest('td,th').dataset.wordCell,
      text:s.toString()}})()`);
    assert.deepEqual(selection,{page,id,rowId:target.rowId,cellId:target.cellId,text:text.slice(0,length)});
    await typing(replacement);
    await copies(id,after,count);
    const caret=await cursor();
    assert.deepEqual([caret.id,caret.page,caret.offset,caret.visible],[id,page,replacement.length,true]);
    assert.equal((await status()).cursor,baseline+1);
    await shot('table-page-flow-edit-'+page+'-'+id.slice(-4));
    await history('撤销');
    await copies(id,text,count);
    assert.equal((await status()).cursor,baseline);
    await history('重做');
    await copies(id,after,count);
    assert.equal((await status()).cursor,baseline+1);
    expected.set(id,after);
    const match=await test.read({scope:'search',query:after});
    assert.deepEqual(match.items.map(item=>item.paragraphId),[id]);
    data.edits.push({selection,after,caret,count,undo:baseline,redo:baseline+1});
    test.report('flow-progress',data);
  }
  await idle();
  verify(await snapshot(),await test.pages('flow-edited'),'edited');
  const source=(await word()).blocks[0];
  assert.equal(source.rows.length,6);
  assert.ok(source.rows[3].cantSplit);
  assert.deepEqual(source.rows.map(r=>!!r.repeatHeader),[true,true,false,false,false,false]);
  await test.reopen();
  await idle();
  const reopened=await snapshot();
  test.report('flow-reopened',reopened);
  verify(reopened,await test.pages('flow-reopened-metrics'),'reopened');
  const logical=await test.read({scope:'table',id:source.id,limit:20});
  assert.equal(logical.items.length,6);
  assert.equal(new Set(logical.items.map(r=>r.id)).size,6);
  const repeated=logical.items.filter(r=>r.repeatHeader);
  assert.deepEqual(repeated.map(r=>r.id),unchanged.map(h=>h.id));
  for(const [i,head]of repeated.entries()){
    assert.deepEqual(head.cells[0].paragraphIds,[ids[i]]);
    assert.equal((await test.read({scope:'paragraph',id:ids[i]})).text,expected.get(ids[i]));
  }
  data.headers=logical.items;
  const saved=parts();
  data.saved=copy.check();
  assert.notEqual(data.saved,input);
  assert.deepEqual(Object.keys(saved).sort(),Object.keys(original).sort());
  assert.deepEqual(Object.keys(saved).filter(k=>!Buffer.from(saved[k]).equals(original[k])),[main]);
  const xml=strFromU8(saved[main]);
  for (const [tag,count] of Object.entries({tbl:2,tr:8,tblHeader:2,vMerge:2,cantSplit:1,footnoteReference:1})) {
    assert.equal([...xml.matchAll(new RegExp('<w:'+tag+'(?=[\\s/>])','gu'))].length,count,tag);
  }
  const runs=[...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(m=>m[1]).join('');
  for(const after of expected.values()) assert.equal(runs.split(after).length,2);
  assert.match(xml,/<w:footnoteReference w:id="9"\s*\/>/u);
  for (const text of ['Check-B','Line-018','Line-029','End-2']) {
    const item=entries.find(i=>i.text===text&&(text!=='Check-B'||i.physical===2));
    const anchor=selector(item.paragraphId,item.physical);
    await evaluate('document.querySelector('+JSON.stringify(anchor)+').closest(".office-page").scrollIntoView({block:"center",behavior:"instant"})');
    await idle();
    await shot('table-page-flow-reopen-'+item.physical);
  }
  const guardName=tablePageFlowFixtures[1];
  const guardCopy=assertTestCopy(project,guardName);
  const guard=probe(context,guardName);
  guard.prepare((xml,parts)=>fixture(xml,parts,true));
  const guardInput=guardCopy.check();
  await context.toggleMax(false);
  await guard.open();
  const guardPages=await guard.pages('flow-guards');
  const authored=guardPages.flatMap(p=>p.items);
  const only=authored.filter(item=>item.text.startsWith('Only-'));
  assert.deepEqual(only.map(i=>i.text),Array.from({length:17},(_,i)=>'Only-'+i));
  assert.ok(only.every(i=>!i.repeated)&&new Set(only.map(i=>i.physical)).size===2);
  assert.deepEqual(authored.filter(i=>i.text.startsWith('Line-')).map(i=>i.text),labels.slice(0,19));
  const merged=authored.filter(i=>i.text==='Shared');
  assert.ok(merged.length>=2&&merged.slice(1).every(i=>i.repeated&&i.cellId===merged[0].cellId));
  const mergedSelector='.document-body th[data-word-cell="'+merged[0].cellId+'"]';
  const spans=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(mergedSelector)+'),cell=>cell.rowSpan)');
  assert.deepEqual(spans,merged.map(()=>2));
  const guardDecisions=guardPages.flatMap(p=>p.metrics.decisions.map(d=>d.reason));
  assert.ok(guardDecisions.includes('cant-split-relaxed'));
  assert.ok(!guardDecisions.some(reason=>reason==='row-overflow'||reason==='merge-split'));
  assert.equal(guardCopy.check(),guardInput);
  data.guards={name:guardName,source:guardCopy.hash,input:guardInput,pages:guardPages.length,
    headerOnlyRows:only.length,headerOnlyPages:only.map(i=>i.physical),mergedSpans:spans,guardDecisions};
  test.report('table-page-flow',data);
  passed('DOCX-TB-08','DOCX-FL-29','DOCX-FL-30');
}

// A two-track master spans both a page boundary and a later vertical
// continuation. Its text cursor must advance independently of the right track.
export async function checkMergedPageFlow(context) {
  const {project,until,evaluate,shot,passed,tree}=context;
  const [name]=tablePageFlowFixtures;
  const copy=assertTestCopy(project,name),test=probe(context,name);
  const d=localDocxDriver(context);
  test.prepare((xml,parts)=>fixture(xml,parts)
    .replace('<w:gridCol w:w="1800"/>','<w:gridCol w:w="900"/><w:gridCol w:w="900"/>')
    .replaceAll('<w:tcW w:w="1800" w:type="dxa"/>','$&<w:gridSpan w:val="2"/>'));
  const result={name,source:copy.hash,input:copy.check(),build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),stages:[]};
  const original='Merged';
  const added=Array.from({length:36},(_,i)=>' '+String(i+1).padStart(2,'0')+' 簇').join('');
  const expanded=original+added;
  await test.open();
  const {id,rows}=(await d.word()).blocks[0];
  const [master]=rows[3].cells;
  const paragraphId=master.blocks[0].id;
  const target='[data-paragraph="'+paragraphId+'"]';
  const inspectState=async(label,value)=>{
    await until(async()=>(await evaluate('Array.from(document.querySelectorAll(".document-body '+target.replaceAll('"','\\"')+'"),p=>p.textContent).join("")'))===value,'paint '+label);
    const pages=await test.pages('merged-'+label);
    const read=await test.read({scope:'table',id,limit:20});
    const author=await test.read({scope:'paragraph',id:paragraphId,limit:500});
    const tracks=await evaluate(`Array.from(document.querySelectorAll('.document-body tr[data-word-row="${rows[3].id}"]'),r=>({
      page:Number(r.closest('[data-document-page]').dataset.documentPage),fragment:r.dataset.wordRowFragment,
      cells:Array.from(r.cells,c=>({id:c.dataset.wordCell,col:Number(c.dataset.wordColumn),span:c.colSpan,
        items:Array.from(c.querySelectorAll('p[data-paragraph]'),p=>p.textContent)}))}))`);
    const progress=pages.flatMap(p=>p.items.filter(i=>i.rowId===rows[3].id));
    const fragments=progress.filter(i=>i.paragraphId===paragraphId);
    const {cursor,revision,dirty}=await d.status();
    const stage={label,cursor,revision,dirty,tracks,fragments,table:read.items};
    result.stages.push(stage);test.report('merged-flow',result);
    assert.equal(author.text,value);
    assert.equal(read.items.length,6);
    assert.ok(!read.gridIssues);
    assert.ok(read.items.every(r=>r.cells[0].colSpan===2&&r.cells.length===3));
    assert.equal(read.items[3].cells[0].rowSpan,2);
    assert.equal(read.items[4].cells[0].masterCellId,master.id);
    assert.deepEqual(read.items.map(row=>row.repeatHeader),[true,true,false,false,false,false]);
    assert.ok(tracks.length>=3);
    assert.ok(tracks.slice(1).every(r=>r.fragment==='continuation'));
    for(const row of tracks) {
      assert.deepEqual(row.cells.map(c=>c.id),rows[3].cells.map(c=>c.id));
      assert.deepEqual(row.cells.map(c=>[c.col,c.span]),[[0,2],[2,1],[3,1]]);
    }
    assert.equal(tracks.flatMap(t=>t.cells[0].items).join(''),value);
    assert.deepEqual(progress.filter(i=>i.cellId===rows[3].cells[2].id).map(i=>i.text),labels);
    assert.deepEqual(tracks.flatMap(t=>t.cells[1].items),['Inset','Nested-1','Nested-2','Inset-end']);
    assert.equal(fragments.map(i=>i.text).join(''),value);
    if(value!==original){
      assert.ok(fragments.length>1);
      assert.ok(fragments.length<tracks.length);
      assert.ok(tracks.at(-1).cells[0].items.length===0&&tracks.at(-1).cells[2].items.length>0);
    }
    return stage;
  };
  const initial=await inspectState('initial',original);
  const replace=(from,to)=>test.edit({kind:'word.editTextSelection',paragraphId,startOffset:original.length,endOffset:from.length,text:to.slice(original.length)});
  await replace(original,expanded);
  const changed=await inspectState('expanded',expanded);
  assert.equal(changed.cursor,initial.cursor+1);
  await shot('both-tracks-advanced');
  await d.history('撤销');
  assert.deepEqual((await inspectState('undo',original)).tracks,initial.tracks);
  await d.history('重做');
  assert.deepEqual((await inspectState('redo',expanded)).tracks,changed.tracks);
  await test.reopen();
  const cold=await inspectState('reopened',expanded);
  assert.deepEqual(cold.tracks,changed.tracks);
  await shot('both-tracks-reopened');
  result.saved=copy.check();
  const xml=strFromU8(unzipSync(readFileSync(join(project,name)))[main]);
  assert.equal((xml.match(/<w:gridSpan w:val="2"/gu)||[]).length,6);
  assert.equal((xml.match(/<w:vMerge[\s/]/gu)||[]).length,2);
  await context.mouseClick('button.document-mode[aria-label="编辑"]');
  await d.observe('.document-body[data-word-paper-editor]');
  await replace(expanded,original);
  assert.deepEqual((await inspectState('shortened',original)).tracks,initial.tracks);
  await d.history('撤销');
  assert.deepEqual((await inspectState('restored',expanded)).tracks,changed.tracks);
  test.report('merged-flow',result);
  passed('DOCX-07-FL-02');
}
