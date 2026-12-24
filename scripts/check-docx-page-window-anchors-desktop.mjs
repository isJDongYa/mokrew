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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { probe } from './check-docx-page-geometry-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

const name='docx-01-operations-handbook.docx';
export const anchorWindowFiles=[name];
const sha=b=>createHash('sha256').update(b).digest('hex');
const id=n=>'word:para:'+(15300000+n);
const page='.document-body .office-page[data-document-page]';
const sheet=n=>page+'[data-document-page="'+n+'"]';
const line=(n,p=1)=>sheet(p)+' p[data-paragraph="'+id(n)+'"]';
const para=(i,content,breakBefore=false)=>'<w:p w14:paraId="'+(15300000+i)+'"><w:pPr>'+
  (breakBefore?'<w:pageBreakBefore/>':'')+'<w:spacing w:before="0" w:after="0"/></w:pPr><w:r>'+content+'</w:r></w:p>';
const text=s=>'<w:t>'+s+'</w:t>';
const base='North Bank gauge reading';
const head='Daily status';
const after='Daily status 2';

async function seed(c,t){
  const { createDocxDocumentSession:open }=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
  const source=join(process.env.MOKREW_TEST1_DIR||process.env.MOKREW_TEST_FIXTURES,'__echoink_document_fixtures__','docx',name);
  const hash=sha(readFileSync(source)),file=join(c.project,name);
  assert.notEqual(source,file);
  assert.equal(sha(readFileSync(file)),hash);
  t.prepare(xml=>{
    const drawing=xml.match(/<w:drawing><wp:inline[\s\S]*?<\/wp:inline><\/w:drawing>/u)?.[0];
    assert.ok(drawing);
    const rows=Array.from({length:27},(_,i)=>'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="520" w:hRule="atLeast"/>'+
      (i?'':'<w:tblHeader/>')+'</w:trPr><w:tc>'+para(i+2,text(i?'Bank '+i:head))+'</w:tc></w:tr>').join('');
    const content=para(0,text(base))+para(1,drawing.replaceAll('cx="5532120" cy="2285006"','cx="2766060" cy="1142503"'))+
      '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4600"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
      '<w:tblGrid><w:gridCol w:w="4600"/></w:tblGrid>'+rows+'</w:tbl>'+
      Array.from({length:101},(_,i)=>para(i+100,text('Remote '+i),true)).join('')+
      '<w:sectPr><w:pgSz w:w="8900" w:h="7600"/><w:pgMar w:left="720" w:right="720" w:top="500" w:bottom="500" w:header="150" w:footer="150" w:gutter="0"/></w:sectPr>';
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+content+'</w:body>');
  });
  const session=open(name,readFileSync(file));
  session.apply({kind:'word.addComment',startParagraphId:id(0),endParagraphId:id(0),startOffset:6,endOffset:10,
    author:'River team',date:'2026-12-16T08:00:00Z',text:'Confirm station'});
  writeFileSync(file,session.save());
  t.report('seed',{name,source:hash,input:sha(readFileSync(file))});
  return ()=>assert.equal(sha(readFileSync(source)),hash);
}

function screen(){
  const all=q=>Array.from(document.querySelectorAll('.document-body .office-page '+q));
  const number=node=>Number(node.closest('[data-document-page]').dataset.documentPage);
  const picture=all('[data-word-picture]')[0];
  const header=all('tr:has(th) p[data-paragraph]').filter(p=>p.dataset.paragraph==='word:para:15300002');
  const glyph=all('p[data-paragraph="word:para:15300000"]')[0];
  if(!glyph)return null;
  const selected=window.getSelection();
  const coord=(node,offset)=>{
    const p=(node?.nodeType===1?node:node?.parentElement)?.closest('p[data-paragraph]');
    if(!p)return null;
    const r=document.createRange();
    r.selectNodeContents(p);r.setEnd(node,offset);
    return [number(p),p.dataset.paragraph,r.toString().length];
  };
  const scale=Math.round(100*glyph.closest('[data-document-page]').getBoundingClientRect().width/glyph.closest('[data-document-page]').offsetWidth);
  const image=picture?.matches('img')?picture:picture?.querySelector('img');
  const box=image?.getBoundingClientRect();
  const marked=Array.from(CSS.highlights.get('word-comment-selected')??[],range=>{
    const r=document.createRange();r.setStart(range.startContainer,range.startOffset);r.setEnd(range.endContainer,range.endOffset);
    return {from:coord(range.startContainer,range.startOffset),to:coord(range.endContainer,range.endOffset),text:r.toString()};
  });
  return {scale,body:glyph.textContent,picture:image&&{id:picture.dataset.wordPicture,para:picture.closest('p').dataset.paragraph,
      page:number(picture),width:Math.round(box.width*100/scale),height:Math.round(box.height*100/scale),natural:[image.naturalWidth,image.naturalHeight]},
    header:header.map(p=>({id:p.dataset.paragraph,text:p.textContent,page:number(p),row:p.closest('tr').dataset.wordRow,
      cell:p.closest('th').dataset.wordCell,repeat:p.closest('tr').hasAttribute('data-word-repeated-header')})),
    marker:all('[data-word-comment-marker]').map(n=>({id:n.dataset.wordCommentMarker,para:n.closest('p')?.dataset.paragraph,page:number(n)})),
    marked,focus:coord(selected.focusNode,selected.focusOffset),anchor:coord(selected.anchorNode,selected.anchorOffset),selected:selected.toString()};
}

export async function checkPageWindowAnchors(c){
  const t=probe(c,name),d=localDocxDriver(c),sourceIntact=await seed(c,t);
  const ribbon='.document-ribbon:not([hidden]) ';
  const idle=()=>c.evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const capture=async tag=>{
    await idle();
    // A resize can remount the page while its previous image is already decoded.
    const value=await c.until(async()=>{
      const current=await c.evaluate('('+screen+')()');
      return current?.picture?.natural[0]>0&&current;
    },'decoded source picture and paragraph on the same page mount');
    t.report(tag,value);
    return value;
  };
  const layout=async (index,title)=>c.until(async()=>{
    try{
      const result=await t.read({scope:'page',page:index,limit:100});
      if(result.layoutId&&result.items.length)return result;
    }catch(error){if(!/排版|布局|分页|可见/u.test(error.message))throw error}
  },title);
  const partial=async(title,target)=>{
    const snapshots=await Promise.all([1,2].map(i=>layout(i,title)));
    t.report(title,snapshots);
    for(const [i,source] of snapshots.entries()){
      assert.equal(source.layoutId,snapshots[0].layoutId);
      const h=source.items.find(p=>p.paragraphId===id(2));
      assert.ok(h&&h.rowId&&h.cellId);
      assert.deepEqual([h.repeated,h.startOffset,h.endOffset,h.text],[i>0,0,target.length,target]);
    }
    return snapshots;
  };
  await c.resize(1540,952);await c.openOffice(name,page);
  const first=await capture('first');
  assert.ok(first.header.length>=2&&first.header[1].repeat);
  const count=await c.evaluate('document.querySelectorAll('+JSON.stringify(page)+').length');
  assert.ok(count>100);
  const controller='.document-reading-controls:not([hidden]) .page-controls input[type="number"]';
  await c.valueOf(controller,String(count));
  await c.until(()=>c.evaluate('!document.querySelector('+JSON.stringify(line(0))+')&&document.querySelector(".document-body").textContent.includes("Remote 100")'),'dispose offscreen page');
  await c.shot('window-end');
  await c.valueOf(controller,'1');
  const returned=await capture('returned');
  assert.deepEqual(returned.header,first.header);
  assert.deepEqual(returned.picture,first.picture);
  assert.deepEqual(returned.marker,first.marker);
  await c.mouseClick('button.document-mode[aria-label="编辑"]');
  await d.observe(line(0));
  const model=await d.word(),comment=model.comments[0],start=await partial('pages',head);
  assert.deepEqual([comment.startParagraphId,comment.startOffset,comment.endOffset],[id(0),6,10]);
  const known=async(tag,expected=head)=>{
    const value=await capture(tag);
    assert.equal(value.body,base);
    assert.equal(value.picture.para,id(1));assert.equal(value.picture.id,first.picture.id);
    assert.deepEqual(value.picture.natural,[920,380]);
    assert.ok(Math.abs(value.picture.width-290)<=2&&Math.abs(value.picture.height-120)<=2);
    const reference=start[0].items.find(p=>p.paragraphId===id(2));
    assert.ok(value.header.length>=2);
    for(const h of value.header){
      assert.equal(h.id,reference.paragraphId);assert.equal(h.row,reference.rowId);assert.equal(h.cell,reference.cellId);
      assert.equal(h.repeat,h.page!==1);assert.equal(h.text,expected);
    }
    return value;
  };
  const checkComment=async tag=>{
    await d.clickGlyph(line(0),8);
    await c.until(()=>c.evaluate('!!CSS.highlights.get("word-comment-selected")?.size'),'highlight annotated characters');
    const s=await known(tag);
    assert.deepEqual(s.focus,[1,id(0),8]);
    assert.deepEqual(s.marked,[{from:[1,id(0),6],to:[1,id(0),10],text:'Bank'}]);
    assert.ok(s.marker.some(m=>m.para===id(0)&&m.page===1&&m.id===comment.id));
  };
  await c.mouseClick(ribbon+'[role=tab][aria-label="审阅"]');await c.mouseClick(ribbon+'button[aria-label="批注窗格"]');
  await d.observe('[data-word-comment-locate="'+comment.id+'"]');
  await checkComment('before-zoom');
  await c.mouseClick('.word-zoom-controls button[aria-label="放大"]');
  const zoomed=await known('zoomed');
  assert.ok(zoomed.scale>first.scale);
  assert.deepEqual(zoomed.focus,[1,id(0),8]);
  await checkComment('comment');
  await c.shot('window-comment');
  assert.equal(await d.select(line(0),line(0),6,16),'Bank gauge');
  const selected=await known('selected');
  assert.deepEqual(selected.focus,[1,id(0),16]);
  await c.mouseClick('.word-zoom-controls button[aria-label="缩小"]');
  const restored=await known('restored');
  assert.deepEqual(restored.focus,selected.focus);assert.deepEqual(restored.anchor,selected.anchor);
  assert.equal(restored.selected,selected.selected);
  await c.shot('window-range');
  await c.mouseClick(line(1)+' [data-word-picture]');await d.observe(line(1)+' [data-word-picture][data-selected]');
  await c.shot('window-picture');
  await d.press('Escape','Escape',27);
  await d.clickGlyph(line(2,2),head.length);
  const cursor=await d.cursor();assert.deepEqual([cursor.id,cursor.page,cursor.offset],[id(2),2,head.length]);
  const revision=(await d.status()).revision;
  await d.typing(' 2');
  const has=expected=>w=>w.blocks.find(b=>b.type==='table').rows[0].cells[0].blocks[0].text===expected;
  await c.until(async()=>has(after)(await d.word()),'edit source through repeated header');
  const changed=await partial('changed',after);
  await known('repeated',after);await c.shot('window-header');
  // The layout fingerprint may stay the same if no line breaks move.
  // Compare the publication serial and the actual AST version separately.
  assert.ok(changed[0].layoutSerial>start[0].layoutSerial);
  assert.ok((await d.status()).revision>revision);
  const report={id:await c.activeDocument(),view:'word-paper-positions',revision,environment:start[0].environment,
    serial:changed[0].layoutSerial+1,pages:start.map(old=>({label:old.label,sectionId:old.sectionId,
      width:old.paper.width,height:old.paper.height,spans:old.items.map(p=>({paragraphId:p.paragraphId,start:p.startOffset,end:p.endOffset}))}))};
  let reason;
  await assert.rejects(c.host.runtime.dispatch('document.preview',report),error=>{
    reason=error.message;return /版本.*过期|stale/iu.test(reason);
  });
  const stable=await partial('stable',after);
  assert.equal(stable[0].layoutId,changed[0].layoutId);
  await d.roundtrip(has(head),has(after));await known('redone',after);
  await t.reopen();await known('reopened',after);
  const word=await d.word();
  assert.equal(word.comments[0].startOffset,6);assert.equal(word.comments[0].endOffset,10);
  assert.equal(word.blocks.find(b=>b.type==='table').rows.filter(r=>r.repeatHeader).length,1);
  sourceIntact();await c.shot('window-reopened');
  t.report('window-actions',{count,cursor,revision,reason,layoutId:stable[0].layoutId,undo:head,redo:after,reopened:true});
  c.passed('LY-16');
}
