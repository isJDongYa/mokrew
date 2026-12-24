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
import {strFromU8,strToU8} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const gridFiles=['docx-68-south-reach-grid-and-floating-table.docx'];
export const initialFiles=['docx-04-multilingual-formatting.docx'];
const settle=context=>context.evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
const inspect=async(context,fn)=>{
  await settle(context);
  return context.evaluate('('+fn.toString()+')()');
};

// Measure printed characters rather than inferring wrap or grid spacing from style alone.
function linePositions(){
  return [...document.querySelectorAll('.document-body .office-page')].map(page=>{
    const frame=page.getBoundingClientRect(), scale=frame.width/page.offsetWidth;
    const points=v=>Math.round(v*.75/scale*100)/100;
    return [...page.querySelectorAll('p[data-paragraph]')].map(p=>{
      const box=p.getBoundingClientRect();
      const lines=[],range=new Range(),walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      const vertical=getComputedStyle(p).writingMode.startsWith('vertical');
      for(let t=walker.nextNode();t;t=walker.nextNode()){
        if(t.parentElement.closest('.word-drop-cap'))continue;
        for(let i=0;i<t.length;i++){
          if(!t.data[i].trim())continue;
          range.setStart(t,i);
          range.setEnd(t,i+1);
          const r=range.getBoundingClientRect();
          if(!r.height||!r.width)continue;
          const at=points(vertical?frame.right-r.right:r.top-frame.top);
          if(!lines.length||Math.abs(lines.at(-1).at-at)>1)
            lines.push({at,left:points(r.left-box.left),first:t.data[i],length:0});
          lines.at(-1).last=t.data[i];
          lines.at(-1).length++;
        }
      }
      const cap=p.querySelector('.word-drop-cap')?.getBoundingClientRect();
      return {lineHeight:getComputedStyle(p).lineHeight,zoom:scale,id:p.dataset.paragraph.slice(-8),lines,top:points(box.top-frame.top),cell:!!p.closest('td,th'),
        height:points(box.height),indent:cap&&points(cap.right-box.left),capHeight:cap&&points(cap.height),
        advance:[...p.querySelectorAll('.word-run')].map(r=>parseFloat(getComputedStyle(r).letterSpacing)||0)};
    });
  });
}
const paragraph=(id,body,pr='')=>'<w:p w14:paraId="'+id+'"><w:pPr><w:spacing w:before="0" w:after="0"/>'+pr+'</w:pPr>'+body+'</w:p>';
const run=(s,pr='')=>'<w:r><w:rPr><w:sz w:val="20"/>'+pr+'</w:rPr><w:t>'+s+'</w:t></w:r>';
export async function checkGridPitch(context){
  const test=probe(context,gridFiles[0]);
  const block=run('甲乙丙')+run('丁戊己','<w:snapToGrid w:val="0"/>')+
    '<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:br/><w:t>庚辛</w:t><w:br/><w:t>壬癸</w:t></w:r>';
  const on=paragraph('12600001',block),off=paragraph('12600002',block,'<w:snapToGrid w:val="0"/>');
  const cell=(n,pr)=>'<w:tc>'+paragraph(n,block,pr)+'</w:tc>';
  const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid><w:tr>'+
    cell('12600003','')+cell('12600004','<w:snapToGrid w:val="0"/>')+'</w:tr></w:tbl>';
  test.prepare((xml,parts)=>{
    const settings='word/settings.xml';
    const flags=strFromU8(parts[settings]);
    assert.doesNotMatch(flags,/<w:adjustLineHeightInTable\b/u);
    parts[settings]=strToU8(flags.replace('<w:compat>','<w:compat><w:adjustLineHeightInTable/>'));
    return xml.replace('<w:p w14:paraId="00006806">',on+off+table+'$&')
      .replace('<w:docGrid w:type="lines" w:linePitch="360"/>','<w:docGrid w:type="linesAndChars" w:linePitch="480" w:charSpace="8192"/>');
  });
  await test.open();
  const verify=async(label,snap)=>{
    const pages=await context.until(async()=>{
      const pages=await inspect(context,linePositions);
      const first=pages.flat().find(p=>p.id==='12600001');
      return first&&(first.lineHeight==='32px')===snap&&pages;
    },'published paragraph grid '+label);
    test.report('k126-'+label,pages);
    assert.ok(pages[0].some(p=>p.id==='00006801'));
    const annex=pages.findIndex(pp=>pp.some(p=>p.id==='12600001'));
    assert.ok(annex>0);
    const compared=pages[annex].filter(p=>p.id.startsWith('1260'));
    assert.equal(compared.length,4);
    for(const [i,p] of compared.entries()){
      const active=i===0?snap:i===2;
      assert.equal(p.cell,i>=2);
      assert.equal(p.lines.length,3);
      const step=p.lines.slice(1).map((l,j)=>l.at-p.lines[j].at);
      assert.ok(step.every(v=>v>0&&(active?Math.abs(v-24)<.25:v<22)),JSON.stringify({p,step}));
      assert.ok(Math.abs(p.advance[0]-8/3)<.01);
      assert.equal(p.advance[1],0);
      assert.equal(p.lines[2].last,'癸');
    }
    return compared;
  };
  const before=await verify('before',true);
  await test.edit({kind:'word.setParagraphFormat',paragraphId:'word:para:12600001',paragraphFormat:{snapToGrid:false}});
  const changed=await verify('changed',false);
  await context.shot('docx-k126-snap-off');
  await test.history('撤销');
  assert.deepEqual(await verify('undo',true),before);
  await test.history('重做');
  assert.deepEqual(await verify('redo',false),changed);
  await test.reopen();
  assert.deepEqual(await verify('cold',false),changed);
  context.passed('DOCX-K-126');
}

export async function checkInitial(context){
  const test=probe(context,initialFiles[0]);
  const {word}=localDocxDriver(context);
  const id='word:para:12800001',after='word:para:12800002';
  const body='鹭'+'沿岸观测记录请逐项核查潮位变化'.repeat(17);
  test.prepare(xml=>xml.replace('<w:body>','$&'+paragraph('12800001',run(body),
    '<w:ind w:right="3300"/><w:snapToGrid w:val="0"/>').replace('w:before="0"','w:before="0" w:line="400" w:lineRule="exact"')+
    paragraph('12800002',run('下一段'))));
  await test.open();
  const verify=async(label,moved)=>{
    const lines=await context.until(async()=>{
      const all=(await inspect(context,linePositions)).flat();
      const body=all.find(p=>p.id==='12800001'),target=all.find(p=>p.id==='12800002');
      return body?.capHeight&&target&&(body.top>target.top)===moved
        &&(label==='before'||body.lines[0].length<before.lines[0].length)&&all;
    },'updated drop cap '+label);
    const p=lines.find(p=>p.id==='12800001');
    test.report('k128-'+label,p);
    assert.ok(p.lines.length>5);
    assert.equal(p.top>lines.find(p=>p.id==='12800002').top,moved);
    assert.ok(Math.abs(p.capHeight-60)<.3);
    assert.ok(p.lines.slice(0,3).every(l=>Math.abs(l.left-p.indent-6)<.4),JSON.stringify(p.lines.slice(0,4)));
    assert.ok(p.lines.slice(3).every(l=>Math.abs(l.left)<.3));
    assert.equal((await test.read({scope:'search',query:'鹭'})).items.length,1);
    return p;
  };
  await test.edit({kind:'word.addDropCap',paragraphId:id,variant:'drop',lines:3,spacing:6});
  const before=await verify('before',false);
  const [cap,p]=(await word()).blocks;
  assert.equal(cap.text,'鹭');
  assert.equal(p.text,body.slice(1));
  await test.edit({kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:p.text.length,format:{fontSize:13}});
  const enlarged=await verify('larger',false);
  assert.ok(enlarged.lines[0].length<before.lines[0].length);
  await test.edit({kind:'word.moveParagraphs',paragraphIds:[cap.id,id],targetParagraphId:after,position:'after'});
  const moved=await verify('moved',true);
  await context.shot('docx-k128-moved');
  await test.history('撤销');
  assert.deepEqual(await verify('undo',false),enlarged);
  await test.history('重做');
  assert.deepEqual(await verify('redo',true),moved);
  await test.reopen();
  assert.deepEqual(await verify('cold',true),moved);
  context.passed('DOCX-K-128');
}

function gauge(){
  const page=document.querySelector('.document-body .office-page');
  const table=page.querySelector('table[data-word-floating-table]');
  const box=table?.getBoundingClientRect(),frame=page.getBoundingClientRect();
  const factor=.75*page.offsetWidth/frame.width;
  const text=[...page.querySelectorAll('p[data-paragraph]')].find(p=>p.textContent.startsWith('Take the new reading'));
  if(!text)return;
  const paragraph=text.getBoundingClientRect();
  const range=new Range(),iterator=document.createTreeWalker(text,NodeFilter.SHOW_TEXT),lines=[];
  while(iterator.nextNode()){
    range.selectNodeContents(iterator.currentNode);
    for(const r of range.getClientRects()){
      if(!r.width||!r.height)continue;
      lines.push({left:(r.left-paragraph.left)*factor,
        aboveBottom:box&&(box.bottom-r.top)*factor,belowTop:box&&(r.bottom-box.top)*factor});
    }
  }
  return {width:box?.width*factor,offset:box&&(box.top-frame.top)*factor,
    right:box&&(box.right-paragraph.left)*factor,x:box&&(box.left+box.right)/2,y:box&&(box.top+box.bottom)/2,
    text:text.textContent,wrapped:text.hasAttribute('data-word-wrapped'),lines,
    handles:document.querySelectorAll('.word-table-handles:not([hidden]),.word-table-insert-target:not([hidden])').length};
}
export async function checkFloatClearance(context){
  const test=probe(context,gridFiles[0]);
  const {word}=localDocxDriver(context);
  test.prepare(xml=>xml.replace('<w:tbl>',paragraph('15500001',run(''))+'$&'));
  await test.open();
  const [title,anchor,t,body]=(await word()).blocks;
  assert.equal(t.type,'table');
  const read=(condition,label)=>context.until(async()=>{
    const data=await inspect(context,gauge);
    return data&&condition(data)&&data;
  },'floating table '+label);
  const verify=async(label,condition)=>{
    const result=await read(condition,label);
    test.report('k155-'+label,result);
    const {lines,text}=result;
    assert.equal(text.trimEnd(),body.text.trimEnd());
    const narrow=lines.filter(l=>l.aboveBottom>1&&l.belowTop>1);
    assert.ok(narrow.length>1&&narrow.every(l=>l.left>=result.right+4),JSON.stringify(result).slice(0,550));
    assert.ok(lines.some(l=>l.aboveBottom<0&&l.left<1));
    return result;
  };
  const before=await verify('before',s=>s.width>0);
  await test.edit({kind:'word.resizeTable',tableId:t.id,measuredColumns:[t.width.value],measuredRows:[],widthScale:1.15,heightScale:1});
  const larger=await verify('larger',s=>s.width-before.width>9);
  await test.edit({kind:'word.setParagraphFormat',paragraphId:title.id,paragraphFormat:{spaceAfter:40}});
  const lower=await verify('lower',s=>s.offset-larger.offset>15);
  await context.shot('docx-k155-expanded');
  await test.edit({kind:'word.joinParagraphs',paragraphId:anchor.id,nextParagraphId:body.id,deleteTableIds:[t.id]});
  const clear=async label=>{
    const data=await read(s=>!s.width&&!s.wrapped,label);
    test.report('k155-'+label,data);
    assert.equal(data.text.trimEnd(),body.text.trimEnd());
    assert.ok((await word()).blocks.some(b=>b.text===body.text),'retain the terminal column break in the AST');
    assert.ok(Math.abs(data.lines[0].left)<.5);
    for(const {x,y} of [before,lower]){
      const point={x,y};
      await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
      await settle(context);
      assert.ok(await context.evaluate('!document.elementFromPoint('+x+','+y+')?.closest("table,.word-table-handles,.word-table-insert-target")'));
      assert.equal((await inspect(context,gauge)).handles,0);
    }
    assert.ok(!(await word()).blocks.some(b=>b.id===t.id||b.type==='table'));
  };
  await clear('delete');
  await context.shot('docx-k155-deleted');
  await test.history('撤销');
  await verify('undo',s=>Math.abs(s.width-lower.width)<.1&&Math.abs(s.offset-lower.offset)<.1);
  await test.history('重做');
  await clear('redo');
  await test.reopen();
  await clear('reopen');
  context.passed('DOCX-K-155');
}
