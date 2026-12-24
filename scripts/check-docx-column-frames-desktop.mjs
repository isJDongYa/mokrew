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
// Test explicitly sized columns and object origins against independent paper geometry.
import assert from 'node:assert/strict';
import {book} from './check-docx-story-paper-desktop.mjs';
import {strFromU8,strToU8} from 'fflate';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';
export {floatFixtures} from './check-docx-page-geometry-desktop.mjs';
import {floatFixtures} from './check-docx-page-geometry-desktop.mjs';
const row=(n,runs)=>'<w:p w14:paraId="533A000'+n+'"><w:pPr><w:snapToGrid w:val="0"/>'+
  '<w:spacing w:line="480" w:lineRule="exact" w:before="0" w:after="0"/></w:pPr><w:r>'+runs+'</w:r></w:p>';
const columns=(widths,gaps)=>'<w:cols w:equalWidth="0" w:num="3" w:sep="1" w:space="240">'+
  widths.map((w,i)=>'<w:col w:w="'+w*20+'"'+(gaps[i]?' w:space="'+gaps[i]*20+'"':'')+'/>').join('')+'</w:cols>';
const text=s=>'<w:t>'+s+'</w:t>';
const widths=[100,135,155],gaps=[12,18,0],changed=[128,124,134],distances=[20,14,0];
function seed(xml){
  const anchor=xml.match(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/u)[0]
    .replace(/<wp:positionH\b[\s\S]*?<\/wp:positionH>/u,'<wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH>')
    .replace(/<(wp:extent|a:ext) cx="[0-9]+" cy="[0-9]+"/gu,'<$1 cx="381000" cy="254000"')
    .replace(/<wp:wrap[^>]+\/>/u,'<wp:wrapNone/>');
  const split='<w:br w:type="column"/>';
  const body=row(1,text('One'))+row(2,split+text('Two'))+row(3,split+text('Three'))+
    row(4,text('Anchor')+'<w:drawing>'+anchor+'</w:drawing>')+row(5,text('End'))+
    '<w:sectPr><w:pgSz w:w="9600" w:h="11200"/><w:pgMar w:left="600" w:right="600" w:top="960" w:bottom="960" w:header="330" w:footer="330"/>'+
    columns(widths,gaps)+'</w:sectPr>';
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>');
}
function inspect(){
  const pages=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'));
  const paper=pages[0],rect=paper.getBoundingClientRect(),unit=.75*paper.offsetWidth/rect.width;
  const box=e=>{
    const b=e.getBoundingClientRect();
    return {x:Math.round((b.left-rect.left)*unit),y:Math.round((b.top-rect.top)*unit),width:Math.round(b.width*unit),height:Math.round(b.height*unit)};
  };
  const columns=Array.from(paper.querySelectorAll('.word-column'),col=>{
    const ps=Array.from(col.querySelectorAll('p[data-paragraph]')).filter(p=>p.textContent.trim());
    return {...box(col),paragraphs:ps.map(p=>[p.dataset.paragraph,p.textContent,box(p)]),
      rule:Math.round((parseFloat(col.style.getPropertyValue('--word-column-rule'))||0)*.75*2)};
  });
  return {count:pages.length,columns,drawings:Array.from(paper.querySelectorAll('[data-word-floating-anchor]'),
    d=>({anchor:d.dataset.wordFloatingAnchor,...box(d)}))};
}
export async function columnFrames(c){
  const {test,d,capture,start,reopen}=sample(c,floatFixtures[0],'column-origin');
  test.prepare(seed);
  await start();
  const check=async(label,edited)=>{
    const sizes=edited?changed:widths,spaces=edited?distances:gaps;
    const view=await c.until(async()=>{
      const v=await c.evaluate('('+inspect+')()');
      return v.columns[0]?.width===sizes[0]&&v;
    },label+' widths');
    const pages=await test.pages('frames-'+label);
    await capture(label,{view});await c.shot('frames-'+label);
    assert.equal(view.count,1);
    assert.deepEqual(view.columns.map(v=>v.width),sizes);
    assert.deepEqual(view.columns.map(v=>v.rule),spaces);
    assert.deepEqual(view.columns.map(v=>v.paragraphs.map(p=>p[1])),[['One'],['Two'],['Three','Anchor','End']]);
    let x=30;
    for(const [i,box] of view.columns.entries()){
      assert.equal(box.x,x);assert.equal(box.y,48);assert.equal(box.paragraphs[0][2].y,48);
      x+=sizes[i]+spaces[i];
    }
    assert.equal(x,450);
    assert.deepEqual(view.drawings,[{anchor:'word:para:533A0004',x:420,y:72,width:30,height:20}]);
    assert.deepEqual(pages.flatMap(p=>p.items).map(item=>item.text).filter(Boolean),['One','Two','Three','Anchor','End']);
    return view;
  };
  const before=await check('base',false);
  await test.edit({kind:'word.setSectionLayout',sectionId:'word:section:0',columns:{count:3,spacing:20,separator:true,
    items:changed.map((width,i)=>({width,...(i<2?{spacing:distances[i]}:{})}))}});
  const after=await check('edited',true);
  await d.history('撤销');assert.deepEqual(await check('undo',false),before);
  await d.history('重做');assert.deepEqual(await check('redo',true),after);
  const saved=await reopen();
  assert.equal(saved.match(/w:type="column"/gu)?.length,2);assert.match(saved,/wp:positionH relativeFrom="column"/u);
  assert.deepEqual(await check('cold',true),after);
  c.passed('FL-15');
}

export {book};
function noteSeed(xml,parts){
  // Preserve the live footnote and add independent chapter headers.
  const rel='word/_rels/document.xml.rels',types='[Content_Types].xml';
  const word='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const prefix='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  for(const name of ['A','B']){
    const part='header'+name+'.xml';
    assert.ok(!parts['word/'+part]);
    parts['word/'+part]=strToU8('<w:hdr xmlns:w="'+word+'"><w:p><w:r>'+text('Header '+name)+'</w:r></w:p></w:hdr>');
    parts[rel]=strToU8(strFromU8(parts[rel]).replace('</Relationships>',
      '<Relationship Id="rIdCol'+name+'" Target="'+part+'" Type="'+prefix+'/header"/></Relationships>'));
    parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>',
      '<Override PartName="/word/'+part+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'));
  }
  const sec=name=>'<w:sectPr><w:headerReference w:type="default" r:id="rIdCol'+name+'"/><w:type w:val="nextPage"/>'+
    '<w:pgSz w:w="9600" w:h="5600" w:orient="landscape"/><w:pgMar w:left="600" w:right="600" w:top="960" w:bottom="960" w:header="330" w:footer="330"/>'+
    '<w:lnNumType w:countBy="1" w:start="6" w:restart="newPage" w:distance="120"/>'+
    (name==='A'?columns(widths,gaps):'')+'</w:sectPr>';
  const split='<w:br w:type="column"/>';
  const table='<w:tbl><w:tblPr><w:tblW w:w="1500" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
    '<w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="2000" w:hRule="exact"/></w:trPr>'+
    '<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>'+row(7,text('Record'))+'</w:tc></w:tr></w:tbl>';
  const body=row(1,text('One')+'<w:footnoteReference w:id="1"/>')+row(2,split+text('Two'))+row(3,split+text('Three'))+
    [4,5,6].map(n=>row(n,text('Line '+n))).join('')+table+row(8,text('End')).replace('</w:pPr>',sec('A')+'</w:pPr>')+
    row(9,text('Chapter B'))+sec('B');
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>');
}
function tableFrame(){
  return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),page=>{
    const box=page.getBoundingClientRect(),scale=.75*page.offsetWidth/box.width;
    const measure=n=>{
      const r=n.getBoundingClientRect();
      return {x:Math.round((r.left-box.left)*scale),y:Math.round((r.top-box.top)*scale),height:Math.round(r.height*scale)};
    };
    const columns=Array.from(page.querySelectorAll('.word-column'));
    const notes=page.querySelector('.word-page-notes');
    return {index:+page.dataset.documentPage,section:page.dataset.wordSection,header:page.querySelector('header')?.textContent,
      lines:Array.from(page.querySelectorAll('[data-word-line-number]'),n=>[n.dataset.wordLineSource,+n.dataset.wordLineNumber]),
      columns:columns.map(n=>({...measure(n),text:n.textContent,width:Math.round(n.getBoundingClientRect().width*scale)})),
      note:notes&&{...measure(notes),value:notes.textContent},
      rows:Array.from(page.querySelectorAll('tr'),n=>({...measure(n),value:n.textContent,column:columns.indexOf(n.closest('.word-column'))})),
      body:Array.from(page.querySelectorAll('p[data-paragraph]')).filter(n=>!n.closest('header,.word-page-notes')).map(n=>n.dataset.paragraph)};
  });
}
export async function columnTable(c){
  const {test,d,capture,start,reopen}=sample(c,book[0],'column-table');
  test.prepare(noteSeed);await start();
  const check=async(label,expanded)=>{
    const pages=await c.until(async()=>{
      const v=await c.evaluate('('+tableFrame+')()');
      return v.length===(expanded?2:3)&&v[0].header&&v[0].lines.length>0&&v;
    },label+' page ownership');
    await capture(label,{pages});await c.shot('column-table-'+label);
    assert.deepEqual(pages.map(p=>p.header),expanded?['Header A','Header B']:['Header A','Header A','Header B']);
    assert.deepEqual(pages.flatMap(p=>p.body),Array.from({length:9},(_,i)=>'word:para:533A000'+(i+1)));
    const first=pages[0];
    assert.deepEqual(first.columns.map(v=>v.width),widths);
    assert.match(first.note.value,/source calibration window/u);
    assert.equal(pages.filter(p=>p.note).length,1);
    assert.equal(pages.flatMap(p=>p.rows).length,1);
    const table=pages[expanded?0:1].rows[0];
    assert.deepEqual([table.column,table.x,table.y,table.value],expanded?[2,295,144,'Record']:[0,30,48,'Record']);
    assert.equal(table.height,100);
    if(expanded)assert.ok(table.y+table.height<first.note.y);
    // A table consumes a line without painting a number in each cell.
    const marks=pages.map(p=>p.lines.map(([,n])=>n));
    assert.deepEqual(marks,expanded?[[7,8,9,10,11,12,14],[7]]:[[7,8,9,10,11,12],[8],[7]]);
    const agent=await test.pages('table-'+label);
    assert.deepEqual(agent.map(p=>p.sectionPage),expanded?[1,1]:[1,2,1]);
    return pages;
  };
  const before=await check('base',false);
  await test.edit({kind:'word.setSectionLayout',sectionId:'word:section:0',pageHeight:420,orientation:'landscape'});
  const after=await check('edited',true);
  await d.history('撤销');assert.deepEqual(await check('undo',false),before);
  await d.history('重做');assert.deepEqual(await check('redo',true),after);
  const saved=await reopen();
  assert.equal(saved.match(/w:type="column"/gu)?.length,2);
  assert.equal(saved.match(/w:restart="newPage"/gu)?.length,2);
  assert.equal(saved.match(/<w:sectPr\b/gu)?.length,2);
  assert.match(saved,/<w:footnoteReference w:id="1"/u);
  assert.deepEqual(await check('cold',true),after);
  c.passed('WM-13');
}

export async function columnSpan(c){
  const content='分栏后的文字应依次读出，每个字符恰好出现一次。'.repeat(12);
  const {test,d,capture,start,reopen}=sample(c,book[0],'column-span');
  test.prepare((xml,parts)=>noteSeed(xml,parts).replace(/<w:p w14:paraId="533A0002">[\s\S]*?(?=<w:p w14:paraId="533A0008">)/u,row(2,text(content))));
  await start();
  function inspect(){
    const pages=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'));
    return pages.map(p=>{
      const edge=p.getBoundingClientRect(),scale=.75*p.offsetWidth/edge.width;
      return {header:p.querySelector('header')?.textContent,columns:Array.from(p.querySelectorAll('.word-column'),col=>{
        const box=col.getBoundingClientRect();
        return {x:Math.round((box.left-edge.left)*scale),width:Math.round(box.width*scale),
          pieces:Array.from(col.querySelectorAll('p[data-paragraph="word:para:533A0002"]'),n=>{
            const r=n.getBoundingClientRect();
            return {y:Math.round((r.top-edge.top)*scale),width:Math.round(r.width*scale),start:+n.dataset.wordFragmentStart||0,text:n.textContent};
          })};
      })};
    });
  }
  const check=async(label,edited)=>{
    const sizes=edited?changed:widths,spaces=edited?distances:gaps;
    const pages=await c.until(async()=>{
      const data=await c.evaluate('('+inspect+')()');
      return data[0]?.columns[0]?.width===sizes[0]&&data;
    },label+' span settled');
    await capture(label,{pages});await c.shot('span-'+label);
    assert.ok(pages.length>=3);assert.equal(pages.at(-1).header,'Header B');
    const fragments=[];
    let offset=0;
    for(const [index,p] of pages.slice(0,-1).entries()){
      assert.equal(p.header,'Header A');
      assert.deepEqual(p.columns.map(col=>col.width),sizes);
      let x=30;
      for(const [j,column] of p.columns.entries()){
        assert.equal(column.x,x);x+=sizes[j]+spaces[j];
        if(!index)assert.equal(column.pieces.length,1);
        for(const part of column.pieces){
          assert.equal(part.start,offset);assert.equal(part.width,column.width);
          assert.equal(part.y,index||j?48:72);
          assert.ok(part.text.length>0);assert.equal(content.slice(offset,offset+part.text.length),part.text);
          fragments.push([index+1,offset,part.text]);offset+=part.text.length;
        }
      }
    }
    assert.equal(offset,content.length);
    const agent=await test.pages('span-'+label);
    const items=agent.flatMap(p=>p.items).filter(v=>v.paragraphId==='word:para:533A0002');
    assert.deepEqual(items.map(v=>[v.physical,v.startOffset,v.text]),fragments);
    return pages;
  };
  const before=await check('base',false);
  await test.edit({kind:'word.setSectionLayout',sectionId:'word:section:0',columns:{count:3,spacing:20,separator:true,
    items:changed.map((width,i)=>({width,...(i<2?{spacing:distances[i]}:{})}))}});
  const after=await check('edited',true);
  await d.history('撤销');assert.deepEqual(await check('undo',false),before);
  await d.history('重做');assert.deepEqual(await check('redo',true),after);
  const xml=await reopen();assert.ok(xml.includes(content));assert.deepEqual(await check('cold',true),after);
  c.passed('LY-08');
}
