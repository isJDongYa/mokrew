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
// Word geometry probes use only isolated file-tree copies. Read all logical
// content from the active AST and compare it with the physical fragments.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const limitFixtures=['docx-15-paragraph-pagination.docx'];
export const tableFixtures=['docx-03-repeated-table-headers.docx','docx-23-valve-marker-pictures.docx'];
export const floatFixtures=['docx-24-gantry-clearance-anchors.docx'];
export const headerFixtures=['docx-69-tidal-intake-headers.docx',tableFixtures[1]];
const main='word/document.xml';
const pageSelector='.document-body .office-page[data-document-page]';
export function probe(context,name) {
  const {project,openOffice,until,evaluate,resize,savedChecklistSamples:out,mouseClick,
    activeDocument,host,workspace,saveDocument,reopenSavedOffice}=context;
  const file=join(project,name);
  const write=(name,data)=>{if(out)writeFileSync(join(out,name),data)};
  const report=(name,data)=>write(name+'.json',JSON.stringify(data,null,2)+'\n');
  function prepare(transform) {
    const parts=unzipSync(readFileSync(file));
    parts[main]=strToU8(transform(strFromU8(parts[main]),parts));
    const bytes=zipSync(parts);
    writeFileSync(file,bytes);
    write('input-'+name,bytes);
  }
  async function open() {
    await resize(1550,936);
    await openOffice(name,pageSelector);
    const edit='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await mouseClick(edit);
    await until(()=>evaluate("Boolean(document.querySelector('.document-body .office-page p[data-word-paper-text]'))"),'mount editable paper');
  }
  const invoke=async(name,input)=>{
    const id=await activeDocument();
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{id,...input}});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString());
    assert.ok(result.ok,result.text);
    return JSON.parse(result.text);
  };
  const edit=async command=>invoke('document_edit',{revision:(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision,command});
  const read=async word=>(await invoke('document_read',{word})).content.word;
  const history=label=>mouseClick('.document-ribbon:not([hidden]) button[aria-label="'+label+'"]:enabled');
  const pages=async(label)=>{
    const count=await evaluate('document.querySelectorAll('+JSON.stringify(pageSelector)+').length');
    const first=await until(async()=>{
      try {
        const result=await read({scope:'page',page:1,limit:100});
        if(result.pageCount===count && result.metrics)return result;
      } catch(e){if(!String(e).match(/排版|页面|布局|分页/u))throw e}
    },'published page layout '+label+' '+count);
    const result=[first];
    for(let page=2;page<=count;page++)result.push(await read({scope:'page',page,limit:100}));
    assert.ok(result.every(p=>p.layoutId===first.layoutId && !p.nextOffset));
    report(label,result);
    return result;
  };
  const reopen=async()=>{
    await saveDocument();
    write('saved-'+name,readFileSync(file));
    await reopenSavedOffice(name,pageSelector);
  };
  return {open,prepare,read,edit,pages,history,report,reopen};
}

const exact='<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="600" w:lineRule="exact"/>';
const p=(text,pr='',line=exact)=>'<w:p><w:pPr>'+pr+line+'</w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
const section=(height=3600,width=8640)=>'<w:sectPr><w:pgSz w:w="'+width+'" w:h="'+height+'"/>'+
  '<w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr>';
function body(xml,contents) {
  assert.match(xml,/<w:body>/);
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+contents+'</w:body>');
}
const pageBreak='<w:pageBreakBefore/>';
const keep='<w:keepNext/>';
const lines='<w:keepLines/>';
const texts=pages=>pages.map(page=>page.items.map(i=>i.text));
const reasons=pages=>pages.flatMap(p=>p.metrics.decisions.map(d=>d.reason));
export async function checkPageLimits(context) {
  const test=probe(context,limitFixtures[0]);
  const heading=i=>p('Head '+i,keep)+p('Title '+i,keep)+p('Body '+i,lines);
  const oversize='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5400"/></w:tblGrid>'+
    '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="6800" w:hRule="atLeast"/></w:trPr>'+
    '<w:tc>'+p('Tall')+'</w:tc></w:tr><w:tr><w:tc>'+p('Next row')+'</w:tc></w:tr></w:tbl>';
  test.prepare(xml=>body(xml,p('Exact')+heading(1)+p('Short',pageBreak)+p('Extra')+heading(2)+
    Array.from({length:6},(_,i)=>p('Chain '+i,(i?'':pageBreak)+keep)).join('')+p('Last',lines)+
    p('fit',pageBreak)+p('Long '+('中'.repeat(210)),lines+'<w:widowControl/>')+
    oversize+p('After')+section()));
  await test.open();
  async function verify(label) {
    const pages=await test.pages('limits-'+label);
    const rows=texts(pages);
    console.log(label,rows.map(row=>row.map(t=>t.slice(0,10)).join('|')).join('/'),reasons(pages));
    assert.deepEqual(rows.slice(0,3),[['Exact','Head 1','Title 1','Body 1'],['Short','Extra'],['Head 2','Title 2','Body 2']]);
    assert.ok(pages.length<15 && rows.every(row=>row.length));
    assert.equal(rows.flat().slice(9).join(''),Array.from({length:6},(_,i)=>'Chain '+i).join('')+
      'LastfitLong '+('中'.repeat(210))+'TallNext rowAfter');
    for(const rule of ['keep-next','keep-next-relaxed','keep-lines-relaxed','paragraph-split','row-overflow'])
      assert.ok(reasons(pages).includes(rule),rule);
    const oversized=pages.flatMap(page=>page.metrics.decisions).find(d=>d.reason==='row-overflow');
    assert.ok(oversized.required>oversized.available && oversized.nodeId);
    return rows;
  }
  const start=await verify('wide');
  await context.shot('docx-page-limits');
  await context.resize(890,836);
  assert.deepEqual(await verify('narrow'),start);
  context.passed('DOCX-K-134','DOCX-K-137');
}

export function embeddedPicture(context,parts,relPart,originalSize=false) {
  const donor=unzipSync(readFileSync(join(context.project,tableFixtures[1])));
  const drawing=strFromU8(donor[main]).match(/<w:drawing>.*?<\/w:drawing>/u)[0];
  const id=drawing.match(/r:embed="([^"]+)"/)[1];
  const relationship=strFromU8(donor['word/_rels/document.xml.rels']).match(new RegExp('<Relationship Id="'+id+'"[^>]+/>'))[0];
  const source=relationship.match(/Target="([^"]+)"/)[1];
  const add=relationship.replace(id,'rIdInkPicture').replace(source,'media/test-picture.png');
  const rels=parts[relPart]?strFromU8(parts[relPart]):'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  parts[relPart]=strToU8(rels.replace('</Relationships>',add+'</Relationships>'));
  parts['word/media/test-picture.png']=donor['word/'+source];
  const types=strFromU8(parts['[Content_Types].xml']);
  if (!types.includes('Extension="png"'))parts['[Content_Types].xml']=strToU8(types.replace('</Types>',
    '<Default Extension="png" ContentType="image/png"/></Types>'));
  const embedded=drawing.replace('<w:drawing>','<w:drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">')
    .replace(id,'rIdInkPicture');
  return originalSize?embedded:embedded.replace('2157984','457200').replace('1348740','285750');
}

export async function checkTableFlow(context) {
  const {until,evaluate,mouseClick,shot,passed}=context;
  const test=probe(context,tableFixtures[0]);
  const cell=(val,align='top')=>'<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/><w:vAlign w:val="'+align+'"/></w:tcPr>'+val+'</w:tc>';
  const row=content=>'<w:tr><w:trPr><w:trHeight w:val="960" w:hRule="atLeast"/></w:trPr>'+content+'</w:tr>';
  const lead=p('A','',exact.replace('600','340'))+p('B','',exact.replace('600','340'));
  test.prepare((xml,parts)=>body(xml,p('Lead')+p('More')+'<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
    '<w:tblGrid>'+'<w:gridCol w:w="2400"/>'.repeat(3)+'</w:tblGrid>'+
    row(cell(lead)+cell(p('Center'),'center')+cell(p('Bottom'),'bottom'))+
    row(cell(p('Target'))+cell(p(''))+cell('<w:p><w:r>'+embeddedPicture(context,parts,'word/_rels/document.xml.rels')+'</w:r></w:p>','center'))+
    row(cell(p('Last'))+cell(p('End'))+cell(p('OK')))+
    '</w:tbl>'+p('Tail')+section(6480)));
  await test.open();
  const inspect=()=>evaluate("Array.from(document.querySelectorAll('.document-body .office-page tr[data-word-row]'),tr=>{const r=tr.getBoundingClientRect();return {top:r.y-tr.closest('.office-page').getBoundingClientRect().y,height:r.height,cells:Array.from(tr.cells,c=>{const p=c.querySelector('p[data-paragraph]'),box=p?.getBoundingClientRect();return {id:c.dataset.wordCell,para:p?.dataset.paragraph,offset:p?.dataset.wordFragmentStart,align:getComputedStyle(c).verticalAlign,start:box?.y-r.top,end:r.bottom-box?.bottom,text:c.textContent,images:c.querySelectorAll('img').length}})}})");
  const initial=await inspect();
  test.report('grid-start',initial);
  const [top,center,bottom]=initial[0].cells;
  const target=initial[1].cells[0];
  assert.ok(top.start<center.start && center.start<bottom.start && center.end>bottom.end);
  assert.ok(initial[1].cells[2].images && initial[1].cells[1].text.trim()==='');
  const original=await test.pages('table-start');
  const long='水位计与观测记录'.repeat(18);
  const para='p[data-paragraph="'+target.para+'"]';
  const wait=async expanded=>until(()=>evaluate("document.querySelectorAll("+JSON.stringify('.office-page '+para)+").length"+(expanded?'>1':'===1')),'table fragments '+expanded);
  const edit=(startOffset,endOffset,text)=>test.edit({kind:'word.editTextSelection',paragraphId:target.para,startOffset,endOffset,text});
  async function extended(label) {
    await wait(true);
    const rows=await inspect();
    test.report('grid-'+label,rows);
    assert.ok(rows[1].height>initial[1].height && rows.length>initial.length);
    const after=await test.pages('table-'+label);
    const pieces=after.flatMap(page=>page.items).filter(i=>i.paragraphId===target.para);
    assert.ok(pieces.length>1 && pieces.every(i=>i.cellId===target.id));
    assert.equal(pieces.map(i=>i.text).join(''),'Target'+long);
    assert.equal(after.flatMap(page=>page.items).map(i=>i.text).join(''),texts(original).flat().join('').replace('Target','Target'+long));
    return pieces;
  }
  await edit(6,6,long);
  const pieces=await extended('grown');
  const second='.office-page '+para+'[data-word-fragment-start="'+pieces[1].startOffset+'"]';
  await evaluate("document.querySelector("+JSON.stringify(second)+").scrollIntoView({block:'center'})");
  await mouseClick(second);
  const caret=await evaluate("(()=>{const s=getSelection(),p=s.anchorNode?.parentElement?.closest('p[data-paragraph]');return [p?.dataset.paragraph,p?.dataset.wordFragmentStart,p?.closest('td')?.dataset.wordCell]})()");
  test.report('caret',caret);
  assert.deepEqual(caret,[target.para,String(pieces[1].startOffset),target.id]);
  await shot('docx-k149-continuation');
  await test.history('撤销');
  await wait(false);
  assert.deepEqual(texts(await test.pages('table-undo')),texts(original));
  await test.history('重做');
  await extended('redo');
  await test.reopen();
  await extended('reopened');
  await edit(6,6+long.length,'');
  await wait(false);
  assert.deepEqual(texts(await test.pages('table-shrunk')),texts(original));
  const last=await inspect();
  assert.deepEqual(last.map(r=>[r.top,r.height]),initial.map(r=>[r.top,r.height]));
  passed('DOCX-K-145','DOCX-K-149');
}

export async function checkHeaderFlow(context) {
  const name=headerFixtures[0];
  const {project,shot,passed,evaluate,activeDocument,host,toggleMax,hit,until,ui}=context;
  const file=join(project,name);
  const original=readFileSync(file);
  const test=probe(context,name);
  async function close() {
    const id=await activeDocument();
    await toggleMax(false);
    const title='.tab button.title[aria-label='+JSON.stringify(name)+']';
    await hit('close header test',title+' ~ .tab-close');
    await until(()=>evaluate('!'+ui(title)),'closed header example');
    await host.runtime.dispatch('document.discard',{id});
  }
  async function snapshot(label) {
    const pages=await test.pages('headers-'+label);
    const rects=await evaluate("Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),page=>{const r=page.getBoundingClientRect(),h=page.querySelector('header'),b=Array.from(page.querySelectorAll('p[data-paragraph]')).find(p=>!p.closest('header,footer'));return [h?.getBoundingClientRect().bottom-r.y,b?.getBoundingClientRect().top-r.y,h?.querySelectorAll('img').length,h?.textContent]})");
    test.report('rects-'+label,rects);
    assert.equal(pages.length,6);
    return pages.map((p,i)=>[p.storyType,p.metrics.top,...rects[i]]);
  }
  await test.open();
  const baseline=await snapshot('before');
  await close();
  test.prepare((xml,parts)=>{
    const picture=embeddedPicture(context,parts,'word/_rels/header1.xml.rels');
    parts['word/header1.xml']=strToU8(strFromU8(parts['word/header1.xml']).replace('</w:hdr>',
      p('Raised header')+p('Second line')+'<w:p><w:r>'+picture+'</w:r></w:p></w:hdr>'));
    return xml;
  });
  await test.open();
  const grown=await snapshot('tall');
  console.log('header dimensions',JSON.stringify({baseline,grown}));
  for(const [i,r] of grown.entries()){
    if(r[0]!=='first')assert.deepEqual(r,baseline[i]);
    else {
      assert.ok(r[1]>baseline[i][1] && r[3]>baseline[i][3] && r[3]+.1>=r[2]);
      assert.equal(r[4],1);
    }
  }
  assert.equal(grown.filter(r=>r[0]==='first').length,2);
  await shot('docx-k191-expanded');
  await test.edit({kind:'word.editPageStory',action:'setText',story:'header',type:'first',sectionId:'word:section:0',
    paragraph:1,slot:0,text:'Revised header'});
  const updated=async value=>until(()=>evaluate("document.querySelector('.office-page header').textContent.includes("+JSON.stringify(value)+")"),value);
  await updated('Revised header');
  await test.history('撤销');
  await updated('Raised header');
  await test.history('重做');
  await updated('Revised header');
  await test.reopen();
  await updated('Revised header');
  const restored=await snapshot('saved');
  for(const [i,r] of grown.entries())assert.deepEqual(restored[i].slice(0,5),r.slice(0,5));
  for(const part of ['word/header2.xml','word/header3.xml','word/_rels/header2.xml.rels'])
    assert.deepEqual(unzipSync(readFileSync(file))[part],unzipSync(original)[part]);
  await close();
  writeFileSync(file,original);
  await test.open();
  assert.deepEqual(await snapshot('restored'),baseline);
  passed('DOCX-K-191');
}

function floatingFigure(xml) {
  const originals=xml.match(/<w:drawing>.*?<\/w:drawing>/gu);
  return (n,x,y,relative,allow,locked=false)=>{
    const axis=(name,reference,value)=>'<wp:position'+name+' relativeFrom="'+reference+'"><wp:posOffset>'+
      Math.round(value*12700)+'</wp:posOffset></wp:position'+name+'>';
    const drawing=originals[n-1].replace(/<wp:positionH.*?<\/wp:positionV>/u,axis('H','page',x)+axis('V',relative,y))
      .replace(/<wp:extent[^>]*\/>/u,'<wp:extent cx="914400" cy="508000"/>')
      .replace(/allowOverlap="."/u,'allowOverlap="'+Number(allow)+'"')
      .replace(/behindDoc="."/u,'behindDoc="0"').replace(/locked="."/u,'locked="'+Number(locked)+'"')
      .replace('</wp:anchor>',(n===2?'<wp14:sizeRelH xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" relativeFrom="page"><wp14:pctWidth>20000</wp14:pctWidth></wp14:sizeRelH>':'')+'</wp:anchor>');
    return '<w:r>'+drawing+'</w:r>';
  };
}
function configurePictures(xml) {
  const figure=floatingFigure(xml);
  const text='水位标记与仪表记录'.repeat(16);
  return body(xml,p('Lead')+'<w:p><w:pPr>'+exact.replace('600','360')+'</w:pPr>'+
    figure(1,126,0,'paragraph',true)+figure(2,296,278,'page',false,true)+figure(3,296,278,'page',false)+
    figure(4,28,208,'page',true)+figure(5,28,208,'page',true)+'<w:r><w:t>'+text+'</w:t></w:r></w:p>'+p('End')+section(6480));
}
export async function checkFloatFlow(context) {
  const {evaluate,until,resize,shot,passed}=context;
  const test=probe(context,floatFixtures[0]);
  test.prepare(configurePictures);
  await test.open();
  const picture=number=>'.word-floating-layer [data-word-picture="'+number+'"]';
  const selector=number=>'document.querySelector('+JSON.stringify(picture(number))+')';
  const all=async label=>{
    const pages=await test.pages('floats-'+label);
    const objects=Object.fromEntries(pages.flatMap((page,i)=>page.metrics.objects.map(o=>[o.id,{...o,page:i+1}])));
    assert.equal(Object.keys(objects).length,5,JSON.stringify(objects));
    return objects;
  };
  const initial=await all('start');
  assert.ok(initial[1].anchorParagraph);
  assert.ok(initial[2].locked && initial[2].vertical==='page');
  assert.ok(initial[3].displacement<0 && initial[3].y+initial[3].height<=initial[2].y+.001);
  assert.equal(initial[2].width,576*.2);
  for(const width of [910,1370]){
    await resize(width,945);
    assert.deepEqual(await all('width'+width),initial);
  }
  const hit=async id=>{
    await evaluate(selector(4)+".scrollIntoView({block:'center'})");
    const target=await until(async()=>await evaluate("(()=>{const r="+selector(4)+".getBoundingClientRect();return document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)?.closest('[data-word-picture]')?.dataset.wordPicture})()")===String(id) && String(id),'layer hit '+id);
    assert.equal(target,String(id));
  };
  await hit(5);
  await test.edit({kind:'word.shiftImageLayer',drawingId:'4',direction:'forward',peerIds:['4','5']});
  await hit(4);
  await test.history('撤销');
  await hit(5);
  await test.history('重做');
  await hit(4);
  await shot('docx-k161-overlap');
  const pid=initial[1].anchorParagraph;
  const paragraph='.office-page p[data-paragraph="'+pid+'"]';
  const lines=async()=>evaluate("(()=>{const result=[];for(const p of document.querySelectorAll("+JSON.stringify(paragraph)+")){const range=document.createRange(),walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);let node;while(node=walk.nextNode()){if(!node.length)continue;range.selectNodeContents(node);for(const r of range.getClientRects())if(r.width>1)result.push([Math.round(r.x-p.getBoundingClientRect().x),Math.round(r.width),Math.round(r.top-p.getBoundingClientRect().top)])}}return result})()");
  const geometry={};
  const update=change=>test.edit({kind:'word.setImageProperties',drawingId:'1',...change});
  for(const [i,wrap] of ['tight','through','square','top-bottom','none','none'].entries()){
    const behindText=i===4;
    await update({wrap,behindText,horizontalOffset:126+i*3});
    await until(()=>evaluate(selector(1)+"?.dataset.wordWrap==="+JSON.stringify(wrap)),'apply '+wrap);
    const obj=(await all('wrap'+i))[1];
    assert.equal(obj.wrap,wrap);
    assert.equal(obj.behind,behindText);
    assert.ok(Math.abs(obj.x-(126+i*3)*4/3)<.1);
    if (behindText) {
      await evaluate(selector(1)+".scrollIntoView({block:'center'})");
      const target=await evaluate("(()=>{const r="+selector(1)+".getBoundingClientRect();return document.elementFromPoint(r.x+r.width/2,r.y+9)?.closest('p[data-paragraph]')?.dataset.paragraph})()");
      assert.equal(target,pid);
    }
    geometry[behindText?'behind':wrap]=await lines();
    test.report('wrap-lines',geometry);
  }
  assert.deepEqual(geometry.behind,geometry.none);
  assert.notDeepEqual(geometry.square,geometry.none);
  assert.notDeepEqual(geometry['top-bottom'],geometry.square);
  assert.notDeepEqual(geometry.tight,geometry.none);
  assert.notDeepEqual(geometry.through,geometry.none);
  await test.edit({kind:'word.setParagraphFormat',paragraphId:pid,paragraphFormat:{pageBreakBefore:true}});
  await until(()=>evaluate(selector(1)+".closest('.office-page')!==document.querySelector('.document-body .office-page')"),'push anchor');
  const pushed=await all('pushed');
  assert.ok(pushed[1].page>initial[1].page && pushed[1].y<initial[1].y);
  assert.equal(pushed[2].y,initial[2].y);
  await test.edit({kind:'word.setSectionLayout',sectionId:'word:section:0',pageWidth:540,pageHeight:324,orientation:'landscape'});
  await until(()=>evaluate("parseFloat("+selector(2)+".style.width)===144"),'landscape dimensions');
  const wide=await all('landscape');
  assert.ok(Math.abs(wide[2].width-144)<.1);
  assert.equal(wide[2].y,initial[2].y);
  await test.reopen();
  assert.deepEqual(await all('saved'),wide);
  const before=await lines();
  await test.edit({kind:'word.deleteDrawing',drawingId:'1'});
  await until(()=>evaluate('!'+selector(1)),'remove float');
  assert.deepEqual(await lines(),before);
  passed('DOCX-K-159','DOCX-K-160','DOCX-K-161');
}

export const noteFixtures=['docx-12-footnotes-across-pages.docx',floatFixtures[0]];
export async function checkNoteFlow(context) {
  const test=probe(context,noteFixtures[0]);
  test.prepare((xml,parts)=>{
    const donor=unzipSync(readFileSync(join(context.project,floatFixtures[0])));
    const source=strFromU8(donor[main]);
    const picture=configurePictures(source).match(/<w:drawing>.*?<\/w:drawing>/u)[0]
      .replace('relativeFrom="paragraph"><wp:posOffset>0','relativeFrom="page"><wp:posOffset>3016250')
      .replace('<w:drawing>','<w:drawing xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">');
    const id=picture.match(/r:embed="([^"]+)"/)[1];
    const rel='word/_rels/document.xml.rels';
    const link=strFromU8(donor[rel]).match(new RegExp('<Relationship Id="'+id+'"[^>]+/>'))[0];
    const path='word/'+link.match(/Target="([^"]+)"/)[1];
    parts[path]=donor[path];
    parts[rel]=strToU8(strFromU8(parts[rel]).replace('</Relationships>',link.replace(id,'rIdFloat')+'</Relationships>'));
    const types=strFromU8(parts['[Content_Types].xml']);
    if(!types.includes('Extension="png"'))parts['[Content_Types].xml']=strToU8(types.replace('</Types>','<Default Extension="png" ContentType="image/png"/></Types>'));
    const row=label=>'<w:tr><w:tc>'+p(label)+'</w:tc></w:tr>';
    const table='<w:tbl><w:tblGrid><w:gridCol w:w="6500"/></w:tblGrid>'+row('Ledger')+row('Foot of table')+'</w:tbl>';
    return body(xml,p('Lead')+p('Water level')+p('Reading')+p('Watch')+
      '<w:p><w:pPr>'+exact+'</w:pPr><w:r>'+picture.replace(id,'rIdFloat')+
      '<w:t>Reference</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'+table+p('Tail')+section(6480));
  });
  await test.open();
  const verify=async label=>{
    const pages=await test.pages('note-'+label);
    const rect=await context.evaluate("(()=>{const mark=document.querySelector('.document-body .office-page [data-word-note-ref]'),page=mark.closest('.office-page'),note=page.querySelector('.word-page-notes'),pic=page.querySelector('.word-floating-layer [data-word-picture]');return {note:note?.getBoundingClientRect().y,object:pic?.getBoundingClientRect().bottom,content:Math.max(...Array.from(page.querySelectorAll(':scope > p[data-paragraph],:scope > table td,.word-column p,.word-column td'),e=>e.getBoundingClientRect().bottom)),rows:page.querySelectorAll('tr').length}})()");
    console.log('footnote',label,rect);
    test.report('note-clearance-'+label,rect);
    assert.ok(rect.rows && Number.isFinite(rect.content) && rect.content<=rect.note+.1 && rect.object<=rect.note+.1);
    const {objects,bodyHeight,notesHeight,top,bottom}=pages[0].metrics;
    assert.ok(objects.length===1 && objects[0].displacement<0 && notesHeight>0 && bodyHeight+notesHeight<=pages[0].paper.height-top-bottom+.1);
    assert.ok(texts(pages).flat().join('').endsWith('LedgerFoot of tableTail'));
    return pages.map(p=>[p.metrics,p.items]);
  };
  const first=await verify('normal');
  await context.shot('docx-k136-notes');
  await context.resize(900,812);
  assert.deepEqual(await verify('narrow'),first);
  await context.reopenSavedOffice(noteFixtures[0],pageSelector);
  assert.deepEqual(await verify('reopen'),first);
  context.passed('DOCX-K-136');
}

export const numberFixtures=['docx-13-facing-zoom-and-labels.docx'];
export const ledgerFixtures=['docx-35-intake-operation-ledger.docx'];
export const checkLedgerNumbers=context=>checkNumbers(context,ledgerFixtures[0]);
export async function checkNumbers(context,name=numberFixtures[0]) {
  const test=probe(context,name);
  test.prepare((xml,parts)=>{
    const rel='word/_rels/document.xml.rels';
    const header='<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>';
    const field=key=>'<w:fldSimple w:instr="'+key+'"><w:r><w:t>999</w:t></w:r></w:fldSimple>';
    let refs='';
    for(const type of ['default','even']){
      const filename='header-'+type+'.xml';
      refs+='<w:headerReference w:type="'+type+'" r:id="rId'+type+'"/>';
      parts['word/'+filename]=strToU8(header+'<w:r><w:t>'+type+'</w:t></w:r>'+
        ['PAGE','SECTIONPAGES','SECTION','NUMPAGES'].map(field).join('')+'</w:p></w:hdr>');
      parts[rel]=strToU8(strFromU8(parts[rel]).replace('</Relationships>',
        '<Relationship Id="rId'+type+'" Target="'+filename+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"/></Relationships>'));
      parts['[Content_Types].xml']=strToU8(strFromU8(parts['[Content_Types].xml']).replace('</Types>',
        '<Override PartName="/word/'+filename+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'));
    }
    const settings='word/settings.xml';
    if(!strFromU8(parts[settings]).includes('<w:evenAndOddHeaders'))parts[settings]=strToU8(strFromU8(parts[settings]).replace('</w:settings>','<w:evenAndOddHeaders/></w:settings>'));
    const sec=(type,start,fmt)=>section(6400).replace('<w:sectPr>','<w:sectPr>'+refs+'<w:type w:val="'+type+'"/>')
      .replace('</w:sectPr>','<w:pgNumType w:start="'+start+'" w:fmt="'+fmt+'"/></w:sectPr>');
    const first='<w:p><w:pPr>'+sec('nextPage',19,'lowerRoman')+'</w:pPr><w:r><w:t>See </w:t></w:r>'+field('PAGEREF Later')+'</w:p>';
    const last='<w:p><w:bookmarkStart w:id="1" w:name="Later"/><w:r><w:t>Second</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
    return body(xml,first+last+p('Third',pageBreak)+sec('oddPage',31,'upperRoman'));
  });
  await test.open();
  const pages=await test.pages('numbered');
  const inspect=()=>context.evaluate("Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),p=>[p.dataset.pageLabel,p.dataset.wordStoryType,...['PAGE','SECTIONPAGES','SECTION','NUMPAGES','PAGEREF'].map(k=>p.querySelector('[data-word-page-field='+k+']')?.textContent)])");
  const visible=await inspect();
  console.log('numbered',JSON.stringify(visible));
  test.report('numbers',visible);
  assert.deepEqual(pages.map(p=>[p.label,p.sectionPage,p.sectionPages,p.blank]),
    [['xix',1,2,false],['xx',2,2,true],['XXXI',1,2,false],['XXXII',2,2,false]]);
  assert.deepEqual(visible[0],['xix','default','xix','2','1','4','XXXI']);
  assert.deepEqual(visible[2].slice(0,6),['XXXI','default','XXXI','2','2','4']);
  assert.deepEqual(visible[3].slice(0,6),['XXXII','even','XXXII','2','2','4']);
  await context.mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
  const sheets=await context.until(async()=>{
    const s=await context.evaluate("Array.from(document.querySelectorAll('.word-print-sheets .word-print-paper'),e=>[e.dataset.wordPrintPage,e.dataset.wordPrintLabel])");
    if(s.length===4)return s;
  },'four print sheets');
  test.report('print-sheets',sheets);
  assert.deepEqual(sheets.map(r=>r[1]),pages.map(p=>p.label));
  await context.evaluate("(()=>{const scope=document.querySelector('[data-word-print-scope]'),range=document.querySelector('[data-word-print-range]');scope.value='range';scope.dispatchEvent(new Event('change'));range.value='2-3';range.dispatchEvent(new Event('input'));return true})()");
  const subset=await context.until(async()=>{
    const s=await context.evaluate("Array.from(document.querySelectorAll('.word-print-sheets .word-print-paper'),e=>[e.dataset.wordPrintPage,e.dataset.wordPrintLabel])");
    if(s.length===2)return s;
  },'physical 2-3');
  assert.deepEqual(subset,sheets.slice(1,3));
  test.report('print-range',subset);
  await context.shot('docx-k132-parity');
  context.passed('DOCX-K-132');
}

export async function tablePictureOverlap(c){
  const t=probe(c,floatFixtures[0]);
  t.prepare(xml=>{
    const picture=floatingFigure(xml);
    const pair=(i,allow)=>'<w:p><w:pPr>'+(i===2?pageBreak:'')+exact+'</w:pPr>'+picture(i,126,128,'page',true)+'</w:p>'+
      '<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="2520" w:tblpY="2560"/>'+
      '<w:tblOverlap w:val="'+(allow?'overlap':'never')+'"/><w:tblW w:w="1600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
      '<w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="720" w:hRule="exact"/></w:trPr>'+
      '<w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr>'+p('Marker '+i)+'</w:tc></w:tr></w:tbl>'+p('Tail '+i);
    return body(xml,pair(1,false)+pair(2,true)+section(6480));
  });
  await t.open();
  const read=()=>c.evaluate('('+function(root){
    return Array.from(document.querySelectorAll(root),page=>{
      const shot=page.getBoundingClientRect(),scale=page.offsetWidth*.75/shot.width;
      const bounds=node=>{
        const b=node.getBoundingClientRect();
        return [b.left-shot.left,b.top-shot.top,b.width,b.height].map(v=>Math.round(v*scale*100)/100);
      };
      const table=page.querySelector('table[data-word-floating-table]'),picture=page.querySelector('[data-word-picture]');
      if(!table||!picture?.querySelector('img')?.naturalWidth)return null;
      return {id:table.dataset.wordTable,table:bounds(table),picture:bounds(picture),marker:table.textContent};
    });
  }.toString()+')('+JSON.stringify(pageSelector)+')');
  const near=(a,b)=>Math.abs(a-b)<.8;
  const inspect=async(stage,moved)=>{
    const x=moved?258:126;
    let rows;
    try{
      await c.until(async()=>{
        rows=await read();
        return rows.length===2&&rows.every(row=>row&&near(row.table[0],x));
      },stage+' two positioned table and picture pairs');
    }finally{t.report('table-picture-'+stage,rows)}
    for(const [i,row] of rows.entries()){
      const [left,top,width,height]=row.table,[a,b,w,h]=row.picture;
      assert.ok(near(a,126)&&near(b,128));
      assert.ok(near(left,x)&&near(width,80));
      assert.equal(row.marker,'Marker '+(i+1));
      const dx=Math.min(left+width,a+w)-Math.max(left,a),dy=Math.min(top+height,b+h)-Math.max(top,b);
      assert.equal(dx>.5&&dy>.5,i===1&&!moved);
      if(i===0&&!moved)assert.ok(Math.abs(top-b)>30);
      else assert.ok(near(top,128));
    }
    return rows;
  };
  const before=await inspect('initial',false);
  await c.shot('table-picture-allowed-and-separated');
  await t.edit({kind:'document.batch',commands:before.map(({id})=>({kind:'word.moveTable',tableId:id,floatingPosition:{x:258,y:128}}))});
  const after=await inspect('changed',true);
  await c.shot('table-picture-cleared');
  await t.history('撤销');assert.deepEqual(await inspect('undo',false),before);
  await t.history('重做');assert.deepEqual(await inspect('redo',true),after);
  await t.reopen();assert.deepEqual(await inspect('cold',true),after);
  await c.shot('table-picture-cold');
  c.passed('TB-09-overlap');
}
