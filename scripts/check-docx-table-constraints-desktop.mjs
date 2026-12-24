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
import { buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8,strToU8,unzipSync,zipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

const name='docx-73-south-reach-cell-border-priorities.docx';
export const constraintFiles=[name];
const sha=b=>createHash('sha256').update(b).digest('hex');
const page='.document-body .office-page[data-document-page="1"]';
const p=(text,size=22)=>'<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="'+size+'"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
const cell=(contents,properties='')=>'<w:tc><w:tcPr>'+properties+'</w:tcPr>'+contents+'</w:tc>';
const row=(contents,ex='')=>'<w:tr>'+ex+contents+'</w:tr>';
const table=(label,columns,properties,rows)=>'<w:tbl><w:tblPr>'+properties+'<w:tblCaption w:val="'+label+'"/></w:tblPr><w:tblGrid>'+
  columns.map(n=>'<w:gridCol w:w="'+n+'"/>').join('')+'</w:tblGrid>'+rows+'</w:tbl>';
const width=(name,type,n)=>'<w:'+name+' w:type="'+type+'" w:w="'+n+'"/>';
const fixed='<w:tblLayout w:type="fixed"/>';
const auto='<w:tblLayout w:type="autofit"/>';
const tableNode=(word,label)=>word.blocks.find(b=>b.type==='table'&&b.caption===label);
const expression=(fn,label)=>'('+fn+')(document.querySelector('+JSON.stringify(page+' table[aria-label="'+label+'"]')+'))';
function seed(context,key,tables,extraStyles=''){
  const file=join(context.project,name);
  const fixture=join(process.env.MOKREW_TEST1_DIR||process.env.MOKREW_TEST_FIXTURES,'__echoink_document_fixtures__','docx',name);
  assert.notEqual(file,fixture);
  const bytes=readFileSync(file),source=sha(bytes);
  assert.equal(sha(readFileSync(fixture)),source);
  const parts=unzipSync(bytes);
  const xml=strFromU8(parts['word/document.xml']).replace('<w:body>','<w:body>'+tables+p('Probe'));
  assert.ok(xml.includes(tables));
  parts['word/document.xml']=strToU8(xml);
  const styles=strFromU8(parts['word/styles.xml']).replace('</w:styles>',extraStyles+'</w:styles>');
  assert.ok(styles.includes(extraStyles));
  parts['word/styles.xml']=strToU8(styles);
  const input=zipSync(parts);
  writeFileSync(file,input);
  const keep=(stage,data)=>{
    if(context.savedChecklistSamples)writeFileSync(join(context.savedChecklistSamples,key+'-'+stage+'.docx'),data);
  };
  keep('input',input);
  const d=localDocxDriver(context);
  const report={source,fixture:name,build:buildId(),seed:sha(readFileSync(file))};
  const note=(tag,v)=>{ report[tag]=v;d.record(key,null,report) };
  const open=async()=>{
    await context.resize(1520,975);
    await d.scenario(name);
    await context.shot(key+'-before');
    return d.word();
  };
  const save=async()=>{
    const prior=await context.activeDocument();
    await context.saveDocument();
    await context.reopenSavedOffice(name,page);
    assert.notEqual(await context.activeDocument(),prior);
    const saved=readFileSync(file);
    keep('saved',saved);
    assert.equal(sha(readFileSync(fixture)),source);
    const content=unzipSync(saved);
    assert.equal(strFromU8(content['word/styles.xml']),styles);
    note('persist',{cold:true,unchangedSource:true,saved:sha(saved),styles:sha(content['word/styles.xml'])});
    await context.shot(key+'-after');
    return {word:await d.word(),xml:strFromU8(content['word/document.xml'])};
  };
  return {d,note,open,save};
}
const stroke=(edge,color,sz=8,style='single')=>'<w:'+edge+' w:val="'+style+'" w:sz="'+sz+'" w:color="'+color+'"/>';
const borders=x=>'<w:tcBorders>'+x+'</w:tcBorders>';
const field=(name,props)=>'<w:tblStylePr w:type="'+name+'"><w:tcPr>'+borders(props)+'</w:tcPr></w:tblStylePr>';
export async function checkEdgeSources(context){
  const label='Exception layers';
  const styles='<w:style w:type="table" w:styleId="LayeredGrid"><w:name w:val="Layered Grid"/>'+
    field('firstRow',stroke('bottom','208040',12))+field('band1Horz',stroke('right','804020',8))+'</w:style>';
  const tc=(text,edge='')=>cell(p(text),edge?borders(edge):'');
  const exception='<w:tblPrEx><w:tblBorders>'+stroke('left','77005D',16)+stroke('insideV','CC6600',4)+'</w:tblBorders></w:tblPrEx>';
  const grid=table(label,[2150,2150,2150],'<w:tblStyle w:val="LayeredGrid"/>'+width('tblW','dxa',6450)+
    '<w:tblBorders>'+stroke('insideH','001144',32)+stroke('insideV','441100',32)+'</w:tblBorders>'+fixed+
    '<w:tblLook w:firstRow="1" w:noHBand="0" w:noVBand="1"/>',
    row(tc('A')+tc('B')+tc('C'))+
    row(tc('D')+tc('E',stroke('right','000000',0,'nil'))+tc('F',stroke('left','3366FF',24)))+
    row(tc('G')+tc('H',stroke('right','0099CC',4))+tc('I'),exception)+
    row(tc('J')+tc('K')+tc('L'))+
    row(tc('M')+tc('N')+tc('O')));
  const {d,note,open,save}=seed(context,'table-edge-sources',grid,styles);
  const inspect=async(tag,word)=>{
    const t=tableNode(word,label);
    const css=await context.evaluate(expression(function(table){
      return Array.from(table.rows,r=>Array.from(r.cells,c=>{
        const s=getComputedStyle(c);
        return [s.borderTop,s.borderRight,s.borderBottom,s.borderLeft];
      }));
    },label));
    const out={css,table:t.borders,row:t.rows[2].rowExceptionProperties.borders,
      head:t.rows[0].cells[0].tableStyleBorders,band:t.rows[1].cells[0].tableStyleBorders,
      nil:t.rows[1].cells[1].directCellProperties.borders,direct:t.rows[2].cells[1].directCellProperties.borders};
    note(tag,out);
    assert.equal(out.row.insideVertical.color,'#CC6600');
    assert.equal(out.head.bottom.color,'#208040');
    assert.equal(out.band.right.color,'#804020');
    assert.equal(out.nil.right.style,'nil');
    assert.equal(out.direct.right.color,'#0099CC');
    const shared=(y,x,axis,value)=>{
      const a=css[y][x][axis?2:1],b=css[y+Number(axis)][x+Number(!axis)][axis?0:3];
      assert.equal(a,b,tag+' '+y+','+x);
      assert.ok(a.includes(value),tag+' '+y+','+x+': '+a+' lacks '+value);
    };
    shared(0,0,true,'rgb(32, 128, 64)');
    shared(1,0,false,'rgb(128, 64, 32)');
    shared(1,1,false,'hidden');
    shared(2,0,false,'rgb(204, 102, 0)');
    shared(2,1,false,'rgb(0, 153, 204)');
    shared(4,0,false,'rgb(68, 17, 0)');
    assert.match(css[2][0][3],/rgb\(119, 0, 93\)/);
    return out;
  };
  const before=await open();
  const baseline=await inspect('initial',before);
  const cellSelector=page+' table[aria-label="'+label+'"] tr:nth-of-type(5) td:first-child p[data-paragraph]';
  await d.clickGlyph(cellSelector,1);
  await d.typing('9');
  const has=expected=>w=>tableNode(w,label).rows[4].cells[0].blocks[0].text===expected;
  await context.until(async()=>has('M9')(await d.word()),'change last row');
  await d.roundtrip(has('M'),has('M9'));
  assert.deepEqual(await inspect('redo',await d.word()),baseline);
  const {word,xml}=await save();
  assert.ok(has('M9')(word));
  assert.ok(xml.includes(exception));
  assert.deepEqual(await inspect('reopened',word),baseline);
  note('history',{undo:'M',redo:'M9',cold:'M9'});
  context.passed('FL-28');
}

const margin=(left,right)=>'<w:tblCellMar>'+width('left','dxa',left)+width('right','dxa',right)+'</w:tblCellMar>';
const dimensions=t=>({width:t.width,layout:t.layout,grid:t.columnWidths,
  rows:t.rows.map(r=>r.cells.map(c=>({span:c.colSpan??1,margin:c.margins,preferred:c.width})))});
export async function checkNestedWidths(context){
  const label='Constraint host',serial='REFERENCE'+('MW'.repeat(19))+'CODE';
  const nested=table('Bounded grid',[2600,4000,3200],width('tblW','pct',5000)+auto+margin(60,60),
    row(cell(p('Fixed'),width('tcW','dxa',1200))+cell(p('30%'),width('tcW','pct',1500))+cell(p(serial),width('tcW','auto',0)))+
    row(cell(p('Joined columns'),width('tcW','dxa',2640)+'<w:gridSpan w:val="2"/>')+cell(p('End'))));
  const probe=(name,font,pad,span)=>table(name,[240,240],width('tblW','auto',0)+auto+margin(pad,pad),
    row(cell(p('MWMW',font))+cell(p('a',font)))+row(cell(p(span,font),'<w:gridSpan w:val="2"/>')));
  const grid=table(label,[5280,2000],width('tblW','dxa',7280)+fixed+margin(320,160),
    row(cell(nested+'<w:p/>')+cell(p('Note')))+
    row(cell(probe('Short',18,30,'T')+'<w:p/>')+cell(p('Short')))+
    row(cell(probe('Large',30,30,'T')+'<w:p/>')+cell(p('Large')))+
    row(cell(probe('Padded',18,200,'T')+'<w:p/>')+cell(p('Padded')))+
    row(cell(probe('Spanning',18,30,'LongTogether')+'<w:p/>')+cell(p('Spanning'))));
  const {d,note,open,save}=seed(context,'table-nested-widths',grid);
  const inspect=async(tag,w)=>{
    const outer=tableNode(w,label),inner=outer.rows[0].cells[0].blocks.find(b=>b.type==='table');
    const style={outer:dimensions(outer),inner:dimensions(inner)};
    const paint=await context.evaluate(expression(function(t){
      const page=t.closest('.office-page'),pt=.75*page.offsetWidth/page.getBoundingClientRect().width;
      const points=value=>Math.round(value*pt*10)/10;
      const measure=node=>points(node.getBoundingClientRect().width);
      const host=t.rows[0].cells[0],grid=host.querySelector('table');
      const row=grid.rows[0],last=row.cells[2],range=document.createRange();
      range.selectNodeContents(last.querySelector('p'));
      const rect=last.getBoundingClientRect(),content=Array.from(range.getClientRects());
      return {outer:measure(t),host:measure(host),inner:measure(grid),
        left:points(grid.getBoundingClientRect().left-host.getBoundingClientRect().left),
        right:points(host.getBoundingClientRect().right-grid.getBoundingClientRect().right),
        tracks:Array.from(grid.querySelectorAll(':scope > colgroup > col'),measure),
        actual:Array.from(row.cells,measure),joined:measure(grid.rows[1].cells[0]),
        lines:content.length,contained:content.every(r=>r.left>=rect.left-.25 && r.right<=rect.right+.25),text:last.textContent,
        probes:['Short','Large','Padded','Spanning'].map(id=>{
          const inner=document.querySelector('.document-body .office-page table[aria-label="'+id+'"]');
          if(!inner)return {width:0};
          const cell=inner.rows[0].cells[0];
          const font=getComputedStyle(cell.querySelector('p span')??cell.querySelector('p')).fontSize;
          return {width:measure(inner),font,padding:getComputedStyle(cell).paddingLeft};
        })};
    },label));
    note(tag,{style,paint});
    assert.deepEqual(inner.columnWidths,[130,200,160]);
    assert.deepEqual(inner.rows[0].cells[0].width,{type:'points',value:60});
    assert.deepEqual(inner.rows[0].cells[1].width,{type:'percent',value:30});
    assert.equal(inner.rows[1].cells[0].colSpan,2);
    const near=(v,n)=>assert.ok(Math.abs(v-n)<1,tag+' expected '+n+'pt, got '+v);
    near(paint.host,264);near(paint.left,16);near(paint.right,8);near(paint.inner,240);
    near(paint.actual[0],60);near(paint.actual[1],72);near(paint.joined,132);
    paint.tracks.forEach((v,i)=>near(v,paint.actual[i]));
    assert.ok(paint.contained&&paint.lines>1);
    assert.equal(paint.text,serial);
    const [short,large,padded,spanning]=paint.probes;
    assert.ok(large.width>short.width+10&&parseFloat(large.font)>parseFloat(short.font));
    assert.ok(padded.width>short.width+20&&parseFloat(padded.padding)>parseFloat(short.padding));
    assert.ok(spanning.width>short.width+7);
    return {style,paint};
  };
  const initial=await inspect('initial',await open());
  await d.clickGlyph(page+' table[aria-label="'+label+'"] > tr:first-of-type > td:last-child > p[data-paragraph]',1);
  await d.typing('9');
  const has=expected=>w=>tableNode(w,label).rows[0].cells[1].blocks[0].text===expected;
  await context.until(async()=>has('N9ote')(await d.word()),'edit adjacent host cell');
  await d.roundtrip(has('Note'),has('N9ote'));
  assert.deepEqual(await inspect('redo',await d.word()),initial);
  const {word,xml}=await save();
  assert.ok(has('N9ote')(word));assert.ok(xml.includes(serial));
  assert.deepEqual(await inspect('reopened',word),initial);
  note('history',{undo:'Note',redo:'N9ote',cold:'N9ote'});
  context.passed('FL-27');
}
