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
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const hash = data => createHash('sha256').update(data).digest('hex');
const first = session => session.ast().word.blocks.find(b=>b.type==='table');
const element = (key,xml='') => '<w:'+key+'>'+xml+'</w:'+key+'>';
const tag = (key,attrs='') => '<w:'+key+(attrs?' '+attrs:'')+'/>';
const attribute = (name,value) => 'w:'+name+'="'+value+'"';
const attrString = values => Object.entries(values).map(([name,value])=>attribute(name,value)).join(' ');

// Check each declaration under the real parent in a fresh T or S table.
// No malformed case is opened through a file owned by the user.
export function tableDeclarationProbe(output,family) {
  const source=readFileSync(join(output,'table-'+family+'.docx'));
  const strict=family==='strict', main=strict?'brief.xml':'word/document.xml';
  const stylePart=strict?'styles.xml':'word/styles.xml';
  const parts=unzipSync(source);
  if(strict){
    const extend=(path,end,entry)=>parts[path]=strToU8(strFromU8(parts[path]).replace(end,entry+end));
    extend('[Content_Types].xml','</Types>','<Override PartName="/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>');
    extend('_rels/brief.xml.rels','</Relationships>','<Relationship Id="rStyles" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/styles" Target="styles.xml"/>');
    parts[stylePart]=strToU8('<w:styles xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"></w:styles>');
  }
  const doc=strFromU8(parts[main]), styles=strFromU8(parts[stylePart]);
  const report={family,input:hash(source),cases:[],edits:[]};
  const payload=({pr,row,grid,condition,cell,cellBody,cellId,transform}={})=>{
    let xml=doc;
    if(pr!==undefined) xml=xml.replace(/<w:tblPr>.*?<\/w:tblPr>/su,element('tblPr',pr));
    if(row!==undefined) xml=xml.replace(/<w:tr\b[^>]*>/u,head=>head+'\n<!--row-->\n'+row);
    if(cellBody!==undefined) xml=xml.replace(/(<w:tc\b[^>]*>).*?<\/w:tc>/su,(_match,tc)=>tc+cellBody+'</w:tc>');
    if(cellId!==undefined) xml=xml.replace(/<w:tc\b/u,'<w:tc w:id="'+cellId+'"');
    if(cell!==undefined) xml=xml.replace(/<w:tcPr>.*?<\/w:tcPr>/su,element('tcPr',cell));
    if(grid!==undefined) xml=xml.replace(/<w:tblGrid>.*?<\/w:tblGrid>/su,element('tblGrid',grid));
    if(condition!==undefined) xml=xml.replace('<w:tblPr>','<w:tblPr><w:tblStyle w:val="Scope"/>');
    if(transform) xml=transform(xml);
    const declaration='<w:style w:type="table" w:styleId="Scope"><w:name w:val="Scope"/>'+(condition??'')+'</w:style>';
    const sheet=condition===undefined?styles:styles.replace('</w:styles>',declaration+'</w:styles>');
    return {...parts,[main]:strToU8(xml),[stylePart]:strToU8(sheet)};
  };
  const name='table-'+family+'.docx';
  async function check(id,label,params,valid=true) {
    const data=payload(params), part=params.condition===undefined?main:stylePart;
    const s=open(name,zipSync(data,{level:0}));
    const result=await s.validateSchema(undefined,part);
    const info=id+' '+family+' '+label;
    assert.equal(result.checkedParts,1,info);
    assert.equal(result.family,family,info);
    assert.equal(result.issueCount===0,valid,info+' '+JSON.stringify(result.issues.slice(0,2)));
    const saved=unzipSync(s.save());
    assert.equal(hash(saved[part]),hash(data[part]),info+' unchanged-save');
    report.cases.push({id,label,valid,unchanged:true,issues:result.issues.map(i=>[i.xpath,i.detail])});
    s.close();
  }
  const value=(key,v)=>tag(key,attribute('val',v));
  const lengths= strict?'6pt':'120';
  const measure=key=>tag(key,'w:type="dxa" '+attribute('w',lengths));
  const look={firstRow:1,lastRow:0,firstColumn:1,lastColumn:0,noHBand:0,noVBand:1};
  const floating={leftFromText:lengths,rightFromText:lengths,topFromText:lengths,bottomFromText:lengths,
    vertAnchor:'page',horzAnchor:'margin',tblpXSpec:'center',tblpX:lengths,tblpYSpec:'top',tblpY:lengths};
  const block=[value('tblStyle','TableGrid'),tag('tblpPr',attrString(floating)),value('tblOverlap','never'),
    tag('bidiVisual'),value('tblStyleRowBandSize',2),value('tblStyleColBandSize',2)];
  const shared=[measure('tblW'),value('jc','center'),measure('tblCellSpacing'),measure('tblInd'),tag('tblBorders'),
    value('shd','clear'),tag('tblLayout','w:type="fixed"'),tag('tblCellMar'),tag('tblLook',attrString(look))];
  const properties=[...block,...shared,value('tblCaption','Current'),value('tblDescription','Shift')];
  const table=items=>({pr:items.join('')});
  const row=items=>({row:element('tblPrEx',items.join(''))});
  const grid=items=>({grid:items.join('')});
  const style=items=>({condition:'<w:tblStylePr w:type="firstRow">'+items.join('')+'</w:tblStylePr>'});
  const gridCol=tag('gridCol',attribute('w',lengths));
  const change=(key,content,attrs)=>'<w:'+key+'Change '+attrs+'>'+content+'</w:'+key+'Change>';
  const rev='w:id="813" w:author="Review"';
  async function sequence(id,host,items) {
    await check(id,'empty',host([]));
    await check(id,'ordered',host(items));
    await check(id,'unexpected',host([tag('unexpected')]),false);
    for (const [i,entry] of items.entries()) {
      const key=entry.match(/^<w:(\w+)/u)[1];
      await check(id,'duplicate '+key,host([...items.slice(0,i),entry,...items.slice(i)]),false);
    }
    await check(id,'reverse',host([...items].reverse()),false);
  }
  const sides=strict?['top','start','bottom','end']:['top','start','left','bottom','end','right'];
  const edit=async(label,ids,params,run,verify)=>{
    const data=payload(params), s=open(name,zipSync(data));
    const unchecked=unzipSync(s.save());
    for(const part of [main,stylePart]) assert.equal(hash(unchecked[part]),hash(data[part]));
    await run(s,first(s));
    const snapshot=JSON.stringify(first(s));
    s.undo();
    assert.notEqual(hash(JSON.stringify(first(s))),hash(snapshot),label);
    s.redo();
    assert.equal(hash(JSON.stringify(first(s))),hash(snapshot),label);
    const outputName=label+'-'+family+'.docx';
    const bytes=s.save();
    writeFileSync(join(output,outputName),bytes);
    const reopened=open(name,readFileSync(join(output,outputName)));
    for(const part of [main,stylePart]){
      const result=await reopened.validateSchema(undefined,part);
      assert.equal(result.checkedParts,1);
      assert.deepEqual(result.issues,[],label+' '+JSON.stringify(result.issues.slice(0,2)));
    }
    const xml=strFromU8(unzipSync(bytes)[main]);
    const evidence=verify(first(reopened),xml,reopened);
    s.close();
    reopened.close();
    report.edits.push({ids,label,outputName,hash:hash(bytes),undo:true,redo:true,reopen:true,evidence});
  };
  return {strict,report,check,edit,sequence,value,lengths,measure,look,floating,block,shared,properties,table,row,grid,style,gridCol,change,rev,sides,element,tag,attribute,attrString,
    session:params=>open(name,zipSync(payload(params)))};
}

export async function verifyTableDeclarations(output,family) {
  const {strict,report,check,edit,sequence,value,lengths,measure,look,floating,block,shared,properties,table,row,grid,style,gridCol,change,rev,sides}=tableDeclarationProbe(output,family);
  await sequence('X-249',items=>table([element('tblBorders',items.join(''))]),
    [...sides,'insideH','insideV'].map(side=>value(side,'single')));
  await sequence('X-250',items=>table([element('tblCellMar',items.join(''))]),sides.map(measure));
  if(strict) {
    await check('X-249','physical left',table([element('tblBorders',value('left','single'))]),false);
    await check('X-250','physical right',table([element('tblCellMar',measure('right'))]),false);
  }
  await check('X-252','empty',grid([]));
  await check('X-252','one',grid([gridCol]));
  await check('X-252','multiple',grid(Array(4).fill(gridCol)));
  await check('X-252','unexpected',grid([tag('unexpected')]),false);
  for (const [id,key,host,attrs] of [
    ['X-254','gridCol',grid,{w:lengths}],['X-255','tblLayout',table,{type:'fixed'}],
    ['X-256','tblLook',table,strict?look:{...look,val:'04A0'}],['X-258','tblpPr',table,floating],
  ]) {
    const placed=a=>host([tag(key,attrString(a))]);
    await check(id,'omitted',placed({}));
    await check(id,'all',placed(attrs));
    await check(id,'unexpected attribute',placed({unexpected:'x'}),false);
    await check(id,'unexpected content',host([element(key,tag('unexpected'))]),false);
    for(const k of Object.keys(attrs)) await check(id,'invalid '+k,placed({...attrs,[k]:'INVALID'}),false);
  }
  await check('X-255','autofit',table([tag('tblLayout','w:type="autofit"')]));
  await check('X-256','missing element',table([]));
  await check('X-256','legacy on/off',table([tag('tblLook','w:firstRow="on" w:lastRow="off"')]),!strict);
  if(strict) await check('X-256','no mask',table([value('tblLook','04A0')]),false);
  else await check('X-256','zero mask',table([value('tblLook','0000')]));
  for(const option of ['never','overlap']) await check('X-257',option,table([value('tblOverlap',option)]));
  await check('X-257','missing val',table([tag('tblOverlap')]),false);
  await check('X-257','invalid val',table([value('tblOverlap','invalid')]),false);
  await sequence('X-260',table,properties);
  await sequence('X-263',row,shared);
  for (const [extension,changeId,key,host,base,attrs] of [
    ['X-251','X-253','tblGrid',grid,[gridCol],'w:id="812"'],
    ['X-259','X-261','tblPr',table,properties,rev],
    ['X-262','X-264','tblPrEx',row,shared,rev],
  ]) {
    const snapshot=element(key,base.join('')), entry=change(key,snapshot,attrs);
    await check(extension,'empty',host([]));
    await check(extension,'ordered with change',host([...base,entry]));
    await check(extension,'misplaced change',host([entry,...base]),false);
    await check(extension,'duplicate change',host([entry,entry]),false);
    await check(extension,'unexpected',host([tag('unexpected')]),false);
    await check(changeId,'one snapshot',host([entry]));
    await check(changeId,'no snapshot',host([change(key,'',attrs)]),false);
    await check(changeId,'duplicate snapshot',host([change(key,snapshot+snapshot,attrs)]),false);
    await check(changeId,'nested change',host([change(key,element(key,entry),attrs)]),false);
    for(const token of attrs.split(' ')) await check(changeId,'missing '+token.split('=')[0],
      host([change(key,snapshot,attrs.replace(token,''))]),false);
  }
  const children=['pPr','rPr','tblPr','trPr','tcPr'].map(key=>tag(key));
  await sequence('X-265',style,children);
  await check('X-265','missing type',{condition:element('tblStylePr',children.join(''))},false);
  await check('X-265','invalid type',{condition:tag('tblStylePr','w:type="invalid"')},false);
  await edit('transpose',['X-256'],{},(s,t)=>s.apply({kind:'word.reshapeTable',action:'transpose',tableId:t.id,cellId:t.rows[0].cells[0].id}),
    (t,xml)=>{
      assert.equal(t.look.horizontalBanding,false);
      assert.equal(t.look.verticalBanding,true);
      assert.ok(t.rows.every(row=>row.cells.every(cell=>cell.width.value===62)));
      const declaration=xml.match(/<w:tblLook[^>]*\/>/u)[0];
      assert.equal(declaration.includes('w:val="02A0"'),!strict);
      return declaration;
    });
  await edit('properties',['X-249','X-250','X-255','X-259','X-260','X-261'],{},
    (s,t)=>{
      s.apply({kind:'word.setTrackChanges',enabled:true});
      s.apply({kind:'word.setTableProperties',tableId:t.id,properties:{layout:'autofit',cellMargins:{top:6,bottom:4},
        borders:{top:{style:'single',size:2,color:'#277555'}}},revisionAuthor:'Test',revisionDate:'2026-12-16T01:00:00Z'});
    },(t,xml)=>{
      assert.equal(t.layout,'autofit');
      assert.equal(t.cellMargins.top,6);
      assert.equal(t.cellMargins.bottom,4);
      assert.equal(t.borders.top.color,'#277555');
      assert.deepEqual([t.caption,t.description,t.look.horizontalBanding],['Inspection','Shift log',true]);
      assert.match(xml,/<w:tblPrChange\b.*?<w:tblPr>.*?<w:tblLayout w:type="fixed"/su);
      return {layout:t.layout,margins:t.cellMargins,border:t.borders.top};
    });
  await edit('resize',['X-251','X-252','X-253','X-254'],
    grid([...Array(4).fill(gridCol),change('tblGrid',element('tblGrid',gridCol),'w:id="812"')]),
    (s,t)=>s.apply({kind:'word.resizeTableColumn',tableId:t.id,column:0,delta:3,measuredColumns:[62,62,62,62]}),
    (t,xml)=>{
      assert.equal(t.columnWidths[0],65);
      assert.match(xml,/<w:tblGridChange\b[^>]*><w:tblGrid><w:gridCol\b/u);
      return t.columnWidths;
    });
  await edit('copy-column',['X-251','X-252','X-254'],{},
    (s,t)=>s.apply({kind:'word.reorderTableBand',tableId:t.id,axis:'column',copy:true,
      fromId:t.rows[0].cells[1].id,toId:t.rows[0].cells[2].id,position:'after'}),
    t=>{
      assert.deepEqual(t.columnWidths,[62,62,62,62,62]);
      assert.equal(t.width.value,310);
      return {width:t.width,columns:t.columnWidths};
    });
  await edit('position',['X-257','X-258'],table([block[1],block[2]]),
    (s,t)=>s.apply({kind:'word.positionTable',tableId:t.id,position:{horizontal:'page',vertical:'page',x:75,y:90,left:4,right:7,top:3,bottom:5}}),
    (t,xml)=>{
      assert.equal(t.floatingPosition.horizontal.offset,75);
      assert.equal(t.floatingPosition.allowOverlap,false);
      assert.match(xml,/<w:tblOverlap w:val="never"/u);
      return t.floatingPosition;
    });
  await edit('inline',['X-257','X-258'],table([block[1],block[2]]),
    (s,t)=>s.apply({kind:'word.positionTable',tableId:t.id,position:null}),
    (t,xml)=>{
      assert.equal(t.floatingPosition,undefined);
      assert.doesNotMatch(xml,/<w:tblOverlap\b/u);
      return {inline:true};
    });
  await edit('style',['X-265'],{condition:'<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="1177AA"/></w:tcPr></w:tblStylePr>'},
    (s,t)=>{
      assert.equal(t.rows[0].cells[0].shading?.fill,'#1177AA');
      s.apply({kind:'word.setTableProperties',tableId:t.id,properties:{styleId:null}});
    },(t,xml)=>{
      assert.equal(t.styleId,undefined);
      assert.equal(t.rows[0].cells[0].shading?.fill,undefined);
      return {removed:'Scope'};
    });
  for(const tracked of [false,true]) await edit('row-'+(tracked?'tracked':'plain'),['X-262','X-263','X-264'],
    row([...shared,change('tblPrEx',tag('tblPrEx'),rev)]),
    (s,t)=>{
      if(tracked) s.apply({kind:'word.setTrackChanges',enabled:true});
      s.apply({kind:'word.setTableRowProperties',tableId:t.id,rowId:t.rows[0].id,properties:{repeatHeader:true},
        revisionAuthor:'Test',revisionDate:'2026-12-16T01:00:00Z'});
    },(t,xml)=>{
      assert.equal(t.rows[0].repeatHeader,true);
      assert.equal(t.rows[0].rowExceptionProperties.look.firstColumn,true);
      assert.match(xml,/<w:tblPrExChange\b.*?<\/w:tblPrEx>\s*<w:trPr>/su);
      return t.rows[0].rowExceptionProperties.look;
    });
  writeFileSync(join(output,'declarations-'+family+'.json'),JSON.stringify(report,null,2)+'\n');
  return report;
}
