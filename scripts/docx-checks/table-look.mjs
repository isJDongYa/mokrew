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
import { verifyTableSelectors } from '../docx-table-selectors.mjs';
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'table-look');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import { verifyTableDeclarations } from '../docx-table-declarations.mjs';

const root = checkFiles.root;
const folder = join(root, '__echoink_document_fixtures__', 'docx');
const output = checkFiles.output;
mkdirSync(output, {recursive:true});
const handbook = 'docx-01-operations-handbook.docx';
const strict = 'docx-37-canal-service-notice-strict.docx';
const document = 'word/document.xml';
const file = name => readFileSync(join(folder,name));
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const tables = s => s.ast().word.blocks.filter(b=>b.type==='table');
const first = s => tables(s)[0];
const fills = t => t.rows.map(r=>r.cells.map(c=>c.shading?.fill ?? ''));
const standard = { firstRow:true, lastRow:false, firstColumn:true, lastColumn:false, horizontalBanding:true, verticalBanding:false };
const inactive = Object.fromEntries(Object.keys(standard).map(key=>[key,false]));
const report = { malformed:[], inserted:[], conditional:[], handover:[] };

// Slots at a boundary have only one neighbour. Inside a shared content
// control the new member belongs to that control. Outside, it is a sibling.
{
  const {insertWordTableMember:insert}=await installed('growth.document.docx/dist/engine/docxRuntime/editor/native/wordDocumentEditor.part07.js');
  const {parseOoxmlXml,firstOoxmlElement:child,childOoxmlElements:children}=await installed('document/dist/opc/ooxml/xmlAst.js');
  const namespace='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const element=tag=>child(parseOoxmlXml('<'+tag+' xmlns="'+namespace+'"/>'),namespace,tag);
  const table=element('tbl'), wrapper=element('sdt'), content=element('sdtContent');
  const left=element('tr'),right=element('tr'),between=element('tr'),first=element('tr'),last=element('tr');
  const header=element('tblPr'),tail=element('bookmarkEnd');
  wrapper.children.push(content);
  table.children.push(header,wrapper,tail);
  insert(content,[],0,left);
  insert(content,[left],1,right);
  insert(table,[left,right],1,between);
  assert.deepEqual(children(content),[left,between,right]);
  assert.equal(content.children[1],between);
  insert(table,[left,between,right],0,first);
  insert(table,[first,left,between,right],4,last);
  assert.deepEqual(children(table),[header,first,wrapper,last,tail]);
  assert.equal(table.children[1],first);
  assert.equal(table.children[3],last);
  const members=[first,left,between,right,last];
  const original=structuredClone(table);
  for(const slot of [-1,members.length+1,1.5]) {
    assert.throws(()=>insert(table,members,slot,element('tr')),RangeError);
    assert.deepEqual(table,original);
  }
}

// WM-08. Diagnose the original invalid tblCaption → tblLook order while
// preserving the supported properties and direct overrides in its AST.
for (const [id,name] of [
  ['D067','docx-43-east-canal-shift-register.docx'],
  ['D068','docx-44-gate-station-change-register.docx'],
  ['D086','docx-54-inspection-register.docx'],
  ['D095','docx-61-annotated-share.docx'],
  ['D099','docx-63-rivergate-print-dispatch.docx'],
]) {
  const bytes=file(name), session=open(name,bytes), table=first(session);
  const {issues}=await session.validateSchema(undefined,document);
  assert.ok(issues.some(issue=>issue.xpath?.endsWith('/w:tblPr/w:tblLook')),id);
  assert.deepEqual(table.look,{...standard, firstColumn:false, lastRow:true});
  assert.equal(table.rowBandSize,2);
  const colors=fills(table);
  assert.deepEqual(colors.map(row=>row[1]),['#D8E5EA','#F0F5F6','#F0F5F6','#F5F0E6','#E2EEE4']);
  assert.equal(colors[0][0],id==='D067'?'#D8E5EA':'#C2E1DA');
  assert.equal(table.rows[0].cells[0].blocks[0].runs[0].bold,true);
  assert.equal(table.rows.at(-1).cells[0].blocks[0].runs[0].italic,true);
  assert.deepEqual(file(name),bytes);
  report.malformed.push({id,name,input:digest(bytes),issues,colors});
}

// X-256. Use the actual AST writer, adding the caption only after insertion.
// Validate the main part via the same Strict / Transitional XSD as a user file.
for (const [name,part,family] of [[handbook,document,'transitional'],[strict,'brief.xml','strict']]) {
  const bytes=file(name), s=open(name,bytes);
  const count=tables(s).length, paragraph=s.ast().word.blocks.find(b=>b.type==='paragraph');
  s.apply({kind:'word.insertTable',afterParagraphId:paragraph.id,rows:4,columns:4,tableSizing:'fixed',columnWidth:62});
  assert.equal(tables(s).length,count+1);
  s.undo();
  assert.equal(tables(s).length,count);
  s.redo();
  assert.deepEqual(first(s).look,standard);
  s.apply({kind:'word.setTableProperties',tableId:first(s).id,properties:{caption:'Inspection',description:'Shift log'}});
  assert.equal(first(s).caption,'Inspection');
  s.undo();
  assert.equal(first(s).caption,undefined);
  s.redo();
  const saved=s.save(), target=join(output,'table-'+family+'.docx');
  writeFileSync(target,saved);
  const reopened=open(name,readFileSync(target)), t=first(reopened);
  assert.equal(t.caption,'Inspection');
  assert.equal(t.description,'Shift log');
  assert.deepEqual(t.look,standard);
  const check=await reopened.validateSchema(undefined,part);
  assert.equal(check.family,family);
  assert.equal(check.checkedParts,1);
  assert.deepEqual(check.issues,[]);
  const parts=unzipSync(saved), xml=strFromU8(parts[part]);
  const pr=xml.match(/<w:tblPr>.*?<\/w:tblPr>/su)[0];
  assert.match(pr,/<w:tblLayout\b.*<w:tblLook\b.*<w:tblCaption\b.*<w:tblDescription\b/su);
  const look=pr.match(/<w:tblLook[^>]*\/>/u)[0];
  assert.equal(look.includes('w:val='),family==='transitional');
  const bad=family==='strict'?'<w:tblLook w:val="04A0"/>':'<w:tblLook w:val="04AX" w:firstRow="INVALID"/>';
  parts[part]=strToU8(xml.replace(look,bad));
  const invalid=open(name,zipSync(parts));
  assert.deepEqual(first(invalid).look,inactive);
  const {issues}=await invalid.validateSchema(undefined,part);
  assert.ok(issues.some(issue=>issue.xpath?.includes('/w:tblLook')));
  report.inserted.push({name,part,input:digest(bytes),saved:digest(saved),pr,check,invalid:issues});
  assert.deepEqual(file(name),bytes);
}

// In-memory derivatives isolate the independently switchable regions. Each
// color identifies the rule which won, including both types of banding.
const slots=['wholeTable','band1Horz','band2Horz','band1Vert','band2Vert','firstCol','lastCol',
  'firstRow','lastRow','nwCell','neCell','swCell','seCell'];
const colors=slots.map((_,i)=>'12'+String(i).padStart(4,'0'));
const conditions=slots.map((type,i)=>'<w:tblStylePr w:type="'+type+'"><w:tcPr><w:shd w:val="clear" w:fill="'+colors[i]+'"/></w:tcPr></w:tblStylePr>').join('');
const parts=unzipSync(readFileSync(join(output,'table-transitional.docx')));
const original=strFromU8(parts[document]), styles=strFromU8(parts['word/styles.xml']);
async function variant({label,look='',inherited='',exception='',expected,flags}) {
  const base='<w:style w:type="table" w:styleId="Base"><w:name w:val="Base"/><w:tblPr>'+inherited+'</w:tblPr>'+conditions+'</w:style>';
  const derived='<w:style w:type="table" w:styleId="Derived"><w:name w:val="Derived"/><w:basedOn w:val="Base"/></w:style>';
  parts['word/styles.xml']=strToU8(styles.replace('</w:styles>',base+derived+'</w:styles>'));
  let xml=original.replace('<w:tblPr>','<w:tblPr><w:tblStyle w:val="Derived"/>').replace(/<w:tblLook[^>]*\/>/u,look);
  if (exception) xml=xml.replace(/<w:tr\b[^>]*>/u,tag=>tag+'<w:tblPrEx>'+exception+'</w:tblPrEx>');
  parts[document]=strToU8(xml);
  const s=open(handbook,zipSync(parts)), t=first(s);
  const matrix=fills(t).map(row=>row.map(hex=>colors.indexOf(hex.slice(1))));
  assert.deepEqual(matrix,expected,label);
  if (flags) assert.deepEqual(t.look,flags,label);
  for(const part of [document,'word/styles.xml']) {
    const {issues}=await s.validateSchema(undefined,part);
    assert.deepEqual(issues,[],label+' '+JSON.stringify(issues.slice(0,2)));
  }
  report.conditional.push({label,look,inherited,exception,flags:t.look,matrix});
}
const all='<w:tblLook w:val="01E0"/>';
const full=[[9,7,7,10],[5,3,4,6],[5,3,4,6],[11,8,8,12]];
const blank=Array.from({length:4},()=>[0,0,0,0]);
await variant({label:'omitted',flags:inactive,expected:blank});
await variant({label:'inherited',inherited:all,expected:full});
await variant({label:'zero mask',look:'<w:tblLook w:val="0000"/>',flags:{...inactive,horizontalBanding:true,verticalBanding:true},
  expected:blank.map(()=>[3,4,3,4])});
await variant({label:'row exception',look:all,exception:'<w:tblLook w:noHBand="1" w:noVBand="1"/>',
  expected:[blank[0],...full.slice(1)]});
await variant({label:'named overrides mask',inherited:all,look:'<w:tblLook w:val="01E0" w:firstColumn="0" w:lastColumn="false" w:noVBand="1"/>',
  expected:[7,1,2,8].map(i=>Array(4).fill(i))});
await variant({label:'explicit disabled',inherited:all,look:'<w:tblLook w:val="0600"/>',flags:inactive,expected:blank});

// A missing stripe period is not interpreted uniformly on a handoff.
// Explicitly applying the style must not change unrelated definitions.
for (const [label,properties,expected] of [
  ['rows',standard,['Row']],
  ['columns',{...inactive,verticalBanding:true},['Col']],
  ['both',{...standard,verticalBanding:true},['Row','Col']],
  ['off',inactive,[]], ['declared',standard,[]], ['zero',standard,[]],
  ['inherited',standard,[]], ['shared',standard,[]], ['unused',standard,[]],
]) {
  const size=n=>'<w:tblPr><w:tblStyleRowBandSize w:val="'+n+'"/></w:tblPr>';
  const base='<w:style w:type="table" w:styleId="RootGrid"><w:name w:val="RootGrid"/>'+
    (label==='inherited'?size(3):'')+(label==='unused'?'':conditions)+'</w:style>';
  const stylesForTable=styles.replace('</w:styles>',base+'<w:style w:type="table" w:styleId="LocalGrid">'+
    '<w:name w:val="LocalGrid"/><w:basedOn w:val="RootGrid"/>'+
    (label==='declared'?size(2):label==='zero'?size(0):'')+'</w:style></w:styles>');
  let xml=original.replace('<w:tblPr>','<w:tblPr><w:tblStyle w:val="LocalGrid"/>').replace(/<w:tblLook[^>]*\/>/u,'');
  if(label==='shared'){
    let i=0;
    xml=xml.replace(/<w:tblPr>[\s\S]*?<\/w:tblPr>/gu,pr=>++i===2?
      pr.replace(/<w:tblStyle [^>]*\/>/u,'').replace('<w:tblPr>','<w:tblPr><w:tblStyle w:val="LocalGrid"/>'):pr);
    assert.ok(i>=2);
  }
  const defs='word/styles.xml';
  const input=zipSync({...parts,[defs]:strToU8(stylesForTable),[document]:strToU8(xml)});
  const session=open(handbook,input);
  const tableId=first(session).id;
  if(label==='shared')assert.equal(tables(session)[1].styleId,'LocalGrid');
  session.apply({kind:'word.setTableProperties',tableId,properties:{styleId:'LocalGrid',look:properties}});
  const painted=fills(first(session));
  session.undo();
  assert.equal(first(session).lookSource,'absent');
  session.redo();
  const bytes=session.save(), saved=unzipSync(bytes);
  const reopened=open(handbook,bytes);
  assert.deepEqual(fills(first(reopened)),painted,label);
  assert.deepEqual(first(reopened).look,properties,label);
  const after=strFromU8(saved[defs]);
  const local=after.slice(after.indexOf('w:styleId="LocalGrid"')).split('</w:style>')[0];
  if(!expected.length)assert.equal(after,stylesForTable,label);
  else {
    assert.deepEqual([...local.matchAll(/<w:tblStyle(Row|Col)BandSize w:val="1"\s*\/>/gu)].map(m=>m[1]),expected,label);
    const {issues}=await reopened.validateSchema(undefined,defs);
    assert.deepEqual(issues,[],label);
  }
  assert.doesNotMatch(strFromU8(saved[document]),/<w:tblStyle(?:Row|Col)BandSize\b/u);
  (report.bandPeriod??=[]).push({label,expected,sha256:digest(bytes)});
  session.close();reopened.close();
}

report.selectors=await verifyTableSelectors({open,output,file,handbook,standard,conditions,digest});

if (process.env.MOKREW_DOCX_TABLE_HANDOVER) {
  for (const stage of ['S0','S1','S2','S3']) {
    const path=join(process.env.MOKREW_DOCX_TABLE_HANDOVER,stage+'.docx');
    const bytes=readFileSync(path), t=first(open(handbook,bytes));
    assert.equal(t.rows.length,9);
    assert.deepEqual(t.look,stage==='S0'?standard:inactive);
    assert.equal(fills(t).flat().filter(Boolean).length,stage==='S0'?16:0);
    report.handover.push({stage,input:digest(bytes),flags:t.look,colors:fills(t)});
  }
}
writeFileSync(join(output,'report.json'),JSON.stringify({...report,slots},null,2)+'\n');
console.log('WM-08 passed',Object.fromEntries(Object.entries(report).map(([key,items])=>[key,items.length])));
for (const family of ['strict','transitional']) {
  const {cases,edits}=await verifyTableDeclarations(output,family);
  console.log('X-249 through X-265',family,cases.length,'schema cases,',edits.length,'edits passed');
}
