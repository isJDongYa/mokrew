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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'style-origins');
// Test the public edit/read paths against the inherited properties from a real DOCX.
import {after,before,test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import { join } from 'node:path';
import {unzipSync,zipSync} from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const fixtures=checkFiles.fixtures;
const docs={D029:'docx-18-named-style-inheritance.docx',D028:'docx-17-paragraph-surfaces-and-tabs.docx',D067:'docx-43-east-canal-shift-register.docx'};
const main='word/document.xml',numbering='word/numbering.xml',styles=['word/styles.xml','word/stylesWithEffects.xml'];
const raw=bytes=>Buffer.from(bytes).toString('utf8');
const sample=key=>readFileSync(join(fixtures,docs[key]));
const clone=(key,modify)=>{
 const z=unzipSync(sample(key));
 const change=(path,f)=>{
   const original=raw(z[path]),next=f(original);
   assert.notEqual(next,original);
   z[path]=Buffer.from(next);
 };
 modify(change);
 return Buffer.from(zipSync(z,{mtime:new Date(2001,0,1)}));
};
const styleDef=(id,parent,more='',name=id)=>'<w:style w:type="paragraph" w:customStyle="1" w:styleId="'+id+'"><w:name w:val="'+name+'"/><w:basedOn w:val="'+parent+'"/>'+more+'</w:style>';
const tableDef='<w:style w:type="table" w:customStyle="1" w:styleId="LogTable"><w:name w:val="Log Table"/><w:tblStylePr w:type="firstRow"><w:pPr><w:keepLines/></w:pPr><w:rPr><w:u w:val="double"/></w:rPr></w:tblStylePr></w:style>';
const errorDefs=styleDef('Drift','Unknown')+styleDef('LoopA','LoopB')+styleDef('LoopB','LoopA');
const mark=(style,text)=>'<w:p><w:pPr><w:pStyle w:val="'+style+'"/></w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
const num=(ref='')=>'<w:abstractNum w:abstractNumId="740"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'+ref+'<w:lvlText w:val="%1."/><w:pPr><w:ind w:hanging="180"/></w:pPr></w:lvl></w:abstractNum>';
function addNum(change,ref=''){
 change(numbering,xml=>xml.replace('<w:num w:numId=',num(ref)+'<w:num w:numId=').replace('</w:numbering>','<w:num w:numId="740"><w:abstractNumId w:val="740"/></w:num></w:numbering>'));
}
function layered(){
 const row=text=>'<w:tr><w:tc><w:p><w:pPr><w:pStyle w:val="TransferNote"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="740"/></w:numPr><w:spacing w:before="100"/></w:pPr><w:r><w:rPr><w:rStyle w:val="ReadingEmphasis"/><w:b w:val="0"/><w:color w:val="A42D18"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p></w:tc></w:tr>';
 const table='<w:tbl><w:tblPr><w:tblStyle w:val="LogTable"/><w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>'+row('Ledger')+row('Body')+'</w:tbl>';
 return clone('D029',change=>{
    for(const file of styles)change(file,x=>x.replace('</w:styles>',tableDef+errorDefs+'</w:styles>'));
    addNum(change);
    change(main,x=>x.replace('<w:body>','<w:body>'+table+mark('Drift','Missing parent')+mark('LoopA','Cycle')));
 });
}
const hash=b=>createHash('sha256').update(b).digest('hex');
const root=realpathSync(mkdtempSync(join(tmpdir(),'docx-style-origins-'))),project=join(root,'project');
const savedHome=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
const record={tree:buildId(),sources:{},checks:[],rejections:[]};
let tree,workspace;
before(async()=>{
 for(const [key,name] of Object.entries(docs))record.sources[key]={name,sha256:hash(sample(key))};
 mkdirSync(project);
 process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'default');
 tree=new RunningTree(join(root,'data'));
 workspace=(await tree.dispatch('workspace.add',{path:project,name:'DOCX style origins'})).id;
});
after(async()=>{
 try{
  for(const [code,s] of Object.entries(record.sources))assert.equal(hash(sample(code)),s.sha256);
  {
   mkdirSync(checkFiles.output,{recursive:true});
   writeFileSync(join(checkFiles.output,'style-origins.json'),JSON.stringify(record,null,2)+'\n');
  }
 }finally{
  await tree?.close();
  if(savedHome===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=savedHome;
  rmSync(root,{recursive:true,force:true});
 }
});
const batch=(...commands)=>({kind:'document.batch',commands});
const plain=x=>JSON.parse(JSON.stringify(x));
const getStyle=(w,id)=>w.styleSheet.styles.find(s=>s.id===id);
const transfer=w=>w.blocks.find(b=>b.text?.startsWith('Transfer entry'));
const firstCell=(word,i=0)=>word.blocks[0].rows[i].cells[0].blocks[0];
const changed=(a,b)=>{
 const before=unzipSync(a),after=unzipSync(b);
 return Object.keys({...before,...after}).filter(k=>!before[k]||!after[k]||hash(before[k])!==hash(after[k])).sort();
};
function exercise(key,label,doc,input,scenario){
 test(key+' '+label,async()=>{
  const bytes=input?input():sample(doc);
  for(const actor of ['editor','agent']){
   const path=join(project,key+'-'+actor+'.docx');
   writeFileSync(path,bytes);
   const call=(action,args)=>tree.dispatch('document.'+action,{workspace,...args});
   const {id}=await call('open',{path,editor:true});
   let discarded=false;
   try{
    await call('mode',{id,edit:true});
    const status=()=>call('status',{id});
    const native=()=>tree.tree.startById('mokrew.document.docx').get(id).native;
    const original=native().ast(),initial=await status();
    const invoke=async(name,params)=>{
     let answer=await tree.dispatch('tool.invoke',{workspace,name,input:{id,...params}});
     if(answer.detailResource)answer=JSON.parse(tree.resources.bytes(answer.detailResource).toString());
     if(!answer.ok)throw new Error(answer.text);
     return JSON.parse(answer.text);
    };
    const query=async(scope,target)=>{
     const {source,content}=await invoke('document_read',{word:{scope,id:target,...(scope==='paragraph'?{explainFormat:true}:{})}});
     assert.deepEqual(source,{kind:'session',id,revision:(await status()).revision});
     return content.word;
    };
    const submit=(command,revision=initial.revision)=>actor==='agent'?
     invoke('document_edit',{revision,command}):call('command',{id,revision,command});
    const refuse=async(command,re)=>{
     const current=native().ast(),state=await status();
     let reason;
     await assert.rejects(submit(command),error=>{
      reason=error.message;
      assert.match(reason,re);
      return true;
     });
     assert.strictEqual(native().ast(),current);
     assert.deepEqual(await status(),state);
     assert.equal(hash(readFileSync(path)),hash(bytes));
     record.rejections.push({key,doc,actor,kind:command.kind,reason});
    };
    const plan=scenario(original.word),views=[];
    const check=async(applied)=>{
     const ast=native().ast().word;
     const preview=await call('preview',{id});
     const revision=(await status()).revision;
     assert.equal(preview.document.revision,revision);
     const target=plan.focus(ast),p=await query('paragraph',target.id);
     const shown=plan.focus(preview.content.word);
     assert.equal(shown.id,target.id);
     assert.equal(shown.text,p.text);
     assert.equal(p.text,target.text);
     assert.deepEqual(shown.runs.map(r=>[r.text,r.bold,r.color,r.fontSize]),target.runs.map(r=>[r.text,r.bold,r.color,r.fontSize]));
     const detail=plain(await plan.verify({w:ast,p,query,applied}));
     assert.equal(hash(readFileSync(path)),hash(bytes));
     views.push({revision,detail});
     return detail;
    };
    const before=await check(false);
    await plan.refuse?.(refuse,query);
    if(!plan.command){
     assert.deepEqual(await check(false),before);
     record.checks.push({key,doc,actor,source:hash(bytes),views});
     continue;
    }
    const receipt=await submit(plan.command),updated=await status();
    assert.equal(receipt.change.origin,actor);
    assert.equal(receipt.change.baseRevision,initial.revision);
    assert.equal(updated.revision,initial.revision+1);
    assert.equal(updated.cursor,initial.cursor+1);
    assert.equal(updated.dirty,true);
    const edited=native().ast();
    const after=await check(true);
    assert.notDeepEqual(before,after);
    await refuse(plan.command,/版本|revision|过期/iu);
    const undo=await call('command',{id,revision:updated.revision,direction:'undo'});
    assert.strictEqual(native().ast(),original);
    assert.equal(undo.dirty,false);
    assert.equal(hash(native().serialize()),hash(bytes));
    assert.deepEqual(await check(false),before);
    const redo=await call('command',{id,revision:undo.revision,direction:'redo'});
    assert.strictEqual(native().ast(),edited);
    assert.deepEqual(await check(true),after);
    const saved=await call('save',{id,revision:redo.revision});
    const disk=readFileSync(path),parts=changed(bytes,disk);
    assert.equal(saved.dirty,false);
    assert.equal(saved.version,hash(disk));
    assert.deepEqual([...receipt.change.changedParts].sort(),parts);
    assert.deepEqual(parts,[...plan.parts].sort());
    const archive=unzipSync(disk);
    plan.xml?.(file=>raw(archive[file]));
    await call('discard',{id});discarded=true;
    const cold=open(docs[doc],readFileSync(path));
    try{
     const w=cold.ast().word;
     const q=async(scope,id)=>cold.read({scope,id,...(scope==='paragraph'?{explainFormat:true}:{})}).word;
     const p=await q('paragraph',plan.focus(w).id);
     assert.deepEqual(plain(await plan.verify({w,p,query:q,applied:true})),after);
     assert.equal(hash(cold.serialize()),hash(disk));
     record.checks.push({key,doc,actor,source:hash(bytes),command:plan.command,views,
      saveRevision:saved.revision,saved:hash(disk),parts,cold:true});
    }finally{cold.close()}
   }finally{if(!discarded)await call('discard',{id})}
  }
 });
}

exercise('ED-12','one property falls through the table, numbering, style and direct layers','D029',layered,w=>({
 focus:firstCell,parts:[main],
 command:{kind:'word.setRunFormat',paragraphId:firstCell(w).id,startOffset:0,endOffset:6,format:{color:null}},
 async refuse(no){
  await no({kind:'word.setRunFormat',paragraphId:firstCell(w).id,startOffset:0,endOffset:7,format:{color:null}},/range|outside|offset/iu);
 },
 async verify({w,p,query,applied}){
  const r=p.runs[0],f=p.paragraphFormat;
  assert.equal(w.blocks[0].styleId,'LogTable');
  const table=await query('table',w.blocks[0].id);
  assert.equal(table.items[0].cells[0].paragraphIds[0],p.id);
  assert.equal(firstCell(w).listMarker.text,'1.');
  assert.deepEqual([f.lineSpacing,f.keepLines,f.hangingIndent,f.leftIndent,f.rightIndent,f.spaceBefore],[1.15,true,9,8,14,5]);
  const layer=p.formatSources;
  assert.deepEqual([layer.lineSpacing,layer.keepLines,layer.hangingIndent,layer.leftIndent,layer.spaceBefore],
    ['document','table','numbering','paragraphStyle','direct']);
  assert.deepEqual([r.language,r.underlineStyle,r.fontSize,r.italic,r.bold],['en-US','double',14,true,false]);
  const source=r.formatSources;
  assert.deepEqual([source.language,source.underlineStyle,source.fontSize,source.italic,source.bold],
    ['document','table','paragraphStyle','characterStyle','direct']);
  assert.equal(r.color,applied?'#633C96':'#A42D18');
  assert.equal(source.color,applied?'characterStyle':'direct');
  assert.deepEqual(r.directFormat,applied?{bold:false}:{bold:false,color:'#A42D18'});
  assert.deepEqual(p.format.paragraph.chain.map(s=>s.id),['TransferNote','MeasurementBase','Normal']);
  assert.equal(p.format.characters[0].chain[0].id,'ReadingEmphasis');
  const other=await query('paragraph',firstCell(w,1).id);
  assert.equal(other.runs[0].color,'#A42D18');
  assert.equal(other.runs[0].underlineStyle,undefined);
  assert.equal(other.paragraphFormat.keepLines,undefined);
  const missing=(await query('paragraph',w.blocks[1].id)).format.paragraph;
  const cycle=(await query('paragraph',w.blocks[2].id)).format.paragraph;
  assert.deepEqual([missing.unresolved,missing.id,cycle.unresolved,cycle.id],['missing','Unknown','cycle','LoopA']);
  assert.equal((await query('styles','Drift')).style.missingParent,'Unknown');
  for(const id of ['LoopA','LoopB'])assert.equal((await query('styles',id)).style.inheritanceCycle,true);
  return {color:r.color,colorSource:source.color,activeLayers:[layer.lineSpacing,layer.keepLines,layer.hangingIndent,
   layer.leftIndent,source.italic,source.bold],unresolved:[missing.unresolved,cycle.unresolved]};
 },
 xml(read){
  const cell=read(main).match(/<w:tc\b[^>]*>[^]*?<\/w:tc>/u)[0],props=cell.match(/<w:rPr\b[^>]*>([^]*?)<\/w:rPr>/u)[1];
  assert.match(props,/w:rStyle w:val="ReadingEmphasis"/u);
  assert.match(props,/w:b w:val="0"/u);
  assert.doesNotMatch(props,/<w:(?:color|i|u|sz|lang|rFonts)\b/u);
  assert.doesNotMatch(cell,/<w:(?:keepLines|ind)\b/u);
 },
}));

const del={kind:'word.deleteStyle',styleId:'SpareJacket'};
const linked=()=>clone('D029',change=>{
 for(const file of styles)change(file,x=>x.replace('</w:styles>',styleDef('Travel','Normal','<w:next w:val="SpareJacket"/>')+'</w:styles>'));
});
exercise('WC-026-next','reject in-use next style, then retarget and delete together','D029',linked,()=>({
 focus:transfer,parts:styles,
 async refuse(no){
  await no(del,/style is in use: SpareJacket/u);
  await no({...del,styleId:'Normal'},/default DOCX style/u);
  await no({...del,styleId:'Absent'},/not found/u);
 },
 command:batch({kind:'word.updateStyle',styleId:'Travel',next:'Normal'},del),
 async verify({w,p,query,applied}){
  const s=(await query('styles','Travel')).style;
  assert.equal(s.nextStyle,applied?'Normal':'SpareJacket');
  assert.equal(getStyle(w,'Travel').nextStyle,s.nextStyle);
  assert.equal(Boolean(getStyle(w,'SpareJacket')),!applied);
  if(applied)await assert.rejects(query('styles','SpareJacket'),/没有对象|not found/u);
  else assert.equal((await query('styles','SpareJacket')).style.id,del.styleId);
  assert.equal(p.styleId,'TransferNote');
  return {next:s.nextStyle,exists:!applied};
 },
 xml(read){
  for(const file of styles){
   assert.doesNotMatch(read(file),/SpareJacket/u);
   assert.match(read(file),/w:styleId="Travel"[^>]*>[^]*?<w:next w:val="Normal"/u);
  }
 },
}));
exercise('WC-026-number','do not remove a style owned solely by a numbering level','D029',
 ()=>clone('D029',change=>addNum(change,'<w:pStyle w:val="SpareJacket"/>')),()=>({
  focus:transfer,
  async refuse(no){await no(del,/style is in use: SpareJacket/u)},
  async verify({w,query}){
   const s=(await query('styles','SpareJacket')).style;
   const n=w.numbering.abstracts.find(n=>String(n.id)==='740');
   assert.equal(n.levels[0].paragraphStyleId,s.id);
   assert.equal(s.id,'SpareJacket');
   return {numbering:n.id,retained:s.id};
  },
 }));
exercise('WC-026','delete an unreferenced custom style from both definition parts','D029',null,()=>({
 focus:transfer,parts:styles,command:del,
 async refuse(no){await no({...del,styleId:'MeasurementBase'},/style is in use/u)},
 async verify({w,p,query,applied}){
  assert.equal(p.styleId,'TransferNote');
  assert.equal(Boolean(getStyle(w,'SpareJacket')),!applied);
  if(applied)await assert.rejects(query('styles','SpareJacket'),/没有对象|not found/u);
  else assert.equal((await query('styles','SpareJacket')).style.id,del.styleId);
  return {exists:!applied,inherited:p.runs[0].color};
 },
 xml(read){
  for(const file of [...styles,main,numbering])assert.doesNotMatch(read(file),/SpareJacket/u);
 },
}));

const duplicateName=()=>clone('D029',change=>{
 const labels=styleDef('LogLeft','MeasurementBase','<w:next w:val="LogRight"/>','Shift transfer')+
   styleDef('LogRight','ReleaseBase','<w:next w:val="LogLeft"/>','Shift transfer');
 for(const file of styles)change(file,x=>x.replace('</w:styles>',labels+'</w:styles>'));
 change(main,x=>x.replace('<w:body>','<w:body>'+mark('LogLeft','Left')+mark('LogRight','Right')));
});
exercise('WC-024','use both same-name IDs as base and following style without ambiguous lookups','D029',duplicateName,()=>{
 const cmd={kind:'word.createStyle',styleType:'paragraph',name:'ReadingEmphasis',styleId:'DirectedLedger',basedOn:'LogLeft',next:'LogRight'};
 return {
  focus:w=>w.blocks[0],parts:styles,command:cmd,
  async refuse(no){
   await no({...cmd,name:'Shift transfer'},/style name already exists/u);
   await no({...cmd,styleId:'LogRight'},/identifier already exists/u);
   await no({...cmd,next:'ReadingEmphasis'},/following style/u);
  },
  async verify({w,p,query,applied}){
   const a=(await query('styles','LogLeft')).style,b=(await query('styles','LogRight')).style;
   assert.equal(a.name,b.name);
   assert.notEqual(a.id,b.id);
   assert.deepEqual([a.basedOn,a.nextStyle,b.basedOn,b.nextStyle],['MeasurementBase','LogRight','ReleaseBase','LogLeft']);
   assert.equal(p.runs[0].fontSize,14);
   assert.equal((await query('paragraph',w.blocks[1].id)).runs[0].fontSize,17);
   const created=getStyle(w,cmd.styleId);
   assert.equal(Boolean(created),applied);
   const character=(await query('styles','ReadingEmphasis')).style;
   assert.equal(character.type,'character');
   if(applied){
    const item=(await query('styles',cmd.styleId)).style;
    assert.equal(item.name,character.name);
    assert.deepEqual([item.type,item.basedOn,item.nextStyle],['paragraph',a.id,b.id]);
    assert.deepEqual([created.basedOn,created.nextStyle],[a.id,b.id]);
   }
   return {ids:[a.id,b.id],created:applied?cmd.styleId:null,instanceSizes:[14,17]};
  },
  xml(read){
   for(const part of styles){
    const definition=read(part).match(/<w:style\b[^>]*w:styleId="DirectedLedger"[^>]*>[^]*?<\/w:style>/u)[0];
    assert.match(definition,/w:basedOn w:val="LogLeft"/u);
    assert.match(definition,/w:next w:val="LogRight"/u);
    assert.equal(read(part).match(/<w:name w:val="Shift transfer"/gu).length,2);
   }
  },
 };
});
exercise('WC-025','a base style changes inheritors without flattening overrides','D029',null,()=>{
 const cmd={kind:'word.updateStyle',styleId:'MeasurementBase',runFormat:{fontSize:19,color:'#1E2244'}};
 return {
  focus:transfer,command:cmd,parts:styles,
  async refuse(no){
   await no({...cmd,basedOn:'TransferNote'},/inheritance cycle/u);
   await no({...cmd,styleId:'Absent'},/not found/u);
  },
  async verify({w,p,query,applied}){
   const parent=(await query('styles',cmd.styleId)).style;
   assert.equal(parent.runFormat.fontSize,applied?19:14);
   assert.equal(parent.runFormat.color,applied?'#1E2244':'#234E6E');
   const [first,override,last]=p.runs;
   const inherited=r=>[r.fontSize,r.color,r.formatSources.fontSize,r.formatSources.color];
   for(const run of [first,last])assert.deepEqual(inherited(run),[parent.runFormat.fontSize,parent.runFormat.color,'paragraphStyle','paragraphStyle']);
   assert.deepEqual(inherited(override),[21,'#AD3131','direct','direct']);
   assert.equal(transfer(w).runs[0].color,first.color);
   assert.equal((await query('styles','ReleaseBase')).style.runFormat.fontSize,17);
   return {inherited:inherited(first),direct:inherited(override)};
  },
  xml(read){
   for(const file of styles){
    const body=read(file).match(/<w:style\b[^>]*w:styleId="MeasurementBase"[^>]*>[^]*?<\/w:style>/u)[0];
    assert.match(body,/w:color w:val="1E2244"/u);
    assert.match(body,/w:sz w:val="38"/u);
   }
  },
 };
});
exercise('WM-16','keep linked styles, defaults, inherited toggles and a direct off independent','D029',null,w=>({
 focus:transfer,parts:[main,...styles],
 command:batch({kind:'word.updateStyle',styleId:'TransferNote',runFormat:{bold:null}},
  {kind:'word.setRunFormat',paragraphId:transfer(w).id,startOffset:0,endOffset:8,format:{bold:false}}),
 async verify({w,p,query,applied}){
  const def=w.styleSheet.documentDefaults.run.children.find(n=>n.name==='sz');
  assert.equal(def.attributes[0].value,'22');
  const body=w.blocks.find(b=>b.text?.startsWith('Unstyled dispatch'));
  assert.equal(body.runs[0].fontSize,11);
  assert.equal((await query('paragraph',body.id)).runs[0].formatSources.language,'document');
  const parent=(await query('styles','MeasurementBase')).style,derived=(await query('styles','TransferNote')).style;
  const linked=(await query('styles','ReadingEmphasis')).style;
  assert.deepEqual([parent.runFormat.bold,derived.basedOn,derived.link,linked.link,derived.nextStyle],
    [true,'MeasurementBase','ReadingEmphasis','TransferNote','Normal']);
  assert.equal(getStyle(w,derived.id).linkedStyle.id,linked.id);
  assert.equal(derived.runFormat.bold,applied?undefined:false);
  const [first,tail]=p.runs;
  assert.equal(first.bold,false);
  if(applied){
   assert.deepEqual([first.text,first.directFormat.bold,first.formatSources.bold],['Transfer',false,'direct']);
   assert.deepEqual([tail.text,tail.bold,tail.directFormat.bold,tail.formatSources.bold],[' entry ',true,undefined,'paragraphStyle']);
  }else{
   assert.equal(first.formatSources.bold,'paragraphStyle');
   assert.equal(first.directFormat.bold,undefined);
  }
  return {chain:[derived.id,parent.id],runSources:p.runs.map(r=>r.formatSources.bold),bold:p.runs.map(r=>r.bold),linked:linked.id,next:derived.nextStyle};
 },
 xml(read){
  for(const part of styles){
   const body=read(part).match(/<w:style\b[^>]*w:styleId="TransferNote"[^>]*>[^]*?<\/w:style>/u)[0];
   assert.doesNotMatch(body,/<w:b\b/u);
   assert.match(body,/w:link w:val="ReadingEmphasis"/u);
  }
  assert.match(read(main),/<w:b w:val="(?:0|false)"\s*\/><w:bCs w:val="(?:0|false)"\s*\/><\/w:rPr><w:t[^>]*>Transfer<\/w:t>/u);
 },
}));

exercise('WC-022','disable bold on just the first half of the heading','D067',
 ()=>clone('D067',change=>change(main,x=>x.replace('East Canal Shift Register','East Canal Shift Register!'))),
 w=>{
  const paragraphId=w.blocks[0].id,length=w.blocks[0].text.length;
  assert.equal(length,26);
  const command={kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:length/2,format:{bold:false}};
  return {
   focus:w=>w.blocks[0],parts:[main],command,
   async refuse(no){await no({...command,endOffset:0},/range|outside|offset/iu)},
   async verify({w,p,applied}){
    assert.equal(p.styleId,'Title');
    assert.equal(p.text,'East Canal Shift Register!');
    assert.equal(p.runs.length,applied?2:1);
    const first=p.runs[0],last=p.runs.at(-1);
    assert.equal(first.endOffset,applied?13:26);
    assert.equal(first.bold,!applied);
    assert.equal(first.directFormat.bold,applied?false:undefined);
    assert.equal(first.formatSources.bold,applied?'direct':'paragraphStyle');
    assert.equal(last.bold,true);
    assert.equal(last.directFormat.bold,undefined);
    assert.equal(last.formatSources.bold,'paragraphStyle');
    assert.equal(w.blocks[0].runs.length,p.runs.length);
    return {states:p.runs.map(r=>[r.startOffset,r.endOffset,r.bold,r.formatSources.bold])};
   },
   xml(read){
    const first=read(main).match(/<w:p\b[^>]*>[^]*?<\/w:p>/u)[0];
    assert.equal(first.match(/<w:b\b/gu).length,1);
    assert.match(first,/<w:b w:val="0"/u);
   },
  };
 });
const override={spaceBefore:14,spaceAfter:13,lineSpacing:2,lineRule:'auto'};
const reset=Object.fromEntries(Object.keys(override).map(k=>[k,null]));
const spacing=(id,paragraphFormat)=>({kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat});
function alreadySpaced(){
 const s=open(docs.D028,sample('D028'));
 try{
  s.apply(spacing(s.ast().word.blocks[3].id,override));
  return s.save();
 }finally{s.close()}
}
for(const clearing of [false,true])exercise(clearing?'WC-023-reset':'WC-023',
 clearing?'remove the four direct properties and recover the original heading':'override paragraph and line spacing in one edit',
 'D028',clearing?alreadySpaced:null,w=>({
  focus:w=>w.blocks[3],parts:[main],command:spacing(w.blocks[3].id,clearing?reset:override),
  async refuse(no){await no(spacing('word:para:11ABFD92',override),/not found/iu)},
  async verify({p,w,applied}){
   const direct=clearing!==applied;
   const attributes=values=>Object.keys(override).map(k=>values?.[k]);
   const f=attributes(p.paragraphFormat),sources=attributes(p.formatSources);
   assert.equal(p.styleId,'Heading1');
   assert.deepEqual(f,direct?[14,13,2,'auto']:[24,0,1.15,'auto']);
   assert.deepEqual(attributes(p.directParagraphFormat),direct?f:[undefined,undefined,undefined,undefined]);
   assert.deepEqual(sources,direct?Array(4).fill('direct'):['paragraphStyle','paragraphStyle','document','document']);
   assert.deepEqual(attributes(w.blocks[3].paragraphFormat),f);
   assert.equal(w.blocks[4].paragraphFormat.spaceAfter,8);
   return {direct,values:f,sources};
  },
  xml(read){
   const heading=read(main).match(/<w:p\b[^>]*>[^]*?<\/w:p>/gu)[3];
   assert.match(heading,/w:pStyle w:val="Heading1"/u);
   if(clearing)assert.doesNotMatch(heading,/w:(?:before|after|line|lineRule)="/u);
   else for(const item of ['before="280"','after="260"','line="480"','lineRule="auto"'])assert.ok(heading.includes('w:'+item));
  },
 }));
