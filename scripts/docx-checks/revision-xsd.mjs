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
const checkFiles = documentCheck('docx', 'revision-xsd');
// XSD declaration tests only. A syntactically valid revision can still be
// unpaired, so these intentionally minimal probes are separate from WM-25.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const root=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const report={build:buildId(),sources:{},cases:[]};
const dump=()=>writeFileSync(join(out,'revision-xsd.json'),JSON.stringify(report,null,2)+'\n');
const sources={};
const staged=join(out,'saved');
mkdirSync(staged,{recursive:true});
for(const [mode,filename,hash] of [['strict','docx-67-calibration-strict.docx','e02f62ef4a7f'],
    ['transitional','docx-69-tidal-intake-headers.docx','94443539c57e']]){
  const source=readFileSync(join(root,filename));
  assert.ok(sha(source).startsWith(hash));
  report.sources[mode]={filename,sha256:sha(source)};
  writeFileSync(join(out,filename),source);
  sources[mode]=readFileSync(join(out,filename));
}
const fields=attrs=>Object.entries(attrs).map(([key,value])=>value===undefined?'':' w:'+key+'="'+value+'"').join('');
const el=(name,body='',attrs={})=>'<w:'+name+fields(attrs)+'>'+body+'</w:'+name+'>';
const p=body=>el('p',body);
const r=body=>el('r',body);
const run=r(el('t','校'));
const clock='2026-12-16T08:12:00Z';
const author={id:101,author:'林',date:clock};
const marker=(name,body='',attrs=author)=>el(name,body,attrs);
const pp=body=>p(el('pPr',body)+run);
const paragraph=body=>pp(el('rPr',body));
const table=(rowPr,cellPr='')=>el('tbl','<w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>'+
  el('tr',el('trPr',rowPr)+el('tc',el('tcPr',cellPr)+p(run))));
const rows=[];
function specimen(ids,label,valid,body,part='main'){
  rows.push({ids:ids.map(id=>'X-'+String(id).padStart(3,'0')),label,valid,body,part});
}
function combinations(ids,label,wrap,base,required,optional={},invalid={}){
  const check=(name,added,valid)=>specimen(ids,label+' '+name,valid,wrap({...base,...added}));
  check('base',{},true);
  for(const attr of required)check('omit '+attr,{[attr]:undefined},false);
  for(const [attr,values] of Object.entries(optional)){
    check('omit '+attr,{[attr]:undefined},true);
    for(const value of values)check(attr+'='+value,{[attr]:value},true);
  }
  for(const [attr,value] of Object.entries(invalid))check('bad '+attr,{[attr]:value},false);
  check('unknown attribute',{notAllowed:1},false);
}
const id={id:17},displaced={displacedByCustomXml:['prev','next']},wrong={id:'abc',displacedByCustomXml:'side'};
const cols={...displaced,colFirst:[0,12],colLast:[0,18]};
const badCols={...wrong,colFirst:'2.5',colLast:'two'};
combinations([25,26],'bookmarkStart',a=>p(el('bookmarkStart','',a)),{...id,name:'Check'},['id','name'],cols,badCols);
for(const name of ['commentReference',...['Ins','Del','MoveFrom','MoveTo'].map(t=>'customXml'+t+'RangeEnd')])
  combinations([146],name,a=>p(name==='commentReference'?r(el(name,'',a)):el(name,'',a)),id,['id'],{},{id:'bad'});
for(const name of ['bookmarkEnd','commentRangeStart','commentRangeEnd','moveFromRangeEnd','moveToRangeEnd'])
  combinations([147],name,a=>p(el(name,'',a)),id,['id'],displaced,wrong);
for(const name of ['moveFromRangeStart','moveToRangeStart'])
  combinations([150],name,a=>p(el(name,'',a)),{...author,name:'Route'},['id','name','author','date'],cols,{...badCols,date:'bad'});
const tracked=(ids,label,wrap)=>combinations(ids,label,wrap,author,['id','author'],{date:[clock]},{id:'1.5',date:'not-a-date'});
for(const tag of ['ins','del','moveFrom','moveTo']){
  tracked([284,181,424],'paragraph '+tag,a=>paragraph(el(tag,'',a)));
  tracked([206],'run '+tag,a=>p(el(tag,run,a)));
  if(['ins','del'].includes(tag))tracked([284],'table row '+tag,a=>table(el(tag,'',a)));
  const math='<m:f><m:num/><m:den/></m:f>';
  for(const [mode,content,ok] of [
    ['empty','',true],['normal',run,true],['math',math,true],['repetition',run+math+run+math,true],
    ['nested change',marker(tag==='ins'?'del':'ins',run,{...author,id:202}),true],['block',p(run),false],
  ])specimen([206],tag+' '+mode,ok,p(marker(tag,content)));
}
for(const tag of ['cellIns','cellDel'])tracked([284],tag,a=>table('',el(tag,'',a)));
for(const tag of ['Ins','Del','MoveFrom','MoveTo'])
  tracked([284],'custom XML '+tag,a=>p(el('customXml'+tag+'RangeStart','',a)));
tracked([284],'numbering insertion',a=>pp(el('numPr',el('ins','',a))));
for(const [host,wrap] of [
  ['paragraph',a=>pp(el('numPr',el('numberingChange','',a)))],
  ['field',a=>p(r(el('fldChar',el('numberingChange','',a),{fldCharType:'begin'})))],
])combinations([285],host+' numbering change',wrap,author,['id','author'],{original:['','A.','第 2 项']},{date:'bad',id:'bad'});
for(const attr of ['markup','comments','insDel','formatting','inkAnnotations']){
  for(const value of [undefined,0,1,'true','false','other'])specimen([287],attr+' '+value,value!=='other',
    el('revisionView','',{[attr]:value}),'settings');
}
const paragraphMarks=['ins','del','moveFrom','moveTo'];
const controls=paragraphMarks.map((tag,i)=>marker(tag,'',{...author,id:500+i}));
const letters='<w:i/><w:b/><w:color w:val="234567"/><w:i/>';
const original=body=>paragraph(marker('rPrChange',el('rPr',body)));
for(const [ids,wrap] of [[[181,424],paragraph],[[183,424],original]]){
  specimen(ids,'empty mark',true,wrap(''));
  specimen(ids,'all marks',true,wrap(controls.join('')+letters));
  specimen(ids,'repeated base formatting',true,wrap(letters));
  specimen(ids,'reversed mark order',false,wrap([...controls].reverse().join('')));
  specimen(ids,'mark after formatting',false,wrap(letters+controls[0]));
  for(const [i,tag] of paragraphMarks.entries()){
    specimen(ids,'single '+tag,true,wrap(controls[i]));
    specimen(ids,'duplicate '+tag,false,wrap(controls[i]+controls[i]));
  }
}
specimen([181],'two rPrChange children',false,paragraph(marker('rPrChange',el('rPr')).repeat(2)));
specimen([181],'rPrChange before base properties',false,paragraph(marker('rPrChange',el('rPr'))+letters));
specimen([181],'mark properties then revision',true,paragraph(controls[0]+letters+marker('rPrChange',el('rPr',letters))));
const runProps=body=>p(r(el('rPr',body)+el('t','校')));
const mathDel=body=>p('<m:oMath><m:box><m:boxPr><m:ctrlPr>'+marker('ins',body,{...author,id:444})+
  '</m:ctrlPr></m:boxPr><m:e/></m:box></m:oMath>');
for(const [ids,host,wrap,tag,child,optional,content] of [
  [[170],'paragraph',pp,'pPrChange','pPr',false,'<w:keepNext/>'],
  [[181,182,183],'paragraph run',paragraph,'rPrChange','rPr',false,letters],
  [[194,196],'text run',runProps,'rPrChange','rPr',false,letters],
  [[194,196],'math control',mathDel,'del','rPr',false,letters],
  [[227],'section',body=>el('sectPr',body),'sectPrChange','sectPr',true,'<w:pgSz w:w="11000" w:h="16000"/>'],
]){
  tracked(ids,host,a=>wrap(el(tag,el(child),a)));
  for(const [label,tree,valid] of [
    ['none','',optional],['one empty',el(child),true],['one populated',el(child,content),true],
    ['two',el(child).repeat(2),false],['unexpected child',el('tblPr'),false],
    ['history within history',el(child,marker(tag,el(child))),false],
  ])specimen(ids,host+' '+label,valid,wrap(marker(tag,tree)));
}
// Probe every run formatting choice both in live properties and in the
// three distinct history contexts, including the paragraph mark context.
const samples={
  rStyle:'Review',rFonts:{ascii:'Times'},b:1,bCs:1,i:1,iCs:1,caps:0,smallCaps:0,
  strike:1,dstrike:0,outline:1,shadow:1,emboss:1,imprint:0,noProof:1,snapToGrid:0,
  vanish:0,webHidden:1,color:'226688',spacing:'12',w:'91%',kern:24,position:1,sz:32,szCs:32,
  highlight:'yellow',u:'single',effect:'none',bdr:'single',shd:'clear',fitText:500,
  vertAlign:'superscript',rtl:0,cs:1,em:'dot',lang:'zh-CN',eastAsianLayout:{combine:1},
  specVanish:0,oMath:1,
};
assert.equal(Object.keys(samples).length,39);
const previous=body=>runProps(marker('rPrChange',el('rPr',body)));
const propertyHosts=[
  [[193,425,427],'run',runProps],[[181],'paragraph',paragraph],
  [[183],'previous paragraph',original],[[196],'previous run',previous],
];
for(const [ids,host,wrap] of propertyHosts){
  for(const [tag,value] of Object.entries(samples)){
    const child=el(tag,'',typeof value==='object'?value:{val:value});
    specimen([...ids,426],host+' base '+tag,true,wrap(child+child));
  }
  specimen([...ids,426],host+' unexpected content',false,wrap(el('t','错误位置')));
}
const history=marker('rPrChange',el('rPr',letters));
for(const [label,content,valid] of [
  ['empty','',true],['one change',history,true],['after properties',letters+history,true],
  ['unknown',el('tblPr'),false],['double change',history+history,false],['change first',history+letters,false],
])specimen([193,425,427],'run properties '+label,valid,runProps(content));
for(const [label,content,valid] of [
  ['absent',el('t','左'),true],['present',el('rPr',letters)+el('t','右'),true],
  ['two',el('rPr',letters).repeat(2),false],['trailing',el('t','错')+el('rPr'),false],
])specimen([425],'run container '+label,valid,p(r(content)));
const smart=el('smartTag',run,{element:'test',uri:'urn:probe'});
const sdt=el('sdt',el('sdtContent',run));
const anchor=el('bookmarkStart','',{id:88,name:'Item'})+el('bookmarkEnd','',{id:88});
for(const tag of ['ins','del','moveFrom','moveTo']){
  for(const [label,body,valid] of [
    ['absent','',true],['customXml',el('customXml',run,{element:'test'}),true],
    ['smartTag',smart,true],['sdt',sdt,true],['dir',el('dir',run,{val:'ltr'}),true],
    ['bdo',el('bdo',run,{val:'rtl'}),true],['text',run,true],
    ['range',anchor,true],['repeated',smart+sdt+anchor+smart,true],
    ['invalid',el('tbl'),false],
  ])specimen([206,416],tag+' run content '+label,valid,p(marker(tag,body)));
}
for(const [label,body,valid] of [
  ['absent','',true],['smartTag',smart,true],['sdt',sdt,true],['range',anchor,true],
  ['repeated',anchor+smart+sdt+smart,true],['block',p(run),false],['dir',el('dir',run),false],
])specimen([417],'math run group '+label,valid,p('<m:oMath>'+body+'</m:oMath>'));
for(const [index,tag,content] of [[195,'rPr',letters],[171,'pPr','<w:keepNext/>']]){
  for(const [label,child,valid] of [
    ['absent','',true],['empty',el(tag),true],['populated',el(tag,content),true],
    ['two',el(tag).repeat(2),false],['invalid child',el('tblPr'),false],
  ])specimen([index],tag+'Default '+label,valid,el('docDefaults',el(tag+'Default',child)),'styles');
}
const rp=el('rPrDefault',el('rPr',letters)),par=el('pPrDefault',el('pPr'));
for(const [label,child,valid] of [
  ['empty','',true],['rPr only',rp,true],['pPr only',par,true],['both',rp+par,true],
  ['reversed',par+rp,false],['rPr twice',rp+rp,false],['pPr twice',par+par,false],['wrong',el('rPr'),false],
])specimen([58],'doc defaults '+label,valid,el('docDefaults',child),'styles');
// The percent form is shared. The decimal alternative is Transitional only.
for(const [type,legal,illegal] of [
  [397,['0%','1%','125%','599%','600%','0600%','000125%'],['601%','-1%','1.0%','+1%','1e2%','%','1%%']],
  [396,['0','1','125','599','600','+125','00125',' 125 '],['601','-1','125.0','1e2','','x']],
]){
  for(const val of [...legal,...illegal]){
    specimen([278,395,type],'text scale '+JSON.stringify(val),legal.includes(val),runProps(el('w','',{val})));
    rows.at(-1).scaling=legal.includes(val)?Number(val.replace('%','')):null;
  }
}
specimen([278],'text scale omitted',true,runProps(el('w')));
rows.at(-1).scaling=null;
specimen([278],'text scale unknown',false,runProps(el('w','',{other:125})));
rows.at(-1).scaling=null;
const styles='word/styles.xml';
const settings='word/settings.xml';
function input(mode,row){
  const strict=mode==='strict',parts=unzipSync(sources[mode]);
  const main=strict?'brief.xml':'word/document.xml';
  if(strict){
    const rel='_rels/brief.xml.rels',ct='[Content_Types].xml';
    parts[rel]=strToU8(strFromU8(parts[rel]).replace('</Relationships>','<Relationship Id="rPr" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/settings" Target="'+settings+'"/></Relationships>'));
    parts[ct]=strToU8(strFromU8(parts[ct]).replace('</Types>','<Override PartName="/'+settings+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'));
  }
  const ns=' xmlns:w="'+(strict?'http://purl.oclc.org/ooxml/wordprocessingml/main':'http://schemas.openxmlformats.org/wordprocessingml/2006/main')+'"'
    +' xmlns:m="'+(strict?'http://purl.oclc.org/ooxml/officeDocument/math':'http://schemas.openxmlformats.org/officeDocument/2006/math')+'"';
  if(row.part==='styles'){
    const rel=strict?'_rels/brief.xml.rels':'word/_rels/document.xml.rels',ct='[Content_Types].xml';
    const base=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    parts[rel]=strToU8(strFromU8(parts[rel]).replace('</Relationships>','<Relationship Id="rStyles" Type="'+base+'/styles" Target="'+(strict?styles:'styles.xml')+'"/></Relationships>'));
    parts[ct]=strToU8(strFromU8(parts[ct]).replace('</Types>','<Override PartName="/'+styles+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'));
    parts[styles]=strToU8('<w:styles'+ns+'>'+row.body+'</w:styles>');
  }
  const pref=row.part==='main'?row.body:'';
  parts[main]=strToU8('<w:document'+ns+'><w:body>'+p(run)+pref+'</w:body></w:document>');
  parts[settings]=strToU8('<w:settings'+ns+'>'+(row.part==='settings'?row.body:'')+'</w:settings>');
  return {main,part:row.part==='settings'?settings:row.part==='styles'?styles:main,bytes:Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}))};
}
const issues=async(s,part)=>(await s.validateSchema(undefined,part)).issues.map(({xpath,detail})=>({xpath,detail}));
const normal=xml=>xml.replace(/<(w|m):(\w+)([^>]*?)\s*\/>/gu,'<$1:$2$3></$1:$2>')
  .replace(/ (?:w14:paraId|mkid:id)="[^"]*"/gu,'');
async function validate(mode,row,index){
  const {bytes,part,main}=input(mode,row);
  const name=mode+'.docx',s=open(name,bytes);
  const errors=await issues(s,part);
  const expected=mode==='strict'&&(row.ids.includes('X-285')||row.ids.includes('X-396'))?false:row.valid;
  const scaling=expected?row.scaling:null;
  if('scaling' in row)assert.equal(s.ast().word.blocks[1].runs[0].scaling??null,scaling,mode+row.label);
  assert.equal(!errors.length,expected,JSON.stringify({mode,row,errors}));
  if(mode==='strict'&&row.ids.includes('X-285'))assert.ok(errors.some(e=>e.detail.includes('numberingChange')));
  for(const error of errors)assert.ok(error.xpath&&error.detail);
  const prior=s.ast();
  const receipt=s.apply({kind:'word.insertParagraph',text:'复验'});
  assert.deepEqual(receipt.changedParts,[main]);
  const after=s.ast();
  assert.ok(s.undo()&&s.ast()===prior);
  assert.equal(sha(s.save()),sha(bytes));
  assert.ok(s.redo()&&s.ast()===after);
  const saved=Buffer.from(s.save()),current=open(name,saved);
  assert.ok(normal(strFromU8(unzipSync(saved)[part])).includes(normal(row.body)),strFromU8(unzipSync(saved)[part]));
  assert.deepEqual(await issues(current,part),errors);
  if('scaling' in row)assert.equal(current.ast().word.blocks[1].runs[0].scaling??null,scaling,mode+row.label);
  writeFileSync(join(staged,mode+'-'+index+'.docx'),saved);
  return {expected,initial:sha(bytes),saved:sha(saved),errors,...('scaling'in row?{scaling}:{})};
}
for(const [index,row] of rows.entries()){
  try{
    const t=await validate('transitional',row,index),s=await validate('strict',row,index);
    report.cases.push({...row,transitional:t,strict:s});
    if(index%100===0)console.log(index,row.label);
  }catch(error){dump();console.error(index,row.label);throw error}
}
report.realScale=[];
for(const [source,filename,prefix,raw,expected] of [
  ['D141','docx-95-strict-invalid-lexicals.docx','83c0e1323e2f','601%',null],
  ['D142','docx-95-strict-web-handover.docx','346cde852c5e','125%',125],
  ['D143','docx-95-transitional-print-handover.docx','88f5ba936608','125',125],
]){
  const bytes=readFileSync(join(root,filename)),main='word/document.xml';
  assert.ok(sha(bytes).startsWith(prefix));
  writeFileSync(join(out,filename),bytes);
  const s=open(filename,readFileSync(join(out,filename)));
  const read=current=>current.ast().word.blocks.find(b=>b.text==='Calibrated specimen').runs[0].scaling??null;
  const scaleTag=input=>strFromU8(unzipSync(input)[main]).match(/<w:w\b[^>]*>/gu);
  assert.deepEqual(scaleTag(bytes),['<w:w w:val="'+raw+'"/>']);
  const errors=await issues(s,main);
  if(source==='D141')assert.ok(errors.some(e=>e.detail.includes('601%')));
  else assert.deepEqual(errors,[]);
  assert.equal(read(s),expected);
  const before=s.ast(),receipt=s.apply({kind:'word.insertParagraph',text:'不改原始比例'});
  assert.deepEqual(receipt.changedParts,[main]);
  const after=s.ast();
  assert.ok(s.undo()&&s.ast()===before);
  assert.equal(sha(s.save()),sha(bytes));
  assert.ok(s.redo()&&s.ast()===after);
  const saved=Buffer.from(s.save()),current=open(filename,saved);
  assert.equal(read(current),expected);
  assert.deepEqual(scaleTag(saved),scaleTag(bytes));
  assert.deepEqual(await issues(current,main),errors);
  assert.equal(sha(readFileSync(join(root,filename))),sha(bytes));
  report.realScale.push({source,filename,initial:sha(bytes),saved:sha(saved),raw,expected,errors});
}
for(const {filename,sha256} of Object.values(report.sources))assert.equal(sha(readFileSync(join(root,filename))),sha256);
report.finishBuild=buildId();
assert.equal(report.finishBuild,report.build);
dump();
console.log(rows.length,'cases');
