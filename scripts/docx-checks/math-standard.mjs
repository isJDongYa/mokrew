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
const checkFiles = documentCheck('docx', 'math-standard');
// DR-07 and the OMML type matrix, using the installed DOCX AST and its
// package-level schema validator. Each negative changes one constraint.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const sha=data=>createHash('sha256').update(data).digest('hex');
const report={build:buildId(),sources:{},schema:[]};
const record=()=>writeFileSync(join(out,'math-standard.json'),JSON.stringify(report,null,2)+'\n');
const source={};
for(const [id,name,prefix] of [
  ['D046','docx-33-reservoir-flow-equations.docx','eec74a4c46b3'],
  ['D047','docx-34-intake-calibration-worksheet.docx','1ec461eccb7f'],
  ['D104','docx-67-calibration-strict.docx','e02f62ef4a7f'],
  ['D108','docx-69-tidal-intake-headers.docx','94443539c57e'],
]){
  const bytes=readFileSync(join(root,name));
  const hash=sha(bytes);
  assert.ok(hash.startsWith(prefix),name);
  writeFileSync(join(out,name),bytes);
  source[id]=readFileSync(join(out,name));
  report.sources[id]={name,hash};
}
const document='word/document.xml',settings='word/settings.xml';
const zip=parts=>Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1),level:1}));
const xml=(bytes,key=document)=>strFromU8(unzipSync(bytes)[key]);
const item=(s,id)=>s.read({scope:'equations',id}).word.item;
const issues=async(s,part)=>(await s.validateSchema(undefined,part)).issues.map(({xpath,detail})=>({xpath,detail}));
const el=(name,body='')=>'<m:'+name+'>'+body+'</m:'+name+'>';
const val=(name,value)=>'<m:'+name+(value===undefined?'':' m:val="'+value+'"')+'/>';
const tags=names=>names.split(' ').map(name=>val(name)).join('');
const r=text=>el('r',el('t',text));
const arg=(name,text='x')=>el(name,r(text));
const expr=body=>el('oMath',body);
const para=body=>el('oMathPara',body);
const ctrl=body=>el('ctrlPr',body);
const properties='<w:rPr><w:i/><w:sz w:val="24"/></w:rPr>';
const control=ctrl(properties);
const track=(name,body='',id=name==='ins'?51:52)=>'<w:'+name+' w:id="'+id+'" w:author="Observer '+id
  +'" w:date="2026-12-16T05:00:00Z">'+body+'</w:'+name+'>';
const numbered=ids=>ids.map(i=>typeof i==='number'?'OM-'+String(i).padStart(3,'0'):i);
const rows=[];
const specimen=(ids,valid,label,markup,mode='term')=>rows.push({ids:numbered(ids),valid,label,markup,mode});
const yes=(...args)=>specimen(args[0],true,...args.slice(1));
const no=(...args)=>specimen(args[0],false,...args.slice(1));
const variants=(id,name,wrap,allowed,invalid,optional=false,mode='term')=>{
  const ids=Array.isArray(id)?id:[id];
  for(const value of [...allowed,undefined,...invalid]){
    const ok=value===undefined?optional:allowed.includes(value);
    specimen(ids,ok,name+' '+(value??'(omitted)'),wrap(val(name,value)),mode);
  }
};
const withPr=(kind,fields,content=arg('e'))=>el(kind,el(kind+'Pr',fields)+content);
const matrixCell=arg('e','a')+el('e');
const matrixRow=el('mr',matrixCell);
const matrix=props=>withPr('m',props,matrixRow);
const columns=props=>el('mcs',el('mc',el('mcPr',props)));
const inside=name=>fields=>withPr(name,fields);
const style=props=>el('r',el('rPr',props)+el('t','i'));
const group=props=>el('box',el('e',el('argPr',props)+r('v')));
const fraction=props=>withPr('f',props,arg('num')+arg('den','2'));
const integral=props=>withPr('nary',props,arg('sub','0')+arg('sup','1')+arg('e','x dx'));
const jc=prop=>para(el('oMathParaPr',prop)+expr(r('x')));
const config=props=>el('mathPr',props);
variants([1,2],'count',tag=>matrix(columns(tag)),[1,255],[0,256]);
variants([3,4],'argSz',group,[-2,0,2],[-3,3]);
for(const tag of ['rSpRule','cGpRule'])variants([5,6],tag,matrix,[0,1,2,3,4],[-1,5]);
for(const tag of ['rSp','cSp','cGp'])variants([7,8],tag,matrix,[0,4294967295],[-1,4294967296]);
for(const tag of ['begChr','sepChr','endChr','chr'])
  variants([9,10],tag,inside(tag==='chr'?'acc':'d'),['','(','𝛼'],['ab']);
variants(11,'lit',style,[0,1,'true','false'],['onx'],true);
variants(12,'mathFont',config,['','Cambria Math','等线'],[],true,'settings');
no([12],'math font with wrong attribute namespace',config('<m:mathFont w:val="STIX Two Math"/>'),'settings');
no([12],'math font content',config(el('mathFont','Cambria Math')),'settings');
variants(13,'mcJc',tag=>matrix(columns(tag)),['left','center','right','inside','outside'],['other']);
variants(14,'baseJc',matrix,['inline','top','center','bottom','inside','outside'],['other']);
variants([15,16],'shp',inside('d'),['centered','match'],['other']);
variants([17,18],'type',fraction,['bar','skw','lin','noBar'],['other']);
variants([19,20],'limLoc',integral,['undOvr','subSup'],['other']);
variants([21,22],'pos',inside('bar'),['top','bot'],['other']);
variants([23,24],'scr',style,['roman','script','fraktur','double-struck','sans-serif','monospace'],['other'],true);
variants([25,26],'sty',style,['p','b','i','bi'],['other'],true);
for(const value of [undefined,0,1,255,256]) specimen([1,27],value===undefined||value===1||value===255,
  'alnAt '+value,style(value===undefined?'<m:brk/>':'<m:brk m:alnAt="'+value+'"/>'));
yes([28,29,30,31],'script style and Word run properties',el('r',el('rPr',tags('lit scr sty brk aln'))+
  properties+'<m:t xml:space="preserve"> x </m:t><w:tab/><m:t xml:space="default">y</m:t>'));
yes([28,29,30,31],'empty run, repeated text, normal text',el('r')+el('r',el('t','1')+el('t','2'))+style(tags('nor')));
no([28,29],'script after style',style(tags('sty scr')));
no([28,29],'normal and script',style(tags('nor scr')));
no([28,29,31],'duplicate properties',el('r',tags('rPr rPr')));
no([30],'unknown space',el('r','<m:t xml:space="extra">x</m:t>'));
no([31],'run properties after text',el('r',el('t','x')+properties));
const changeIds=[32,'X-148','X-149','X-428','DR-07'];
for(const field of ['lit','nor','scr','sty','brk','aln'])no([28,29],'duplicate run property '+field,style(val(field).repeat(2)));
no([27,29],'out of order break',style(tags('aln brk')));
no([30],'text contains elements',el('r',el('t',el('t','x'))));
no([31],'repeated Word properties',el('r',properties+properties));
no([31],'wrong run property order',el('r',properties+el('rPr')));
yes([31],'math text and word text',el('r',el('rPr')+properties+'<w:t>u</w:t>'+el('t','v')));
yes([31],'Word field character',el('r','<w:fldChar w:fldCharType="begin"/>'));
yes([31],'literal space',el('r','<m:t xml:space="preserve">   </m:t>'));
yes([32,'X-428'],'plain run property change',fraction(ctrl('<w:rPr><w:b/><w:rPrChange w:id="61" w:author="Source"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>')));
const nested=track('ins',track('del',properties));
for(const [label,value,ok] of [
  ['empty control','',true],['run properties',properties,true],['empty insertion',track('ins'),true],
  ['empty deletion',track('del'),true],['deletion properties',track('del',properties),true],
  ['insertion properties',track('ins',properties),true],['nested deletion properties',nested,true],
  ['nested empty deletion',track('ins',track('del')),false],
  ['two properties',properties+properties,false],['two changes',track('ins')+track('del'),false],
  ['insertion and properties',track('ins')+properties,false],
  ['deletion duplicate properties',track('del',properties+properties),false],
  ['insertion duplicate properties',track('ins',properties+properties),false],
  ['insertion both branches',track('ins',track('del',properties)+properties),false],
  ['deletion inside deletion',track('del',track('del',properties,53)),false],
  ['missing deletion ID',track('del').replace(' w:id="52"',''),false],
  ['missing insertion author',track('ins').replace(' w:author="Observer 51"',''),false],
  ['bad revision date',track('ins').replace('2026-12-16T05:00:00Z','bad'),false],
  ['nested missing author',track('ins',track('del',properties).replace(' w:author="Observer 52"','')),false],
  ['two nested deletions',track('ins',track('del',properties)+track('del',properties,53)),false],
  ['missing author',track('del').replace(' w:author="Observer 52"',''),false],
  ['missing change ID',track('ins').replace(' w:id="51"',''),false],
])specimen(changeIds,ok,label,fraction(ctrl(value)));

// One smallest valid tree, one full property tree, duplicate properties, and
// a missing branch at each required position for every OMML operator.
const args=names=>names.split(' ').map((name,i)=>arg(name,String(i+1)));
const cols=val('count',2)+val('mcJc','center');
const rowsOfMatrix=columns(cols);
const operators=[
  [33,'acc',val('chr','̂'),'e'],[35,'bar',val('pos','top'),'e'],
  [37,'box',tags('opEmu noBreak diff brk aln'),'e'],
  [39,'borderBox',tags('hideTop hideBot hideLeft hideRight strikeH strikeV strikeBLTR strikeTLBR'),'e'],
  [41,'d',val('begChr','[')+val('sepChr',',')+val('endChr',']')+val('grow')+val('shp','match'),'e'],
  [43,'eqArr',val('baseJc','center')+tags('maxDist objDist')+val('rSpRule',1)+val('rSp',24),'e'],
  [45,'f',val('type','skw'),'num den'],[47,'func','','fName e'],
  [49,'groupChr',val('chr','⏞')+val('pos','top')+val('vertJc','bot'),'e'],
  [51,'limLow','','e lim'],[53,'limUpp','','e lim'],
  [58,'m',val('baseJc','top')+val('plcHide')+val('rSpRule',1)+val('cGpRule',2)+val('rSp',24)
    +val('cSp',4)+val('cGp',1)+rowsOfMatrix,'mr'],
  [61,'nary',val('chr','∫')+val('limLoc','undOvr')+tags('grow subHide supHide'),'sub sup e'],
  [63,'phant',tags('show zeroWid zeroAsc zeroDesc transp'),'e'],
  [65,'rad',val('degHide'),'deg e'],[67,'sPre','','sub sup e'],[69,'sSub','','e sub'],
  [71,'sSubSup',val('alnScr'),'e sub sup'],[73,'sSup','','e sup'],
];
for(const [id,name,properties,names] of operators){
  const ids=[id,id===58?60:id+1,75,76,'DR-07'];
  const children=names==='mr'?[matrixRow]:args(names);
  const content=children.join(''),pr=el(name+'Pr',properties+control);
  yes(ids,name+' defaults',el(name,content));
  yes(ids,name+' explicit',el(name,pr+content));
  yes([id],name+' empty property list',withPr(name,'',content));
  for(const field of properties.match(/<m:\w+\b[^>]*\/>|<m:mcs>.*?<\/m:mcs>/gu)??[]){
    no([id],name+' duplicate '+field.match(/^<m:(\w+)/u)[1],withPr(name,properties.replace(field,field+field),content));
  }
  if(children.length>1)no(ids,name+' reversed arguments',el(name,[...children].reverse().join('')));
  no(ids,name+' repeated properties',el(name,pr+pr+content));
  no(ids,name+' repeated control',withPr(name,properties+control+control,content));
  if(properties)no(ids,name+' misplaced properties',withPr(name,control+properties,content));
  children.forEach((_,i)=>no(ids,name+' missing '+names.split(' ')[i],el(name,pr+children.filter((_,j)=>i!==j).join(''))));
  if(['d','eqArr','m'].includes(name))yes(ids,name+' repeat rows',el(name,pr+content+content));
  else no(ids,name+' extra operand',el(name,pr+content+children.at(-1)));
}
const tableIds=[55,56,57,58,59,60];
yes(tableIds,'multiple columns and rows',withPr('m',el('mcs',el('mc')+el('mc',el('mcPr',cols))),matrixRow.repeat(2)));
yes(tableIds,'single empty cell',el('m',el('mr',el('e'))));
no(tableIds,'empty column list',matrix(el('mcs')));
no(tableIds,'empty matrix row',el('m',el('mr')));
no(tableIds,'repeated column rules',matrix(el('mcs',el('mc',tags('mcPr mcPr')))));
no(tableIds,'column order',matrix(columns(val('mcJc','left')+val('count',2))));
for(const name of ['count','mcJc']){
  const tag=val(name,name==='count'?1:'center');
  no([55,56,57],name+' twice',matrix(columns(tag+tag)));
}
yes([55,56,57],'explicit empty column properties',matrix(columns('')));
const mathContent=[75,76,90,'X-423'];
yes(mathContent,'hyperlink and field branches','<w:hyperlink w:anchor="test"><w:r><w:t>t</w:t></w:r></w:hyperlink><w:fldSimple w:instr=" NUMPAGES "/>');
yes(mathContent,'run change branches',track('ins',r('u'))+track('del',r('v')));
yes(mathContent,'range with equation','<w:bookmarkStart w:id="41" w:name="Formula"/>'+r('u')+'<w:bookmarkEnd w:id="41"/>');
no(mathContent,'non-run content','<w:body/>');
yes(mathContent,'run and field',r('x')+'<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>');
yes(mathContent,'content control and repeated runs','<w:sdt><w:sdtContent><w:r><w:t>a</w:t></w:r></w:sdtContent></w:sdt>'+r('x')+r('y'));
yes(mathContent,'empty expression','');
no(mathContent,'foreign paragraph property','<w:jc/>');
no(mathContent,'illegal property at root',el('argPr'));
const fullArg=el('argPr',val('argSz',-1))+r('u')+r('v')+control;
for(const [name,parent] of [
  ['num',value=>el('f',value+arg('den'))],['den',value=>el('f',arg('num')+value)],
  ['deg',value=>el('rad',value+arg('e'))],['e',value=>el('box',value)],
  ['sub',value=>el('sSub',arg('e')+value)],['sup',value=>el('sSup',arg('e')+value)],
  ['fName',value=>el('func',value+arg('e'))],['lim',value=>el('limLow',arg('e')+value)],
]) {
  yes([77,78],name+' full argument',parent(el(name,fullArg)));
  yes([77,78],name+' empty argument',parent(el(name)));
  no([77,78],name+' repeated argument property',parent(el(name,el('argPr')+fullArg)));
  no([77,78],name+' repeated control property',parent(el(name,fullArg+control)));
  no([77,78],name+' trailing argument properties',parent(el(name,fullArg+el('argPr'))));
}
no([77,78],'duplicate argument size',group(val('argSz',1)+val('argSz',2)));
variants([79,80,81],'jc',jc,['left','right','center','centerGroup'],['other'],true,'root');
no([80,81],'duplicate justification',jc(tags('jc jc')),'root');
for(const name of ['lMargin','rMargin','preSp','postSp','interSp','intraSp','wrapIndent'])
  variants(82,name,config,[0,1440,'1in'],[-1,'1px'],false,'settings');
variants([83,84],'brkBin',config,['before','after','repeat'],['other'],true,'settings');
variants([85,86],'brkBinSub',config,['--','-+','+-'],['other'],true,'settings');
const allConfig=val('mathFont','STIX Two Math')+val('brkBin','before')+val('brkBinSub','+-')+tags('smallFrac dispDef')+
  val('lMargin',3)+val('rMargin',4)+val('defJc','right')+val('preSp',1)+val('postSp',2)+val('interSp',3)+val('intraSp',4);
for(const wrap of ['',val('wrapRight'),val('wrapIndent',120)])
  yes([87,88],'settings '+wrap,config(allConfig+wrap+val('intLim','subSup')+val('naryLim','undOvr')),'settings');
for(const name of ['intLim','naryLim'])variants([19,20],name,config,['subSup','undOvr'],['other'],false,'settings');
variants([79,80],'defJc',config,['left','right','center','centerGroup'],['other'],true,'settings');
variants([21,22],'vertJc',inside('groupChr'),['top','bot'],['other']);
for(const tag of (allConfig+val('intLim','subSup')+val('naryLim','undOvr')+val('wrapRight')+val('wrapIndent',2)).match(/<m:\w+\b[^>]*\/>/gu)){
  no([87,88],'duplicate setting '+tag.match(/^<m:(\w+)/u)[1],config(tag+tag),'settings');
}
yes([87,88],'empty settings',config(''),'settings');
no([87,88],'wrong settings order',config(tags('dispDef mathFont')),'settings');
no([87,88],'conflicting wrap properties',config(val('wrapRight')+val('wrapIndent',123)),'settings');
no([87,88],'settings duplicate font',config(tags('mathFont mathFont')),'settings');
no([87,88],'settings under equation',config(''));
no([87,88],'wrong settings namespace','<w:mathPr/>','settings');
no([88],'settings illegal operator',config(el('box')),'settings');
yes([89,90,91,92],'equation paragraph',para(expr(r('x'))),'root');
yes([89,90,91,92],'multiple equations',para(el('oMathParaPr')+expr('')+expr(r('x')+r('y'))),'root');
no([89,91],'empty equation paragraph',para(''),'root');
no([89,91],'duplicate paragraph properties',para(tags('oMathParaPr oMathParaPr')+expr('')),'root');
for(const [name,id] of [['oMathPara',91],['oMath',92]]){
  const body=name==='oMath'?expr(r('x')):para(expr(r('x')));
  no([id],name+' under settings',body,'settings');
  no([id],name+' wrong namespace','<w:'+name+'/>','root');
  no([id],name+' under fraction',el('f',body+arg('den')));
}

function sample(strict,row){
  const parts=unzipSync(source[strict?'D104':'D108']);
  const main=strict?'brief.xml':document;
  const w=strict?'http://purl.oclc.org/ooxml/wordprocessingml/main':'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const m=strict?'http://purl.oclc.org/ooxml/officeDocument/math':'http://schemas.openxmlformats.org/officeDocument/2006/math';
  const declarations=' xmlns:w="'+w+'" xmlns:m="'+m+'"';
  if(strict){
    const rel='_rels/brief.xml.rels',ct='[Content_Types].xml';
    parts[rel]=strToU8(strFromU8(parts[rel]).replace('</Relationships>','<Relationship Id="rPr" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/settings" Target="'+settings+'"/></Relationships>'));
    parts[ct]=strToU8(strFromU8(parts[ct]).replace('</Types>','<Override PartName="/'+settings+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'));
  }
  const content=row.mode==='settings'?expr(r('u')):row.mode==='root'?row.markup:expr(row.markup);
  const settingsBody=row.mode==='settings'?row.markup:config('');
  const marker=expr(r('A'));
  parts[settings]=strToU8('<w:settings'+declarations+'>'+settingsBody+'</w:settings>');
  parts[main]=strToU8('<w:document'+declarations+'><w:body><w:p>'+marker+'</w:p><w:p>'+content+'</w:p></w:body></w:document>');
  return {bytes:zip(parts),part:row.mode==='settings'?settings:main,main,content,settingsBody,m};
}
const compare=(s,row,spec)=>{
  const target=s.ast().word.blocks[1].runs.find(r=>r.math)?.math;
  if(row.valid||row.label==='nested empty deletion'){
    assert.ok(target?.ast,row.label);
    assert.equal(target.ast.namespaceUri,spec.m);
    assert.equal(target.display,spec.content.startsWith('<m:oMathPara>')?'block':'inline');
    assert.ok(s.ast().word.mathSettings);
    assert.equal(s.ast().word.mathSettings.namespaceUri,spec.m);
    assert.deepEqual(item(s,target.id).ast,target.ast);
  }
  return {math:target?.ast,settings:s.ast().word.mathSettings,revisions:s.ast().word.revisions};
};
const apply=(s,command,part)=>{
  const previous=s.ast(),bytes=Buffer.from(s.save());
  const receipt=s.apply(command),updated=s.ast();
  assert.ok(receipt.changed);
  assert.deepEqual(receipt.changedParts,[part]);
  assert.ok(s.undo());
  assert.equal(s.ast(),previous);
  assert.ok(Buffer.from(s.save()).equals(bytes));
  assert.ok(s.redo());
  assert.equal(s.ast(),updated);
};
async function test(row,strict) {
  const family=strict?'strict':'transitional';
  const spec=sample(strict,row),{main,part,bytes}=spec;
  const name=family+'.docx',s=open(name,bytes);
  assert.equal(s.ast().word.documentFamily,family);
  const errors=await issues(s,part);
  assert.equal(!errors.length,row.valid,JSON.stringify({family,row,errors}));
  if(!row.valid)assert.ok(errors.every(e=>e.xpath&&e.detail),JSON.stringify(errors));
  const data=compare(s,row,spec);
  const target=s.ast().word.blocks[0];
  apply(s,{kind:'word.editMathSlot',paragraphId:target.id,ordinal:0,path:[0,0],expected:'A',text:'B'},main);
  const saved=Buffer.from(s.save());
  assert.ok(xml(saved,main).includes(expr(r('B'))));
  const explicit=value=>value.replace(/<([mw]:\w+)([^>]*?)\s*\/>/gu,'<$1$2></$1>');
  assert.ok(explicit(xml(saved,main)).includes(explicit(spec.content)),xml(saved,main));
  assert.equal(xml(saved,settings),xml(bytes,settings));
  const cold=open(name,saved);
  assert.deepEqual(compare(cold,row,spec),data);
  assert.deepEqual(await issues(cold,part),errors);
  const result={input:sha(bytes),saved:sha(saved),retainedAST:sha(JSON.stringify(data)),errors};
  if(row.label.startsWith('nested ')||row.label==='equation paragraph'){
    writeFileSync(join(out,family+'-'+row.label.replaceAll(' ','-')+'.docx'),saved);
    result.revisions=data.revisions;
  }
  for(const session of [s,cold])session.close?.();
  return result;
}
for(const [index,row] of rows.entries()){
  try{
    const t=await test(row,false),s=await test(row,true);
    report.schema.push({...row,transitional:t,strict:s});
    if(index%100===0)console.log(index,row.label);
  }catch(error){record();console.error(index,row.label);throw error}
}
report.finishBuild=buildId();
record();
