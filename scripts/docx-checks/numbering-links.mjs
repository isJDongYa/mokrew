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
import { installed, buildId, packageFile, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'numbering-links');
import assert from 'node:assert/strict';
import { join } from 'node:path';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateWordSchema } = await installed('growth.document.docx/dist/engine/docxRuntime/wordSchemaValidation.js');

const name='docx-19-operating-procedures-numbering.docx';
const src=join(checkFiles.fixtures,name);
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const bytes=readFileSync(src);
const hash=b=>createHash('sha256').update(b).digest('hex');
const report={build:buildId(),name,source:hash(bytes),invalid:[],cycles:[],schema:[]};
const doc='word/document.xml',sty='word/styles.xml',num='word/numbering.xml',links='word/_rels/document.xml.rels';
const text=(p,k)=>strFromU8(p[k]);
const put=(p,k,v)=>{p[k]=strToU8(v)};
function sub(p,k,from,to){
  const old=text(p,k),next=old.replace(from,to);
  assert.notEqual(old,next,String(from));put(p,k,next);
}
const pack=p=>Buffer.from(zipSync(p,{level:1,mtime:new Date(2020,0,1)}));
const resolveWord=s=>s.ast().word;
const numbered=w=>w.blocks.filter(b=>b.numberingId);
const marks=blocks=>blocks.map(b=>b.listMarker?.text??b.listMarker?.kind);
const base=['1.','1.A)','i.','ii.','1.B)','2.','2.A)','iii.','3.','7.','8.','1.','三、','四、','picture','picture'];
const shifted=['7.','7.A)','i.','ii.','7.B)','8.','8.A)','iii.','9.',...base.slice(9)];
function alias(){
  const p=unzipSync(bytes);
  sub(p,num,'<w:num w:numId="1">','<w:abstractNum w:abstractNumId="90"><w:numStyleLink w:val="AliasStyle"/></w:abstractNum>$&');
  sub(p,num,'w:numId="201"><w:abstractNumId w:val="91"','w:numId="201"><w:abstractNumId w:val="90"');
  sub(p,sty,'</w:styles>','<w:style w:styleId="AliasStyle" w:type="numbering"><w:name w:val="Alias"/><w:pPr><w:numPr><w:numId w:val="202"/></w:numPr></w:pPr></w:style>$&');
  return p;
}
const aliasBytes=pack(alias());
const bad=(label,mutate,code)=>{
  const p=alias();mutate(p);const data=pack(p),s=open(name,data);
  try{
    const w=resolveWord(s),issues=w.partDiagnostics??[];
    assert.ok(issues.some(d=>d.code===code),label+JSON.stringify(issues));
    assert.ok(numbered(w).filter(b=>b.numberingId==='201').every(b=>!b.listMarker));
    assert.deepEqual(marks(numbered(w).slice(-2)),['picture','picture']);
    report.invalid.push({label,code,issues,input:hash(data)});
  }finally{s.close()}
};
bad('self reference',p=>sub(p,sty,'w:numId w:val="202"','w:numId w:val="201"'),'numbering-style-cycle');
bad('two instance cycle',p=>sub(p,num,'w:numId="202"><w:abstractNumId w:val="91"','w:numId="202"><w:abstractNumId w:val="90"'),'numbering-style-cycle');
bad('unknown target',p=>sub(p,sty,'w:numId w:val="202"','w:numId w:val="999"'),'numbering-style-target');
bad('cancelled target',p=>sub(p,sty,'w:numId w:val="202"','w:numId w:val="0"'),'numbering-style-target');
bad('paragraph is not a numbering style',p=>sub(p,sty,'w:styleId="AliasStyle" w:type="numbering"','w:styleId="AliasStyle" w:type="paragraph"'),'numbering-style-target');
bad('missing style',p=>sub(p,num,'w:val="AliasStyle"','w:val="Lost"'),'numbering-style-target');
bad('missing abstract list',p=>sub(p,num,'w:numId="201"><w:abstractNumId w:val="90"','w:numId="201"><w:abstractNumId w:val="998"'),'numbering-missing-abstract');
bad('duplicate abstract',p=>sub(p,num,'<w:abstractNum w:abstractNumId="90">','<w:abstractNum w:abstractNumId="90"/>$&'),'numbering-duplicate-abstract');
bad('duplicate concrete list',p=>sub(p,num,'</w:numbering>','<w:num w:numId="201"><w:abstractNumId w:val="91"/></w:num>$&'),'numbering-duplicate-instance');

const identity=level=>[level.numberingId,level.numberingLevel,level.numberingDefinition?.suffix,level.listMarker?.text??level.listMarker?.resourceId];
function exercise(label,data,verify,merge=false){
  const s=open(name,data),a=unzipSync(data);
  const check=session=>{
    const w=resolveWord(session);
    const paragraphs=numbered(w);
    for(const p of paragraphs){
      const instance=w.numbering.instances.find(v=>v.id===p.numberingId);
      assert.ok(instance&&w.numbering.abstracts.some(v=>v.id===instance.abstractId));
      assert.deepEqual(instance.levels.find(l=>l.index===p.numberingLevel),p.numberingDefinition);
      if(p.listMarker?.kind==='picture'){
        assert.deepEqual([p.listMarker.width,p.listMarker.height],[9,9]);
        assert.ok(session.readPreviewResource(p.listMarker.resourceId).bytes.length>10);
      }
    }
    if(merge){
      assert.deepEqual(marks(paragraphs),[...base,...shifted]);
      const imported=paragraphs.slice(16),ids=new Set(imported.map(p=>p.numberingId));
      assert.equal(ids.size,4);
      const v=w.numbering.instances.filter(i=>ids.has(i.id));
      assert.ok(v.every(i=>!['201','202','203','204'].includes(i.id)&&!['90','91','92'].includes(i.abstractId)));
      assert.equal(v.find(i=>i.id===imported[0].numberingId).linkedNumberingId,imported[9].numberingId);
      const def=w.numbering.abstracts.find(i=>i.id===v.find(i=>i.id===imported[0].numberingId).abstractId);
      assert.match(def.numberingStyleLink,/^Import/u);
      assert.ok(w.styles.some(i=>i.type==='numbering'&&i.id===def.numberingStyleLink));
      const old=paragraphs[14].listMarker,copy=imported[14].listMarker;
      assert.notEqual(old.id,copy.id);
      assert.equal(hash(session.readPreviewResource(old.resourceId).bytes),hash(session.readPreviewResource(copy.resourceId).bytes));
    }else verify(paragraphs,w);
    return paragraphs.map(identity);
  };
  const initial=Buffer.from(s.serialize()),prior=numbered(resolveWord(s)).map(identity);
  if(!merge)check(s);
  else assert.deepEqual(marks(numbered(resolveWord(s))),base);
  const cmd=merge?{kind:'word.insertDocumentContent',base64:aliasBytes.toString('base64')}:{kind:'word.insertParagraph',text:'Preserve numbering.'};
  s.apply(cmd);const actual=check(s),updated=Buffer.from(s.serialize());
  assert.ok(!updated.equals(initial));
  s.undo();assert.deepEqual(numbered(resolveWord(s)).map(identity),prior);assert.ok(initial.equals(s.serialize()));
  s.redo();assert.ok(updated.equals(s.serialize()));assert.deepEqual(check(s),actual);
  const saved=Buffer.from(s.save());s.close();const b=unzipSync(saved);
  const changed=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||hash(a[k])!==hash(b[k]));
  if(!merge)assert.deepEqual(changed,[doc]);
  else for(const k of [doc,sty,num])assert.ok(changed.includes(k));
  const t=open(name,saved);assert.deepEqual(check(t),actual);
  const instances=resolveWord(t).numbering.instances.filter(i=>i.linkedNumberingId);
  t.close();
  report.cycles.push({label,kind:cmd.kind,source:hash(data),undo:hash(initial),redo:hash(updated),save:hash(saved),changed,reopened:actual,instances});
}
exercise('source',bytes,p=>assert.deepEqual(marks(p),base));
exercise('forward style reference',aliasBytes,p=>assert.deepEqual(marks(p),shifted));
const nested=alias();
sub(nested,num,'w:numId="201"><w:abstractNumId w:val="90"/>','$&<w:lvlOverride w:ilvl="0"><w:startOverride w:val="0"/></w:lvlOverride>');
exercise('alias owns start',pack(nested),p=>assert.deepEqual(marks(p),['0.','0.A)','i.','ii.','0.B)','1.','1.A)','iii.','2.',...base.slice(9)]));
exercise('merge with collisions',bytes,undefined,true);
assert.equal(hash(readFileSync(src)),report.source);
function record(){writeFileSync(join(out,'links.json'),JSON.stringify(report,null,2)+'\n')}
record();console.log(report.cycles.length,'cold opens',report.invalid.length,'diagnostics');

const branch=alias();
sub(branch,num,'<w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:suff w:val="tab"/>',
  '<w:multiLevelType w:val="multilevel"/><w:styleLink w:val="AliasStyle"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:suff w:val="space"/>');
sub(branch,num,'<w:numFmt w:val="upperLetter"/><w:suff w:val="tab"/>','<w:numFmt w:val="upperLetter"/><w:pStyle w:val="IndirectPara"/><w:suff w:val="nothing"/>');
sub(branch,sty,'</w:styles>','<w:style w:styleId="IndirectPara" w:type="paragraph"><w:name w:val="Style list"/><w:pPr><w:numPr><w:numId w:val="201"/></w:numPr></w:pPr></w:style>$&');
const styled=cancel=>'<w:p><w:pPr><w:pStyle w:val="IndirectPara"/>'+
  (cancel?'<w:numPr><w:ilvl w:val="2"/><w:numId w:val="0"/></w:numPr>':'')+'</w:pPr><w:r><w:t>'+(cancel?'Cancel':'Associated')+'</w:t></w:r></w:p>';
sub(branch,doc,'<w:body>','$&'+styled(true)+styled(false));
exercise('cancellation and association',pack(branch),(p,w)=>{
  const canceled=w.blocks.find(b=>b.text==='Cancel');
  for(const field of ['numberingId','numberingLevel','numberingDefinition','listType','listMarker'])assert.equal(canceled[field],undefined,field);
  assert.equal(p[0].text,'Associated');assert.equal(p[0].numberingLevel,1);assert.equal(p[0].listMarker.text,'7.A)');
  assert.equal(p[0].numberingDefinition.suffix,'nothing');
  assert.equal(p[1].numberingDefinition.suffix,'space');
  assert.equal(p[3].numberingDefinition.suffix,'tab');
  assert.equal(w.numbering.abstracts.find(a=>a.id==='91').styleLink,'AliasStyle');
});
function rootCheck(label,change,expected,path){
  const p=unzipSync(bytes);change(p);
  const s=open(name,pack(p)),w=resolveWord(s);
  assert.equal(w.numbering?.partPath,path,label);
  if(expected)assert.ok(w.partDiagnostics.some(d=>d.role==='numbering'&&d.code===expected));
  if(!path)assert.ok(!numbered(w).some(b=>b.listMarker));
  else assert.deepEqual(marks(numbered(w)),base);
  report.invalid.push({label,expected,path,issues:w.partDiagnostics??[]});s.close();
}
rootCheck('missing relationship',p=>sub(p,links,/<Relationship [^>]*\/numbering"[^>]*\/>/u,''));
rootCheck('unexpected namespace',p=>sub(p,num,'http://schemas.openxmlformats.org/wordprocessingml/2006/main','urn:other'),'definition-root');
rootCheck('content type',p=>sub(p,'[Content_Types].xml','wordprocessingml.numbering+xml','wordprocessingml.styles+xml'),'definition-content-type');
rootCheck('alternate location',p=>{
  for(const path of [num,'word/_rels/numbering.xml.rels']){
    p[path.replace('numbering.xml','other-numbers.xml')]=p[path];delete p[path];
  }
  sub(p,links,'numbering.xml','other-numbers.xml');sub(p,'[Content_Types].xml','numbering.xml','other-numbers.xml');
},null,'word/other-numbers.xml');
record();

for(const [family,w] of [['strict','http://purl.oclc.org/ooxml/wordprocessingml/main'],['transitional','http://schemas.openxmlformats.org/wordprocessingml/2006/main']]){
  function check(label,body,good=true,part=num){
    const tag=part===num?'numbering':part===doc?'document':'settings';
    const xml='<w:'+tag+' xmlns:w="'+w+'">'+body+'</w:'+tag+'>';
    const source=Buffer.from(xml);
    const result=validateWordSchema(new Map([[part,source]]),[{path:part,contentType:'application/xml'}],family);
    assert.equal(result.checkedParts,1,label);
    assert.equal(!result.invalidParts,good,JSON.stringify({label,family,issue:result.issues[0]}));
    report.schema.push({label,family,part,hash:hash(source),good,
      ...(label.startsWith('format domain ')?{xml}:{}),...(!good?{issue:result.issues[0]}:{})});
  }
  const abstract=s=>'<w:abstractNum w:abstractNumId="1">'+s+'</w:abstractNum>';
  const lvl=s=>'<w:lvl w:ilvl="0">'+s+'</w:lvl>';
  const level=(label,s,ok)=>check(label,abstract(lvl(s)),ok);
  const concrete=s=>'<w:num w:numId="5"><w:abstractNumId w:val="1"/>'+s+'</w:num>';
  const over=s=>'<w:lvlOverride w:ilvl="0">'+s+'</w:lvlOverride>';
  const picture=s=>'<w:numPicBullet w:numPicBulletId="26">'+s+'</w:numPicBullet>';
  const isT=family==='transitional';
  check('empty numbering','');
  check('missing abstract id','<w:abstractNum/>',false);
  check('missing ilvl',abstract('<w:lvl/>'),false);
  check('missing num id','<w:num><w:abstractNumId w:val="1"/></w:num>',false);
  check('missing abstract reference','<w:num w:numId="1"/>',false);
  check('abstract reference twice',concrete('<w:abstractNumId w:val="1"/>'),false);
  check('missing override ilvl',concrete('<w:lvlOverride/>'),false);
  check('start followed by level',concrete(over('<w:startOverride w:val="7"/>'+lvl(''))));
  check('reverse override',concrete(over(lvl('')+'<w:startOverride w:val="7"/>')),false);
  for(const n of [0,1,9,10]){
    check('abstract levels '+n,abstract(lvl('').repeat(n)),n<=9);
    check('level overrides '+n,concrete(over('').repeat(n)),n<=9);
  }
  check('required picture id','<w:numPicBullet><w:drawing/></w:numPicBullet>',false);
  check('drawing',picture('<w:drawing/>'));
  check('pict',picture('<w:pict/>'),isT);
  check('missing drawing',picture(''),false);
  check('double drawing',picture('<w:drawing/><w:drawing/>'),false);
  check('pict and drawing',picture('<w:pict/><w:drawing/>'),false);
  const cleanup='<w:numIdMacAtCleanup w:val="7"/>';
  const rootItems=[picture('<w:drawing/>'),abstract(''),concrete(''),cleanup];
  check('root order',rootItems.join(''));
  for(let i=0;i<rootItems.length;i++){
    check('root multiplicity '+i,rootItems[i].repeat(12),i!==3);
    if(i)check('root reversed '+i,rootItems[i]+rootItems[i-1],false);
  }
  const val=(key,v)=>'<w:'+key+' w:val="'+v+'"/>';
  for(const item of ['singleLevel','multilevel','hybridMultilevel','mixed'])
    check('multilevel '+item,abstract(val('multiLevelType',item)),item!=='mixed');
  check('multilevel missing',abstract('<w:multiLevelType/>'),false);
  const headers=[val('nsid','01020304'),val('multiLevelType','multilevel'),val('tmpl','00000000'),val('name','A'),val('styleLink','B'),val('numStyleLink','C')];
  check('abstract fields',abstract(headers.join('')+lvl('')));
  for(const [i,f] of headers.entries()){
    check('duplicate abstract field '+i,abstract(f+f),false);
    check('misordered abstract field '+i,abstract(lvl('')+f),false);
  }
  for(const s of ['tab','space','nothing','newline'])level('suffix '+s,val('suff',s),s!=='newline');
  level('suffix missing','<w:suff/>',false);
  level('text omitted','<w:lvlText/>');
  level('text and flag','<w:lvlText w:val="%1" w:null="true"/>');
  level('text invalid flag','<w:lvlText w:null="3"/>',false);
  level('text invalid attribute','<w:lvlText w:body="hello"/>',false);
  level('numfmt missing','<w:numFmt/>',false);
  level('numfmt custom','<w:numFmt w:val="custom" w:format="01"/>');
  level('legacy omitted','<w:legacy/>',isT);
  level('legacy full','<w:legacy w:legacy="1" w:legacySpace="240" w:legacyIndent="-100"/>',isT);
  for(const bad of ['w:legacy="maybe"','w:legacySpace="-1"','w:legacyIndent="n/a"','w:extra="1"'])
    level('legacy invalid '+bad,'<w:legacy '+bad+'/>',false);
  const children=[val('start','1'),val('numFmt','decimal'),val('lvlRestart','0'),val('pStyle','P'),'<w:isLgl/>',val('suff','tab'),
    val('lvlText','%1.'),val('lvlPicBulletId','1'),...(isT?['<w:legacy/>']:[]),val('lvlJc',isT?'left':'start'),'<w:pPr/>','<w:rPr/>'];
  level('all level fields',children.join(''));
  for(const [i,f] of children.entries()){
    level('duplicate level field '+i,f+f,false);
    if(i)level('reversed level field '+i,f+children[i-1],false);
  }
  const change='<w:numberingChange w:id="3" w:author="Tester"/>';
  const props=[val('ilvl','1'),val('numId','5'),...(isT?[change]:[]),'<w:ins w:id="4" w:author="Tester"/>'];
  const pr=(label,s,ok)=>check(label,'<w:body><w:p><w:pPr><w:numPr>'+s+'</w:numPr></w:pPr></w:p></w:body>',ok,doc);
  pr('numPr empty','');pr('numPr all',props.join(''));pr('revision only',change,isT);
  for(const [i,p] of props.entries()){
    pr('duplicate numPr child '+i,p+p,false);
    if(i)pr('reversed numPr '+i,p+props[i-1],false);
  }
  const zip='OfficeOpenXML-XMLSchema-'+(isT?'Transitional':'Strict')+'.zip';
  const xsd=text(unzipSync(readFileSync(join(packageFile('document/assets/ooxml-schemas'),zip))),'wml.xsd');
  const decl=xsd.split('name="ST_NumberFormat">')[1].split('</xsd:simpleType>')[0];
  const tokens=Array.from(decl.matchAll(/<xsd:enumeration value="([^"]+)"/gu),m=>m[1]);
  assert.equal(new Set(tokens).size,63);
  for(const v of [...tokens,'otherNumber']){
    const expected=v!=='otherNumber';
    check('format domain val '+v,abstract(lvl(val('numFmt',v))),expected);
    check('format domain fmt '+v,'<w:body><w:sectPr><w:pgNumType w:fmt="'+v+'"/></w:sectPr></w:body>',expected,doc);
    check('format domain numFmt '+v,'<w:captions><w:caption w:name="Fig" w:numFmt="'+v+'"/></w:captions>',expected,'word/settings.xml');
  }
}
record();console.log(report.schema.length,'schema tests',report.cycles.length,'cold opens');
