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
import { buildId, installed } from '../document-check.mjs';
// Usage: node scripts/docx-checks/wml-matrix.mjs "$MOKREW_TEST1_DIR" "$out" "$iso" roots
// Parent uses the shipped ECMA schemas. A separate process uses the two
// unmodified ISO archives. Only case hashes and diagnostic locations cross
// the catalog boundary. No fallback to a different schema edition.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {spawnSync} from 'node:child_process';
import {unzipSync,strFromU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { validateDocxEdition } = await installed('growth.document.docx/dist/engine/docxRuntime/wordSchemaEdition.js');
const { validateWordSchema } = await installed('growth.document.docx/dist/engine/docxRuntime/wordSchemaValidation.js');
import {main,readSource,sha} from '../docx-edition-inputs.mjs';
import {loadIsoCatalog} from '../check-docx-iso-catalog.mjs';
import {makePackage,names,variants,snapshot,changeRoot} from '../docx-wml-roots.mjs';
const [input,output,archives,suite='roots',flag]=process.argv.slice(2);
const iso=flag==='iso',out=resolve(output),prefix=join(out,suite);
mkdirSync(prefix,{recursive:true});
const source=readSource(resolve(input)),build=buildId();
const paired=iso?await loadIsoCatalog(resolve(archives)):null;
const validator=paired?.validateOoxmlSchema??validateWordSchema;
const key=x=>'X-'+('000'+x).slice(-3);
const matrix={build,source:sha(source),suite,rows:[],...iso?{archives:paired.expected,validator:paired.digest}:{}};
const mismatches=[];
function checkEdition(part,path,family,row){
  const tree=parseOoxmlXml(strFromU8(part),path);
  const report=validateDocxEdition(new Map([[path,part]]),[{path,contentType:'application/xml'}],family,[{path,tree}]);
  assert.equal(report.invalidParts,row.ok?0:1);
  const rule=row.ids.includes(177)?'strict-number-format':row.label==='office lock'?'picture-office-lock':'picture-office-child';
  assert.deepEqual(report.versionDifferences,row.ok===row.iso?[]:
    [{part:path,rule,ecma2016:'accepted',iso2026:'rejected'}]);
  return report.versionDifferences;
}
function schema(bytes,path,family,expected,tag){
  const v=validator(new Map([[path,bytes]]),[{path,contentType:'application/xml'}],family);
  const ok=!v.invalidParts;
  if(v.checkedParts!==1||ok!==expected){
    mismatches.push([tag,expected,v.checkedParts,v.invalidParts,v.issues.slice(0,2)]);
  }
  for(const issue of v.issues)assert.equal(issue.part,path);
  return {ok,...!ok?{issues:v.issues.map(i=>[i.xpath,i.detail])}:{}};
}
const classify=(name,variant)=>variant==='correct'||variant==='move';
function expectedRole(w,root,path,after=false){
  const read=snapshot(w,root),text=after?'South':'North';
  if(root==='glossaryDocument'){
    assert.deepEqual(read,[path,'North']);
    if(after)assert.ok(w.contentControls.some(x=>x.title==='North'));
  }else if(root==='settings')assert.deepEqual(read,[path,38,after]);
  else if(root==='webSettings'){
    assert.deepEqual(read,[path,123]);assert.equal(w.blocks[0].text,text);
  }else if(root==='recipients'){
    assert.deepEqual(read,after?['word/recipientData.xml',[0,1]]:[path,[0]]);
  }else if(root==='styles')assert.deepEqual(read,[path,!after]);
  else assert.deepEqual(read,[['comments','footnotes','endnotes'].includes(root)?'18':path,text]);
  return read;
}

function cycle(pkg,record,command,check){
  const {bytes}=pkg;
  const s=open('declaration.docx',bytes);
  try{
    const initial=s.ast();
    const unchanged=s.serialize();
    assert.ok(unchanged.equals(bytes));
    record.unchanged=sha(unchanged);
    const same=open('original.docx',unchanged);
    try{
      record.before=check(initial.word,false,bytes);
      assert.deepEqual(check(same.ast().word,false,unchanged),record.before);
    }finally{same.close()}
    const change=command(initial.word);
    const receipt=s.apply(change);
    assert.ok(receipt.changed);
    const edited=s.ast();
    assert.ok(s.undo());assert.strictEqual(s.ast(),initial);
    assert.ok(s.redo());assert.strictEqual(s.ast(),edited);
    record.command=change.kind;
    record.parts=receipt.changedParts;
    record.outputs=[];
    for(const mode of ['incremental','full']){
      const blob=compileDocxArchive(edited,readOoxmlArchive(bytes),mode);
      const file=join(prefix,'reopen-'+mode+'.docx');
      writeFileSync(file,blob);
      const saved=readFileSync(file);
      const t=open('saved.docx',saved);
      try{
        const after=check(t.ast().word,true,saved);
        assert.notEqual(sha(saved),record.unchanged);
        record.outputs.push({mode,sha:sha(saved),after});
      }finally{t.close()}
    }
  }finally{s.close()}
}
function processRoot(family,n,root,variant){
  const p=makePackage(source,family,root,undefined,variant);
  const good=classify(root,variant),label=[root,variant,family].join(' ');
  const record={ids:[key(n)],family,root,variant,path:p.path,package:sha(p.bytes),xml:sha(p.xml)};
  if(!['wrong root','foreign root'].includes(variant))
    record.declaration=schema(p.xml,p.path,family,true,label);
  if(iso)return record;
  if(good&&root==='webSettings')record.partEdit=probePart(p,root,prefix);
  if(root==='document'&&!good){
    assert.throws(()=>open('invalid.docx',p.bytes),e=>{
      record.rejected=e.message;
      return /officeDocument relationship|namespace|content type|root/iu.test(e.message);
    });
    return record;
  }
  cycle(p,record,w=>good?changeRoot(w,root):{kind:'word.insertParagraph',text:'Review'},
    (w,after,saved)=>{
      if(good){
        const read=expectedRole(w,root,p.path,after);
        const file=root==='recipients'?read[0]:p.path;
        const part=unzipSync(saved)[file];
        assert.ok(part);
        if(after){
          if(['webSettings','glossaryDocument'].includes(root))assert.equal(sha(part),record.xml);
          else assert.notEqual(sha(part),record.xml);
          schema(part,file,family,true,label+' edited');
        }
        return {read,part:sha(part)};
      }
      assert.equal(snapshot(w,root),undefined,label);
      if(root==='recipients')assert.equal(w.mailMergeSource?.recipientRules,undefined);
      assert.equal(sha(unzipSync(saved)[p.path]),record.xml);
      assert.equal(w.blocks.some(b=>b.text==='Review'),after);
      return {ignored:true,diagnostics:w.partDiagnostics?.map(d=>d.code)??[]};
    });
  return record;
}
import {probePart} from './wml-part-edits.mjs';
import {casesFor} from './wml-cases.mjs';
const generated=new Set(['http://schemas.microsoft.com/office/word/2010/wordml','http://www.w3.org/2000/xmlns/',
  'urn:mokrew:word-identifiers:2026']);
function fingerprint(part,path,after,inserted=false,containsTrack=false){
  const root=parseOoxmlXml(strFromU8(part),path).children.find(n=>n.kind==='element');
  if(after&&!containsTrack&&path==='word/settings.xml'){
    const tracked=root.children.filter(n=>n.name?.localName==='trackRevisions');
    assert.equal(tracked.length,1);
    root.children.splice(root.children.indexOf(tracked[0]),1);
  }
  if(inserted&&after){
    const body=root.children.find(n=>n.name?.localName==='body');
    const at=body.children.findIndex(n=>JSON.stringify(n).includes('South'));assert.ok(at>=0);
    body.children.splice(at,1);
  }
  const walk=n=>[n.name.namespaceUri,n.name.localName,
    n.attributes.filter(a=>!generated.has(a.name.namespaceUri)
      &&!(after&&n===root&&a.name.namespaceUri==='http://schemas.openxmlformats.org/markup-compatibility/2006'&&a.name.localName==='Ignorable')
      &&!(after&&n.name.localName==='t'&&n.children[0]?.value==='South'&&a.name.namespaceUri==='http://www.w3.org/XML/1998/namespace'&&a.name.localName==='space')).map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort(),
    n.children.filter(c=>c.kind==='element'||c.kind==='text'&&c.value.trim()).map(c=>c.kind==='element'?walk(c):
      (after&&path===main&&c.value==='South'?'North':c.value))];
  return sha(JSON.stringify(walk(root)));
}

function checkTextbox(p,tag){
  const s=open('host.docx',p.bytes);
  try{
    const before=s.ast(),state=s.state();
    const validation=validateDocxEdition(new Map([[p.path,p.xml]]),[{path:p.path,contentType:'application/xml'}],
      'transitional',before.xmlParts);
    assert.equal(validation.invalidParts,tag==='wrong namespace'?1:0);
    const box=before.word.blocks.find(b=>b.drawingId==='box-sample');
    assert.ok(box);
    assert.equal(box.text,tag==='Word'?'Green':undefined);
    const command={kind:'word.updateDrawing',drawingId:'box-sample',text:'Changed'};
    if(tag!=='Word'){
      assert.throws(()=>s.apply(command),/requires one w:txbxContent/u);
      assert.strictEqual(s.ast(),before);
      assert.deepEqual(s.state(),state);
    }else{
      assert.ok(s.apply(command).changed);
      assert.equal(s.ast().word.blocks.find(b=>b.drawingId==='box-sample').text,'Changed');
      assert.ok(s.undo());assert.strictEqual(s.ast(),before);
      assert.ok(s.redo());
      const t=open('box.docx',s.serialize());
      try{assert.equal(t.ast().word.blocks.find(b=>b.drawingId==='box-sample').text,'Changed')}finally{t.close()}
    }
    return {tag,issues:validation.issues,text:box.text??null,canEdit:tag==='Word'};
  }finally{s.close()}
}

function processCase(family,row){
  const {root,label,inner,attrs}=row;
  const p=makePackage(source,family,root,inner,'correct',attrs);
  const tag=[family,row.ids.join('/'),label].join(' '),expect=iso?row.iso:row.ok;
  const decl=schema(p.xml,p.path,family,expect,tag);
  const record={ids:row.ids.map(key),family,root,label,path:p.path,package:sha(p.bytes),xml:sha(p.xml),declaration:decl};
  if(iso)return record;
  if(row.hostCheck)record.hostCheck=checkTextbox(p,row.hostCheck);
  if([159,177,186].some(id=>row.ids.includes(id))){
    record.versionDifferences=checkEdition(p.xml,p.path,family,row);
  }
  if(row.refuse){
    assert.throws(()=>open('invalid.docx',p.bytes),e=>{
      record.rejected=e.message;
      return e.code===row.refuse&&e.part===p.path;
    });
    return record;
  }
  if(root!=='document'&&(root!=='settings'||row.containsTrack))record.partEdit=probePart(p,root,prefix);
  const expected=fingerprint(p.xml,p.path,false);
  const replace={kind:'word.replaceText',search:'North',replacement:'South',all:false};
  // There is no unambiguous note identity for a text replacement here.
  // Check transactional refusal, then test an independent insertion.
  const missingNote=row.ids.includes(110)&&label.endsWith('omit required id');
  if(missingNote){
    const s=open('missing-note.docx',p.bytes);
    try{
      const initial=s.ast(),state=s.state();
      assert.throws(()=>s.apply(replace),e=>{
        record.refused=e.message;
        return /Reference is missing its note id/u.test(e.message);
      });
      assert.strictEqual(s.ast(),initial);assert.deepEqual(s.state(),state);
    }finally{s.close()}
  }
  const settings=root==='settings'&&!row.containsTrack;
  const track={kind:'word.setTrackChanges',enabled:true};
  cycle(p,record,w=>settings?track:missingNote||row.insert?{kind:'word.insertParagraph',text:'South'}:replace,(w,after,bytes)=>{
    const word=after&&!settings?'South':'North';
    if(settings)assert.equal(w.trackChanges,after);
    if(after||!row.insert)assert.ok(w.blocks.some(b=>b.text?.includes(word)),tag+' missing '+word);
    const part=unzipSync(bytes)[p.path];
    const retained=fingerprint(part,p.path,after,missingNote||row.insert,row.containsTrack);
    assert.equal(retained,expected,tag+' altered XML');
    if(after){
      if(p.path===main||settings)assert.notEqual(sha(part),record.xml);
      const next=schema(part,p.path,family,expect,tag+' after');
      if(record.versionDifferences)assert.deepEqual(checkEdition(part,p.path,family,row),record.versionDifferences);
      assert.deepEqual(next.issues?.map(i=>i[0]),decl.issues?.map(i=>i[0]),tag);
    }
    return retained;
  });
  return record;
}
for(const family of ['strict','transitional']){
  if(suite!=='roots'){
    for(const row of casesFor(suite,family)){
      try{matrix.rows.push(processCase(family,row))}
      catch(e){mismatches.push([family,row.ids,row.label,e.message.slice(0,180),e.stack?.split('\n')[1]])}
    }
  }else{
    for(const [n,root] of names())for(const v of variants){
      try{matrix.rows.push(processRoot(family,n,root,v))}
      catch(e){mismatches.push([family,root,v,e.message,e.stack?.split('\n')[1]])}
    }
  }
}
assert.equal(sha(readSource(resolve(input))),matrix.source);
writeFileSync(prefix+(iso?'-iso':'-ecma')+'.json',JSON.stringify({...matrix,mismatches})+'\n');
console.log(suite,iso?'ISO':'ECMA',matrix.rows.length,'records',mismatches.length,'mismatches');
assert.ok(matrix.rows.length>0);
assert.equal(mismatches.length,0,JSON.stringify(mismatches.slice(0,3)));
if(!iso){
  const p=spawnSync(process.execPath,[process.argv[1],input,output,archives,suite,'iso'],{stdio:'inherit'});
  assert.equal(p.status,0);
  const peer=JSON.parse(readFileSync(prefix+'-iso.json'));
  assert.deepEqual(peer.rows.map(r=>[r.ids,r.package,r.xml]),matrix.rows.map(r=>[r.ids,r.package,r.xml]));
}
