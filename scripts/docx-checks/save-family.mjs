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
const checkFiles = documentCheck('docx', 'save-family');
import assert from 'node:assert/strict';
import {createHash,randomUUID} from 'node:crypto';
import {existsSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,writeFileSync} from 'node:fs';
import {basename,dirname,extname,join,relative,resolve} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createAgentWorkspace } from '../document-agent-fixture.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtures=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const root=realpathSync(mkdtempSync(join(out,'run-'))), base=join(root,'docs');
mkdirSync(base);
const hash=data=>createHash('sha256').update(data).digest('hex');
const report={build:buildId(),samples:{},saved:[],preflight:[],refusals:[]};
const dump=()=>writeFileSync(join(out,'save-family.json'),JSON.stringify(report,null,2)+'\n');
const kind={
  '.docx':['document','application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
  '.dotx':['template','application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml'],
  '.dotm':['macroTemplate','application/vnd.ms-word.template.macroEnabledTemplate.main+xml'],
};
const strict='docx-67-calibration-strict.docx',plain='docx-67-intake-transitional.docx',vml='docx-67-overlay-vml.docx',
  template='docx-41-identity.dotx',macroTemplate='docx-41-identity.dotm';
const store=(p,bytes)=>{mkdirSync(dirname(p),{recursive:true});writeFileSync(p,bytes);return readFileSync(p)};
function fixture(name){
  const data=readFileSync(join(fixtures,name));
  report.samples[name]=hash(data);
  // Only XML, relationships and static images. No VBA projects, embedded
  // payloads or external programs participate in the template identity case.
  for(const [part,bytes] of Object.entries(unzipSync(data))){
    assert.match(part,/\.(?:xml|rels|png|jpe?g)$/iu);
    if(/\.(?:xml|rels)$/iu.test(part))assert.doesNotMatch(strFromU8(bytes),/vbaProject|activeX|\/embeddings\//iu);
  }
  return store(join(root,'fixtures',name),data);
}
const content=(bytes,path)=>{
  const pack=unzipSync(bytes);
  const declaration=strFromU8(pack['[Content_Types].xml']).match(/<Override\b[^>]*>/gu)
    .find(item=>item.includes('PartName="/'+path+'"'));
  return declaration.match(/ContentType="([^"]+)"/u)[1];
};
const marker='Local test artifact 0616';
function inspect(path,extension,family,edited,role){
  const data=readFileSync(path),s=open(path,data),info=s.preview().wordPackage;
  const [identity,type]=kind[extension];
  assert.equal(info.identity,identity);
  assert.equal(info.expectedExtension,extension);
  assert.equal(info.schemaFamily,family);
  assert.equal(info.extensionMismatch,extname(path)!==extension);
  assert.equal(info.contentType,type);
  assert.equal(content(data,s.ast().mainPart.path),type);
  assert.equal(s.ast().word.blocks.some(p=>p.text===marker),edited);
  assert.deepEqual(s.save(),data);
  const links=s.ast().word.blocks.flatMap(p=>(p.runs??[]).filter(r=>r.href).map(r=>r.href));
  report.saved.push({role,path:relative(base,path),type,family,identity,edited,links,bytes:hash(data),renamed:info.extensionMismatch});
  s.close();
  dump();
  return links;
}
// Read the macro-enabled designation solely as content-type metadata from
// D056, which is verified to carry no macro stream. Never dispatch a macro.
{
  const name=join(base,'macro-template.dotm'),bytes=store(name,fixture(macroTemplate));
  assert.equal(report.samples[macroTemplate].slice(0,12),'523f7d8b353b');
  const s=open(name,bytes);
  const first=s.ast();
  s.apply({kind:'word.insertParagraph',text:marker});
  const after=s.ast();
  assert.ok(s.undo()); assert.equal(s.ast(),first); assert.deepEqual(s.serialize(),bytes);
  assert.ok(s.redo());assert.equal(s.ast(),after);
  const state=s.state();
  const blocked=await s.convertConformance('strict',()=>assert.fail('incompatible conversion published'));
  assert.equal(blocked.ready,false);
  const issue=blocked.issues.find(i=>i.reason==='macro');
  assert.equal(issue.detail,kind['.dotm'][1]);
  report.preflight.push({name:macroTemplate,ready:false,issue});
  assert.throws(()=>s.saveAs('invalid.dotx'),/Cannot save/);
  assert.equal(s.ast(),after);assert.deepEqual(s.state(),state);
  const next=join(base,'static-copy.dotm');
  const output=store(next,s.saveAs(next));
  assert.ok(Object.keys(unzipSync(output)).every(part=>!part.endsWith('.bin')));
  s.close();
  assert.deepEqual(readFileSync(name),bytes);
  inspect(name,'.dotm','transitional',false,'original');
  inspect(next,'.dotm','transitional',true,'copy');
}
const scope=createAgentWorkspace(root,base);
try{
  const tree=await scope.restart();
  const workspace=await tree.dispatch('workspace.add',{path:base,name:'Word family round trips'});
  const call=(action,args)=>tree.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
  const load=async path=>(await call('document.open',{path})).id;
  const preview=async (id,request={})=>(await call('document.preview',{id,...request})).content;
  const status=id=>call('document.status',{id});
  const close=id=>call('document.discard',{id});
  const checkpoint=async id=>{
    const {path,cursor,dirty,revision,version}=await status(id);
    return {path,cursor,dirty,revision,version,text:(await preview(id)).word.blocks.map(p=>p.text)};
  };
  const change=async id=>{
    await call('document.mode',{id,edit:true});
    const before=(await preview(id)).word.blocks.map(p=>p.text);
    await call('document.command',{id,command:{kind:'word.insertParagraph',text:marker}});
    const edited=(await preview(id)).word.blocks.map(p=>p.text);
    assert.ok(edited.includes(marker));
    await call('document.command',{id,direction:'undo'});
    assert.deepEqual((await preview(id)).word.blocks.map(p=>p.text),before);
    await call('document.command',{id,direction:'redo'});
    assert.deepEqual((await preview(id)).word.blocks.map(p=>p.text),edited);
  };
  const check=async (id,target,ready,reason)=>{
    const before=await checkpoint(id);
    const result=await preview(id,{view:'word-conformance-conversion',target});
    assert.equal(result.ready,ready);
    assert.equal(result.target,target);
    assert.equal(Object.hasOwn(result,'output'),false);
    const issue=result.issues.find(item=>item.reason===reason);
    if(reason)assert.ok(issue);
    assert.deepEqual(await checkpoint(id),before);
    report.preflight.push({name:basename(before.path),target,ready,issue,changes:result.changes.length});
    return result;
  };
  const save=async (id,path,request={})=>call('document.save',{id,path,revision:(await status(id)).revision,...request});
  const refuse=async (id,path,request,pattern)=>{
    const before=await checkpoint(id);
    assert.equal(existsSync(path),false);
    await assert.rejects(save(id,path,request),pattern);
    assert.equal(existsSync(path),false);
    assert.deepEqual(await checkpoint(id),before);
    report.refusals.push({name:basename(before.path),copy:request.copy??(request.password?'protected':'save-as'),target:basename(path),unchanged:true});
  };
  const strictCopy={copy:'word-conformance',conformance:'strict'};
  const asTransitional={copy:'word-conformance',conformance:'transitional'};
  const reviewed={copy:'word-reviewed'};

  // An edited file with a non-convertible legacy object can still be saved
  // to a new path without discarding the object or changing its family.
  {
    const path=join(base,'legacy.docx'),seed=store(path,fixture(vml));
    const id=await load(path);
    await change(id);
    const result=await check(id,'strict',false,'legacy-markup');
    assert.ok(result.issues.some(i=>i.part==='brief.xml'&&i.detail.includes('v:rect')));
    await refuse(id,join(base,'legacy-strict.docx'),strictCopy,/无法转换/u);
    const next=join(base,'kept.docx');
    await save(id,next);
    await close(id);
    assert.deepEqual(readFileSync(path),seed);
    inspect(path,'.docx','transitional',false,'non-representable source');
    inspect(next,'.docx','transitional',true,'non-representable saved in original family');
    assert.match(strFromU8(unzipSync(readFileSync(next))['brief.xml']),/<v:rect\b/u);
  }
  // Keep the literal relative URI. Reopen the source, output and their
  // respective local siblings with distinct bytes, without following a URL.
  {
    const relativeLink='./refs/calibration.docx#service';
    const pack=unzipSync(fixture(plain)),rel='_rels/brief.xml.rels';
    pack[rel]=strToU8(strFromU8(pack[rel]).replace('https://example.org/canal#service',relativeLink));
    const path=join(base,'renamed-document.dotx'),seed=store(path,zipSync(pack));
    const converted=join(base,'copies','converted.docx'),ordinary=join(base,'copies','saved.docx');
    const originalTarget=join(base,'refs','calibration.docx'),newTarget=join(base,'copies','refs','calibration.docx');
    store(originalTarget,fixture(strict));store(newTarget,fixture(plain));
    const id=await load(path);
    await change(id);
    const state=await checkpoint(id);
    await check(id,'transitional',false,'identity');
    await check(id,'strict',true);
    await refuse(id,join(base,'identity.docx'),asTransitional,/无法转换/u);
    await refuse(id,join(base,'stale.docx'),{...strictCopy,revision:state.revision-1},/已变更/u);
    await refuse(id,join(base,'wrong.dotx'),strictCopy,/实际类型.*\.docx/u);
    await save(id,converted,strictCopy);
    assert.deepEqual(await checkpoint(id),state);
    await save(id,ordinary);
    assert.equal((await status(id)).path,ordinary);
    await close(id);
    assert.deepEqual(readFileSync(path),seed);
    for(const [p,family,edited,role,expected] of [[path,'transitional',false,'renamed document',originalTarget],
        [ordinary,'transitional',true,'save as',newTarget],[converted,'strict',true,'explicit conversion',newTarget]]){
      assert.ok(inspect(p,'.docx',family,edited,role).includes(relativeLink));
      const link=resolve(dirname(p),relativeLink.split('#')[0]);
      assert.equal(link,expected);
      const reopened=await load(link);
      assert.equal((await preview(reopened)).wordPackage.schemaFamily,link===originalTarget?'strict':'transitional');
      await close(reopened);
      assert.deepEqual(unzipSync(readFileSync(p))['media/calibration.png'],pack['media/calibration.png']);
    }
    inspect(originalTarget,'.docx','strict',false,'relative target of original');
    inspect(newTarget,'.docx','transitional',false,'relative target of copy');
    const reopened=await load(converted);
    await check(reopened,'transitional',true);
    const reverse=join(base,'copies','reverse.docx');
    await save(reopened,reverse,asTransitional);
    await close(reopened);
    inspect(reverse,'.docx','transitional',true,'reverse conversion');
  }
  // The original filename lies. Both review copies and Save As must respect
  // the template ContentType, even though the presented extension is docx.
  {
    const path=join(base,'renamed-template.docx'),seed=store(path,fixture(template));
    const id=await load(path);
    await change(id);
    const state=await checkpoint(id);
    await refuse(id,join(base,'bad-review.docx'),reviewed,/实际类型.*\.dotx/u);
    await refuse(id,join(base,'bad-save-as.docx'),{},/实际类型.*\.dotx/u);
    const password=randomUUID();
    await refuse(id,join(base,'wrong-protected.docx'),{password},/实际类型.*\.dotx/u);
    const protectedPath=join(base,'protected.dotx');
    await save(id,protectedPath,{password});
    assert.deepEqual(await checkpoint(id),state);
    const encrypted=readFileSync(protectedPath);
    assert.equal(encrypted.subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
    await assert.rejects(load(protectedPath),{code:'office-password-required'});
    const reopened=(await call('document.open',{path:protectedPath,password})).id;
    const viewed=await preview(reopened);
    assert.equal(viewed.wordPackage.identity,'template');
    assert.equal(viewed.wordPackage.contentType,kind['.dotx'][1]);
    assert.equal(viewed.wordPackage.extensionMismatch,false);
    assert.ok(viewed.word.blocks.some(p=>p.text===marker));
    report.protected={suffix:'.dotx',type:viewed.wordPackage.contentType,bytes:hash(encrypted),passwordRequired:true,reopened:true};
    await close(reopened);
    const review=join(base,'review.dotx'),saved=join(base,'saved.dotx');
    await save(id,review,reviewed);
    assert.deepEqual(await checkpoint(id),state);
    await save(id,saved);
    assert.equal((await status(id)).path,saved);
    await call('document.command',{id,command:{kind:'word.insertParagraph',text:'Second save'}});
    const previous=readFileSync(saved);
    await save(id,saved);
    const backup=join(base,'previous.dotx');
    const version=(await preview(id,{view:'word-file-versions'})).backup.version;
    await save(id,backup,{copy:'word-backup',version});
    assert.deepEqual(readFileSync(backup),previous);
    await close(id);
    assert.deepEqual(readFileSync(path),seed);
    inspect(path,'.dotx','transitional',false,'renamed template');
    inspect(saved,'.dotx','transitional',true,'corrected template');
    inspect(review,'.dotx','transitional',true,'reviewed copy');
    inspect(backup,'.dotx','transitional',true,'backup');
  }
  // Confirm replacement of a disposable mislabeled occupied destination.
  // Its pre-existing bytes are a template, the replacement is a document.
  {
    const source=join(base,'source.docx'),occupied=join(base,'occupied.docx');
    const seed=store(source,fixture(plain)),displaced=store(occupied,fixture(template));
    const id=await load(source);
    await change(id);
    const expected=await save(id,occupied,{checkWordTarget:true});
    assert.equal(expected.path,occupied);
    await save(id,occupied,{replaceWordTarget:expected});
    const snapshot=(await preview(id,{view:'word-file-versions'})).backup;
    const recovery={copy:'word-backup',version:snapshot.version};
    await refuse(id,join(base,'wrong-recovery.docx'),recovery,/实际类型.*\.dotx/u);
    const backup=join(base,'displaced.dotx'),before=await checkpoint(id);
    await save(id,backup,recovery);
    assert.deepEqual(await checkpoint(id),before);
    assert.deepEqual(readFileSync(backup),displaced);
    assert.deepEqual(readFileSync(source),seed);
    await close(id);
    inspect(backup,'.dotx','transitional',false,'prior template recovered under correct extension');
    inspect(occupied,'.docx','transitional',true,'replacement document');
  }
} finally { await scope.close(); }
assert.equal(buildId(),report.build);
for (const [name,digest] of Object.entries(report.samples)) assert.equal(hash(readFileSync(join(fixtures,name))),digest);
report.complete=true;
dump();
console.log('SV-06 OK',report.saved.length,'files checked,',report.refusals.length,'guarded failures');
