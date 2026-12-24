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
const checkFiles = documentCheck('docx', 'package-integrity');
import assert from 'node:assert/strict';
import { test, after } from 'node:test';
import { createHash, X509Certificate } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { createAgentWorkspace } from '../document-agent-fixture.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readDocxPackageView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/packageView.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const root = checkFiles.root;
const folder = join(root, '__echoink_document_fixtures__', 'docx');
const output = checkFiles.output;
mkdirSync(output,{recursive:true});
const base='docx-41-package-ledger.docx', aliases='docx-41-uri-ledger.docx', signed='docx-41-signed-ledger.docx';
const chart='docx-45-pressure-trends-during-drawdown.docx', ledger='docx-36-north-weir-package-ledger.docx';
const frames='docx-48-frameset-register.docx', master='docx-48-master-register.docx';
const types='[Content_Types].xml', rootLinks='_rels/.rels', body='word/document.xml', bodyLinks='word/_rels/document.xml.rels';
const image='word/media/image1.png', chartPart='word/charts/inspection-pressure.xml';
const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const wordMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const add={kind:'word.insertParagraph',text:'Package validation receipt.'};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const evidence={tree:buildId(),samples:{},variants:{},rejections:[],outputs:{},references:{}};
after(()=>writeFileSync(join(output,'package-evidence.json'),JSON.stringify(evidence,null,2)));
function fixture(name) {
  const bytes=readFileSync(join(folder,name));
  evidence.samples[name]=hash(bytes);
  return bytes;
}
const load=name=>open(name,fixture(name));
const text=(parts,path)=>Buffer.from(parts[path]).toString('utf8');
function replace(parts,path,before,after) {
  const input=text(parts,path), changed=input.replace(before,after);
  assert.notEqual(changed,input,'No match in '+path);
  parts[path]=Buffer.from(changed);
}
function variant(name,label,mutate) {
  const parts=unzipSync(fixture(name));
  mutate(parts);
  const bytes=Buffer.from(zipSync(parts,{mtime:new Date(2020,0,1)}));
  evidence.variants[label]={from:name,hash:hash(bytes)};
  writeFileSync(join(output,label+'.docx'),bytes);
  return bytes;
}
function rejects(label,action,pattern) {
  assert.throws(action,error=>{
    assert.match(error.message,pattern,label);
    evidence.rejections.push({label,reason:error.message});
    return true;
  });
}
function revise(session,command=add) {
  const before=session.ast();
  assert.ok(session.apply(command).changed);
  const after=session.ast();
  assert.ok(session.undo() && session.ast()===before);
  assert.ok(session.redo() && session.ast()===after);
}
function cold(session,name) {
  const bytes=session.save();
  const path=join(output,name);
  writeFileSync(path,bytes);
  const state=session.ast().container;
  session.close();
  const reopened=open(name,readFileSync(path));
  const after=reopened.ast().container;
  assert.deepEqual(after.relationshipSets,state.relationshipSets);
  assert.deepEqual(after.parts.map(p=>[p.path,p.contentType]).sort(),state.parts.map(p=>[p.path,p.contentType]).sort());
  assert.deepEqual(after.missingTargets,state.missingTargets);
  evidence.outputs[name]={hash:hash(bytes),parts:after.parts.length,contentType:after.contentType};
  return reopened;
}
const link=(session,source,id)=>session.ast().container.relationshipSets.find(s=>s.sourcePart===source)?.relationships.find(l=>l.id===id);
const typeAt=(session,path)=>session.ast().container.parts.find(p=>p.path===path)?.contentType;
const refs=(session,id)=>session.read({scope:'package',id}).word.part.references?.items ?? [];
test('PK-02 require exactly one internal officeDocument relationship with a Word main content type',()=>{
  const main=/<Relationship Id="rId1" Type="[^"]+\/officeDocument" Target="word\/document.xml"\/>/u;
  for(const [label,path,find,change,pattern] of [
    ['no-main',rootLinks,main,'',/officeDocument relationship is missing/u],
    ['two-main',rootLinks,main,tag=>tag+tag.replace('rId1','rOther'),/multiple officeDocument/u],
    ['external-main',rootLinks,main,tag=>tag.replace('/>',' TargetMode="External"/>'),/must be internal/u],
    ['wrong-main',types,wordMime+'document.main+xml','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',/main part/u],
  ]) {
    const bytes=variant(base,label,p=>replace(p,path,find,change));
    rejects(label,()=>open(base,bytes),pattern);
    rejects(label+' compile',()=>compileDocxArchive(load(base).ast(),readOoxmlArchive(bytes)),pattern);
  }
});
async function withWorkspace(check) {
  const directory=mkdtempSync(join(output,'save-')), project=join(directory,'documents');
  const scope=createAgentWorkspace(directory,project);
  try {
    const runtime=await scope.restart();
    const ws=await runtime.dispatch('workspace.add',{path:project,name:'Word package save tests'});
    const call=(action,args)=>runtime.dispatch(action,{workspace:ws.id,homeWorkspace:ws.id,...args});
    await check(call,project,runtime);
  } finally {
    await scope.close();
  }
}
test('PK-02 preserve the actual Word identity across AST edits, Save As preflight, publication and reopen',()=>withWorkspace(async(call,project)=>{
    for(const [extension,identity,contentType] of [
      ['docx','document',wordMime+'document.main+xml'],
      ['dotx','template',wordMime+'template.main+xml'],
      ['docm','macroDocument','application/vnd.ms-word.document.macroEnabled.main+xml'],
      ['dotm','macroTemplate','application/vnd.ms-word.template.macroEnabledTemplate.main+xml'],
    ]) {
      const name=extension==='docx'?base:'docx-41-identity.'+extension;
      const falseSuffix=extension==='docx'?'docm':'docx', mislabeled='renamed-'+extension+'.'+falseSuffix;
      const bytes=fixture(name), s=open(mislabeled,bytes);
      const pkg=s.preview().wordPackage;
      assert.deepEqual([pkg.extensionMismatch,pkg.identity,pkg.expectedExtension,pkg.contentType],[true,identity,'.'+extension,contentType]);
      revise(s);
      rejects(mislabeled,()=>s.saveAs(mislabeled),/Cannot save Word session/u);
      assert.ok(s.state().dirty);
      const correct='native.'+extension;
      assert.equal(open(correct,s.saveAs(correct)).preview().wordPackage.extensionMismatch,false);
      s.close();
      const path=join(project,mislabeled), wrong=join(project,'wrong-'+mislabeled), right=join(project,'saved.'+extension);
      writeFileSync(path,bytes);
      const {id}=await call('document.open',{path});
      await call('document.mode',{id,edit:true});
      const {revision}=await call('document.status',{id});
      await call('document.command',{id,revision,command:add});
      for(const args of [{path:wrong,checkWordTarget:true},{path:wrong},{}]) {
        await assert.rejects(call('document.save',{id,...args}),new RegExp('实际类型.*'+extension));
      }
      assert.equal(existsSync(wrong),false);
      assert.ok(readFileSync(path).equals(bytes));
      assert.equal(await call('document.save',{id,path:right,checkWordTarget:true}),null);
      await call('document.save',{id,path:right});
      const saved=readFileSync(right), reopened=open(right,saved);
      assert.equal(reopened.preview().wordPackage.extensionMismatch,false);
      assert.equal(reopened.ast().container.contentType,contentType);
      assert.ok(reopened.ast().word.blocks.some(p=>p.text===add.text));
      assert.ok(readFileSync(path).equals(bytes));
      evidence.outputs['saved.'+extension]={hash:hash(saved),identity,contentType,from:mislabeled};
      reopened.close();
    }
}));

test('PK-04 normalize ASCII case and escaped segments before URI comparison, independent of fragments and external targets',()=>{
  const same=load(aliases);
  assert.equal(same.ast().container.documentPart,body);
  assert.equal(same.ast().container.missingTargets.length,0);
  assert.equal(link(same,'','rId1').target,'WORD/DOCUMENT.XML');
  assert.equal(link(same,body,'legacyExternal').diagnostic,'invalid-external-uri');
  same.close();
  const escaped=variant(base,'escaped',p=>{
    replace(p,rootLinks,'word/document.xml','WorD/%64ocument.XML');
    replace(p,bodyLinks,'</Relationships>','<Relationship Id="rSame" Type="urn:archive" Target="../docProps/%63ore.xml#receipt"/>'+
      '<Relationship Id="rOutside" Type="urn:archive" TargetMode="External" Target="../docProps/%63ore.xml#receipt"/></Relationships>');
    p['_RELS/.RELS']=p[rootLinks];
    delete p[rootLinks];
  });
  const session=open(base,escaped);
  revise(session);
  const saved=cold(session,'escaped-reopened.docx');
  assert.equal(typeAt(saved,'_RELS/.RELS'),'application/vnd.openxmlformats-package.relationships+xml');
  assert.equal(link(saved,'','rId1').resolvedTarget,body);
  assert.equal(link(saved,body,'rSame').resolvedTarget,'docProps/core.xml#receipt');
  assert.equal(link(saved,body,'rSame').fragment,'receipt');
  assert.equal(link(saved,body,'rOutside').resolvedTarget,'../docProps/%63ore.xml#receipt');
  assert.deepEqual(saved.ast().container.missingTargets,[]);
  saved.close();
  for(const [label,other] of [['case-twin','WORD/DOCUMENT.XML'],['escape-twin','word/%64ocument.xml']]) {
    const data=variant(base,label,p=>{p[other]=p[body]});
    rejects(label,()=>open(base,data),/Duplicate OPC part/u);
  }
  for(const [label,target] of [['up','../../../outside.xml'],['slash','media%2fimage1.png'],['bad','media/%ZZ.png'],
    ['dot','%2e%2E/image.png'],['scheme','https://example.invalid/a'],['rels','_rels/document.xml.rels']]) {
    const data=variant(base,label,p=>replace(p,bodyLinks,'media/image1.png',target));
    rejects(label,()=>open(base,data),/relationship target/iu);
  }
});

test('PK-06 consolidate equivalent plain defaults only on a committed edit',()=>{
  const repeated=variant(base,'repeated-defaults',p=>replace(p,types,'</Types>',
    '<!-- keep --><Default Extension="PNG" ContentType="image/png"/>'+
    '<Default ContentType="image/png" Extension="png"/></Types>'));
  const doc=open(base,repeated);
  const zero=doc.ast(),first=zero.word.blocks.find(p=>p.type==='paragraph'&&p.text);
  assert.deepEqual(doc.save(),repeated);
  const edit={kind:'word.editTextSelection',paragraphId:first.id,startOffset:0,endOffset:0,text:'Q'};
  assert.equal(doc.apply({...edit,text:''}).changed,false);
  assert.equal(doc.ast(),zero);
  assert.throws(()=>doc.apply({kind:'document.batch',commands:[edit,{...edit,paragraphId:'absent'}]}),/batch command 2/u);
  assert.equal(doc.ast(),zero);
  assert.deepEqual(doc.save(),repeated);
  const result=doc.apply(edit);
  assert.deepEqual([...result.changedParts].sort(),[types,body].sort());
  assert.deepEqual(doc.preview().wordPackage.contentTypeDiagnostics,[]);
  assert.ok(doc.undo());
  assert.equal(doc.ast(),zero);
  assert.deepEqual(doc.save(),repeated);
  assert.ok(doc.redo());
  const saved=doc.save(),pack=unzipSync(saved),original=unzipSync(repeated);
  assert.match(text(pack,types),/<!-- keep -->/u);
  for(const path of Object.keys(original))if(![types,body].includes(path))assert.deepEqual(pack[path],original[path]);
  const reopened=cold(doc,'unique-defaults.docx');
  assert.deepEqual(reopened.preview().wordPackage.contentTypeDiagnostics,[]);
  assert.equal(typeAt(reopened,image),'image/png');
  assert.equal(reopened.ast().word.blocks.find(p=>p.id===first.id).text,'Q'+first.text);
  assert.deepEqual(reopened.save(),saved);
  reopened.close();
  const extended=variant(base,'extended-defaults',p=>replace(p,types,'</Types>',
    '<Default Extension="PNG" ContentType="image/png"/>'+
    '<Default Extension="png" ContentType="image/png" xmlns:t="urn:local" t:note="keep"/></Types>'));
  const guarded=open(base,extended);
  revise(guarded);
  assert.deepEqual(unzipSync(guarded.save())[types],unzipSync(extended)[types]);
  guarded.close();
});

test('PK-06 reconcile logical Default and Override mappings, diagnose and freeze unregistered resources',()=>{
  const declaration=type=>'<Default Extension="PNG" ContentType="'+type+'"/></Types>';
  const override=type=>'<Override PartName="/WORD/%64ocument.XML" ContentType="'+type+'"/></Types>';
  const repeated=variant(base,'equivalent-default',p=>replace(p,types,'</Types>',declaration('image/png')));
  const doc=open(base,repeated);
  assert.deepEqual(doc.preview().wordPackage.contentTypeDiagnostics,[{code:'duplicate-default',extension:'png',contentType:'image/png'}]);
  assert.equal(typeAt(doc,image),'image/png');
  doc.close();
  for(const [label,token,patch,reason] of [
    ['conflicting-default','</Types>',declaration('image/jpeg'),/Duplicate OPC Default/u],
    ['duplicate-override','</Types>',override(wordMime+'document.main+xml'),/Duplicate OPC Override/u],
    ['conflicting-override','</Types>',override('application/xml'),/Duplicate OPC Override/u],
    ['rels-mime','application/vnd.openxmlformats-package.relationships+xml','text/plain',/relationship content type/u],
    ['main-mime',/<Override PartName="\/word\/document.xml"[^>]*\/>/u,'',/main part/u],
  ]) {
    const bytes=variant(base,label,p=>replace(p,types,token,patch));
    rejects(label,()=>open(base,bytes),reason);
  }
  const unknown=variant(base,'no-png-type',p=>replace(p,types,/<Default Extension="png"[^>]*\/>/u,''));
  const unregistered=open(base,unknown);
  assert.deepEqual(unregistered.preview().wordPackage.contentTypeDiagnostics,[{code:'missing-content-type',part:image}]);
  const [warning]=refs(unregistered,image);
  assert.equal(warning.kind,'missing-content-type');
  assert.equal(warning.introduced,false);
  assert.equal(warning.retainedDigest,hash(unregistered.readPart(image)));
  const altered=readOoxmlArchive(unknown);
  altered.set(image,Buffer.from('changed'));
  rejects('altered untyped resource',()=>compileDocxArchive(unregistered.ast(),altered),/missing-content-type/u);
  rejects('lost existing type',()=>compileDocxArchive(load(base).ast(),readOoxmlArchive(unknown)),/content type differs/u);
  revise(unregistered);
  const retained=cold(unregistered,'retained-unregistered.docx');
  assert.equal(hash(retained.readPart(image)),warning.retainedDigest);
  retained.close();

  const renamed='word/media/Seal.PnG';
  const bytes=variant(base,'renamed-image',p=>{
    p[renamed]=p[image];
    delete p[image];
    replace(p,bodyLinks,'media/image1.png','media/Seal.PnG');
    replace(p,types,'ContentType="image/png"','ContentType="application/octet-stream"');
    replace(p,types,'</Types>','<Override PartName="/WORD/MEDIA/%53eal.png" ContentType="image/png"/></Types>');
  });
  const phase=open(base,bytes);
  assert.equal(typeAt(phase,renamed),'image/png');
  assert.equal(link(phase,body,'rId9').resolvedTarget,renamed);
  revise(phase,{kind:'word.setCustomProperty',name:'Inspection',valueType:'i4',value:41});
  const added=cold(phase,'added-custom.docx');
  const custom=added.ast().container.propertyParts.custom;
  assert.equal(typeAt(added,custom),'application/vnd.openxmlformats-officedocument.custom-properties+xml');
  assert.equal(added.ast().container.properties.custom[0].value,41);
  revise(added,{kind:'word.deleteDrawing',drawingId:'1'});
  const deleted=cold(added,'last-image-removed.docx');
  assert.equal(typeAt(deleted,renamed),undefined);
  assert.equal(link(deleted,body,'rId9'),undefined);
  assert.equal(deleted.ast().container.parts.some(p=>p.contentType==='image/png'),false);
  assert.ok(!deleted.readPart(types).toString().includes('%53eal.png'));
  const paragraphId=deleted.ast().word.blocks.find(p=>p.type==='paragraph').id;
  revise(deleted,{kind:'word.insertImage',paragraphId,offset:0,width:25,height:26,fileName:'New.png',
    mimeType:'image/png',base64:Buffer.from(unzipSync(bytes)[renamed]).toString('base64')});
  const created=cold(deleted,'new-image.docx');
  assert.equal(created.ast().container.contentTypes.defaults.png,'application/octet-stream');
  assert.equal(typeAt(created,'word/media/New.png'),'image/png');
  created.close();
});

test('PK-07 isolate root, body, header, image metadata and embedded chart relationship sources',()=>{
  const header='word/stories/header1.xml', headerLinks='word/stories/_rels/header1.xml.rels';
  const headerImage='word/stories/media/image1.png', imageLinks='word/stories/media/_rels/image1.png.rels';
  const rel=(type,target)=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rId9" Type="'+type+'" Target="'+target+'"/></Relationships>';
  const bytes=variant(base,'scoped-images',p=>{
    const xml=text(p,body);
    const root=xml.match(/<w:document\b[^>]+>/u)[0].replace('<w:document','<w:hdr');
    const picture=xml.match(/<w:drawing>[\s\S]*?<\/w:drawing>/u)[0].replace('<wp:docPr id="1"','<wp:docPr id="98"');
    p[headerImage]=fixture('docx-72-berth-route.png');
    p[header]=Buffer.from(root+'<w:p><w:r>'+picture+'</w:r></w:p></w:hdr>');
    p[headerLinks]=Buffer.from(rel(office+'image','media/image1.png'));
    p[imageLinks]=Buffer.from(rel('urn:fixture:inspection','../../settings.xml'));
    replace(p,rootLinks,'Id="rId1"','Id="rId9"');
    replace(p,bodyLinks,'</Relationships>','<Relationship Id="rHead" Type="'+office+'header" Target="stories/header1.xml"/></Relationships>');
    replace(p,body,/<w:sectPr\b[^>]*>/u,'$&<w:headerReference w:type="default" r:id="rHead"/>');
    replace(p,types,'</Types>','<Override PartName="/'+header+'" ContentType="'+wordMime+'header+xml"/></Types>');
  });
  const s=open(base,bytes);
  assert.equal(link(s,'','rId9').resolvedTarget,body);
  assert.equal(link(s,body,'rId9').resolvedTarget,image);
  assert.equal(link(s,header,'rId9').resolvedTarget,headerImage);
  assert.equal(link(s,headerImage,'rId9').resolvedTarget,'word/settings.xml');
  assert.notEqual(hash(s.readPart(image)),hash(s.readPart(headerImage)));
  const retained=[header,headerImage,headerLinks,imageLinks,rootLinks].map(path=>[path,hash(s.readPart(path))]);
  revise(s,{kind:'word.deleteDrawing',drawingId:'1'});
  assert.equal(link(s,body,'rId9'),undefined);
  const paragraph=s.ast().word.blocks.find(p=>p.type==='paragraph');
  revise(s,{kind:'word.insertImage',paragraphId:paragraph.id,offset:0,width:21,height:22,
    fileName:'restored.png',mimeType:'image/png',base64:Buffer.from(unzipSync(bytes)[image]).toString('base64')});
  const restored=cold(s,'scoped-restored.docx');
  for(const [part,expected] of retained)assert.equal(hash(restored.readPart(part)),expected,part);
  assert.equal(restored.ast().container.relationshipSets.find(set=>set.sourcePart===body).relationships.filter(r=>r.type===office+'image').length,1);
  restored.close();
  const chartBytes=variant(chart,'same-chart-id',p=>{
    replace(p,rootLinks,'Id="office"','Id="rId1"');
    replace(p,bodyLinks,'Id="inspection"','Id="rId1"');
    replace(p,body,'r:id="inspection"','r:id="rId1"');
  });
  const c=open(chart,chartBytes);
  revise(c);
  const result=cold(c,'same-chart-id-saved.docx');
  for(const [source,type,target] of [['','officeDocument',body],[body,'chart',chartPart],[chartPart,'package','word/embeddings/Microsoft_Excel_Sheet1.xlsx']]) {
    const value=link(result,source,'rId1');
    assert.equal(value.type,office+type);
    assert.equal(value.resolvedTarget,target);
    assert.ok(result.readPart(target).length);
  }
  for(const {relationshipPart} of result.ast().container.relationshipSets){
    const parts=unzipSync(chartBytes);
    replace(parts,relationshipPart,'</Relationships>','<Relationship Id="rId1" Type="urn:extra" Target="x.xml"/></Relationships>');
    rejects('same source '+relationshipPart,()=>open(chart,Buffer.from(zipSync(parts))),/Duplicate relationship Id rId1/u);
  }
  result.close();
});

test('PK-08 distinguish pre-existing omissions and introduced breaks at each relationship source',()=>{
  const ledgerLinks='manuscript/pages/_rels/field-ledger.xml.rels';
  const frameLinks='word/_rels/webSettings.xml.rels';
  for(const [name,part,owner,relPath,id,kind] of [
    [ledger,ledgerLinks,'manuscript/pages/field-ledger.xml',ledgerLinks,'rSlip','missing-target'],
    [frames,'word/webSettings.xml','word/webSettings.xml',frameLinks,'rFrameArchiveMissing','missing-relationship'],
    [master,body,body,bodyLinks,'rUnlistedChapter','missing-relationship'],
  ]) {
    const s=load(name);
    const [issue,...other]=refs(s,part);
    assert.equal(other.length,0);
    assert.deepEqual([issue.part,issue.kind,issue.id,issue.sourcePart,issue.relationshipPart,issue.introduced],
      [part,kind,id,owner,relPath,false]);
    assert.deepEqual(issue.recovery,['retain-source','restore-from-original']);
    const data=variant(name,'extra-break-'+id,p=>{
      if(name===ledger) replace(p,relPath,'</Relationships>','<Relationship Id="rNew" Type="urn:probe" Target="../missing.xml"/></Relationships>');
      else replace(p,relPath,name===frames?'/frame"':'/subDocument"','/image"');
    });
    const candidate=open(name,data), source=s.ast();
    // Supply the actual import baseline to the candidate AST, without
    // publishing the broken state to the real session.
    const report=readDocxPackageView({...candidate.ast(),sourceReferenceProblems:source.sourceReferenceProblems,
      sourceMissingTargets:source.sourceMissingTargets},part,0,32).part.references.items;
    assert.equal(report.length,2);
    assert.deepEqual(report.find(r=>!r.introduced),issue);
    const introduced=report.find(r=>r.introduced);
    assert.equal(introduced.kind,name===ledger?'missing-target':name===frames?'invalid-frame-relationship':'invalid-subDocument-relationship');
    assert.deepEqual(introduced.recovery,['undo','repair-before-save']);
    evidence.references[name]={retained:issue,blocked:introduced};
    const problem=name===ledger?/rNew.*missing.xml/u:name===frames?/invalid-frame-relationship.*rFrameLog/u:/invalid-subDocument-relationship.*rGateChapter/u;
    rejects('second break '+id,()=>compileDocxArchive(source,readOoxmlArchive(data)),problem);
    assert.ok(s.ast()===source && !s.state().dirty);
    candidate.close();
    revise(s);
    const repaired=cold(s,'retained-'+name);
    assert.deepEqual(refs(repaired,part),[issue]);
    repaired.close();
  }
  for(const [name,wrong,reason] of [[base,'image',/invalid-image-relationship/u],[chart,'chart',/invalid-chart-relationship/u]]) {
    const bytes=variant(name,'wrong-'+wrong,p=>replace(p,bodyLinks,office+wrong+'"','urn:unrelated/'+wrong+'"'));
    rejects('foreign '+wrong,()=>compileDocxArchive(load(name).ast(),readOoxmlArchive(bytes)),reason);
  }
});

test('PK-16 verify coverage, reject tampering and allow full compilation only after explicit reversible removal',()=>{
  const data=fixture(signed), s=open(signed,data), original=s.ast(), seal=original.container.signatureInspection;
  const [signature]=seal.signatures;
  assert.deepEqual(seal.origins,['_xmlsignatures/origin.sigs']);
  assert.equal(signature.status,'integrity-valid');
  assert.equal(signature.certificates[0].validation,'untrusted');
  assert.equal(signature.certificates[0].fingerprint,new X509Certificate(s.readPart('_xmlsignatures/cert.cer')).fingerprint256);
  assert.deepEqual(signature.coverage.map(c=>[c.part,c.status]),[[body,'match'],[bodyLinks,'match']]);
  assert.deepEqual(signature.coverage[1].selectedIds,['rId3']);
  assert.deepEqual(signature.coverage[1].selectedTypes,[office+'image']);
  rejects('edit signed',()=>s.apply(add),/digitally signed/u);
  assert.equal(s.undo(),false);
  assert.ok(s.ast()===original && data.equals(s.serialize()));
  rejects('full signed',()=>compileDocxArchive(original,readOoxmlArchive(data),'full'),/Remove digital signatures/u);
  for(const [label,path,from,to,expected] of [
    ['body',body,'measured depth 42','measured depth 43',['mismatch','match']],
    ['relationship',bodyLinks,'Target="styles.xml"','Target="stylesWithEffects.xml"',['match','mismatch']],
  ]) {
    const bytes=variant(signed,'tamper-'+label,p=>replace(p,path,from,to));
    const damaged=open(signed,bytes);
    const [inspection]=damaged.ast().container.signatureInspection.signatures;
    assert.equal(inspection.status,'invalid');
    assert.deepEqual(inspection.coverage.map(c=>c.status),expected);
    rejects('emit tampered '+label,()=>compileDocxArchive(original,readOoxmlArchive(bytes)),/coverage or integrity/u);
    damaged.close();
  }
  revise(s,{kind:'document.removeDigitalSignatures'});
  assert.ok(s.undo());
  assert.deepEqual(s.ast().container.signatureInspection,seal);
  assert.ok(data.equals(s.serialize()));
  assert.ok(s.redo());
  revise(s);
  const full=compileDocxArchive(s.ast(),readOoxmlArchive(data),'full');
  const incremental=cold(s,'unsigned-incremental.docx');
  const fullName='unsigned-full.docx';
  writeFileSync(join(output,fullName),full);
  evidence.outputs[fullName]={hash:hash(full)};
  for(const result of [incremental,open(fullName,full)]) {
    assert.deepEqual(result.ast().container.signatureInspection,{origins:[],signatures:[]});
    assert.equal(result.ast().container.parts.some(p=>p.path.startsWith('_xmlsignatures/')),false);
    assert.doesNotMatch(result.readPart(rootLinks).toString(),/digital-signature/u);
    assert.doesNotMatch(result.readPart(types).toString(),/digital-signature/u);
    assert.ok(result.ast().word.blocks.some(p=>p.text===add.text));
    result.close();
  }
});

test('PK-14 preserve typed custom properties independently of extended statistics, vectors and thumbnail semantics',()=>{
  const properties='ledger/production.xml', thumbnail='ledger/preflight.png', registry='ledger/register.xml';
  const bytes=variant(ledger,'typed-properties',parts=>{
    const app=text(unzipSync(fixture(base)),'docProps/app.xml');
    const vector=app.match(/<HeadingPairs>[\s\S]*?<\/TitlesOfParts>/u)[0];
    replace(parts,properties,'<Properties ','<Properties xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" ');
    replace(parts,properties,'</Properties>',vector+'</Properties>');
  });
  const s=open(ledger,bytes), custom=s.ast().container.properties.custom;
  const originalThumb=hash(s.readPart(thumbnail)), originalStats=hash(s.readPart(properties));
  const before=s.ast();
  rejects('typed i4',()=>s.apply({kind:'word.setCustomProperty',name:'Gate',valueType:'i4',value:'seven'}),/属性值/u);
  assert.ok(s.ast()===before);
  revise(s,{kind:'word.setCustomProperty',name:'Gate',valueType:'i4',value:7});
  const saved=cold(s,'typed-properties-saved.docx');
  const result=saved.ast().container;
  assert.deepEqual(result.properties.custom,custom.map(p=>p.name==='Gate'?{...p,value:7}:p));
  assert.deepEqual(result.properties.custom.map(p=>[p.propertyId,p.valueType,p.value]),[
    [2,'lpwstr','NW-04 Gate Datum'],[3,'i4',7],[4,'bool',true],[5,'filetime','2025-01-22T09:30:00Z']]);
  assert.equal(result.propertyParts.custom,registry);
  assert.equal(result.propertyParts.extended,properties);
  assert.deepEqual([result.properties.extended.Words,result.properties.extended.Pages,result.properties.extended.ScaleCrop],[47,1,false]);
  assert.equal(hash(saved.readPart(properties)),originalStats);
  const vectors=[...saved.readPart(properties).toString().matchAll(/<vt:vector size="(\d+)" baseType="([^"]+)">([\s\S]*?)<\/vt:vector>/gu)];
  assert.deepEqual(vectors.map(([,size,type,content])=>[+size,type,content.split('<vt:'+type).length-1]),
    [[2,'variant',2],[1,'lpstr',1]]);
  assert.deepEqual(result.specialParts.thumbnails,[thumbnail]);
  assert.equal(link(saved,'','rThumbnail').resolvedTarget,thumbnail);
  assert.equal(typeAt(saved,thumbnail),'image/png');
  assert.equal(hash(saved.readPart(thumbnail)),originalThumb);
  assert.equal(saved.readPart(thumbnail).subarray(0,8).toString('hex'),'89504e470d0a1a0a');
  evidence.properties={typed:result.properties.custom.map(({name,propertyId,valueType})=>({name,propertyId,valueType})),
    thumbnail,originalThumb,properties,originalStats,vectorSizes:vectors.map(m=>+m[1])};
  saved.close();
});

test('PK-17 preserve vendor, opaque, orphan and invalid parts, pruning only private targets',()=>{
  const damaged='docx-48-damaged-import.docx', legacy='docx-54-legacy-removal.docx', shared='docx-23-valve-marker-pictures.docx';
  const binary='ledger/scan-index.bin', invalid='word/import/a48-damaged-receipt.xml', embedded='word/embeddings/archive-report.bin';
  const custom='ledger/register.xml', oldLink='manuscript/pages/_rels/field-ledger.xml.rels';
  evidence.preserved=[];
  for(const [name,paths] of [[ledger,[binary,custom,oldLink]],[damaged,[invalid,bodyLinks]],[legacy,[embedded,image,bodyLinks]]]) {
    const s=load(name), original=paths.map(path=>[path,hash(s.readPart(path))]);
    if(name===ledger) {
      const links=s.ast().container.relationshipSets.flatMap(set=>set.relationships);
      assert.ok(!links.some(l=>l.resolvedTarget===binary));
      assert.ok(links.some(l=>l.type==='urn:river-works:ledger:register-link' && l.resolvedTarget===custom+'#reviewed'));
      assert.equal(s.read({scope:'package',id:binary}).word.part.representation,'opaque-part');
    }
    if(name===damaged) assert.equal(s.ast().word.blocks.find(b=>b.type==='alt-chunk').recovery.state,'source-retained');
    revise(s);
    const again=cold(s,'retention-'+name);
    for(const [path,digest] of original) assert.equal(hash(again.readPart(path)),digest);
    evidence.preserved.push({name,original});
    if(name!==legacy) {again.close();continue}
    const target=again.ast().word.blocks.find(b=>b.drawingKind==='embedded-object');
    assert.equal(target.partPath,embedded);
    revise(again,{kind:'word.deleteDrawing',drawingId:target.drawingId});
    const clean=cold(again,'private-object-removed.docx');
    assert.equal(typeAt(clean,embedded),undefined);
    assert.doesNotMatch(clean.readPart(bodyLinks).toString(),/rOpaqueCapsule|rOpaquePreview/u);
    assert.equal(hash(clean.readPart(image)),original[1][1]);
    assert.ok(clean.readPart('word/embeddings/river-reading.xlsx').length>100);
    clean.close();
  }
  const s=load(shared), digest=hash(s.readPart(image));
  assert.deepEqual(s.read({scope:'drawings'}).word.items.map(d=>d.resourceId),[image,image]);
  revise(s,{kind:'word.deleteDrawing',drawingId:'1'});
  const one=cold(s,'still-shared.docx');
  assert.equal(hash(one.readPart(image)),digest);
  assert.equal(link(one,body,'rId9').resolvedTarget,image);
  revise(one,{kind:'word.deleteDrawing',drawingId:'2'});
  const none=cold(one,'no-shared-targets.docx');
  assert.equal(link(none,body,'rId9'),undefined);
  assert.equal(typeAt(none,image),undefined);
  none.close();
});

test('PK-13 validate expanded names, cardinality, timestamp lexical forms and bound xsi:type',()=>{
  const path='ledger/description.xml', source=load(ledger);
  const mainTitle='North Weir Field Ledger', vendor='<other:title>Unqualified collision</other:title>';
  const detail=source.read({scope:'package',id:path}).word.part;
  assert.equal(detail.coreProperties.title,mainTitle);
  assert.deepEqual(detail.coreDiagnostics,[{part:path,name:'other:title',code:'unknown-core-property'}]);
  source.close();
  const reordered=variant(ledger,'vendor-first',p=>{
    replace(p,path,vendor,'');
    replace(p,path,'<dc:title>',vendor+'<dc:title>');
    replace(p,path,'</cp:coreProperties>','<cp:title>Wrong namespace</cp:title></cp:coreProperties>');
  });
  const s=open(ledger,reordered);
  assert.equal(s.ast().container.properties.core.title,mainTitle);
  const change={kind:'word.setCoreProperty',name:'title',value:'河道 & 交接'};
  revise(s,change);
  assert.equal(s.apply(change).changed,false);
  revise(s,{kind:'word.setCoreProperty',name:'creator',value:'Registry team'});
  const again=cold(s,'vendor-safe.docx');
  const xml=again.readPart(path).toString();
  assert.ok(xml.includes(vendor) && xml.includes('<cp:title>Wrong namespace</cp:title>'));
  const core=again.ast().container.properties.core;
  assert.deepEqual([core.title,core.creator,core.created],['河道 & 交接','Registry team','2025-01-20T14:15:00Z']);
  assert.equal(again.ast().container.coreDiagnostics.length,2);
  revise(again,{kind:'word.setCoreProperty',name:'title',remove:true});
  const deleted=cold(again,'vendor-only.docx');
  assert.equal(deleted.ast().container.properties.core.title,undefined);
  assert.ok(deleted.readPart(path).toString().includes(vendor));
  deleted.close();
  const injected=variant(ledger,'invalid-core',p=>{
    replace(p,path,'</cp:coreProperties>','<dc:title>Second title</dc:title></cp:coreProperties>');
    replace(p,path,'2025-01-20T14:15:00Z','2025-02-29T14:15:00Z');
    replace(p,path,'xsi:type="dcterms:W3CDTF"','xsi:type="other:W3CDTF"');
  });
  const bad=open(ledger,injected), initial=bad.ast();
  assert.deepEqual(initial.container.coreDiagnostics.map(v=>v.code).sort(),
    ['duplicate-core-property','invalid-core-date','invalid-core-date-type','unknown-core-property']);
  rejects('ambiguous title',()=>bad.apply(change),/重复/u);
  rejects('invalid author',()=>bad.apply({...change,name:'creator',value:'\x01'}),/无效/u);
  assert.ok(initial===bad.ast() && bad.state().cursor===0);
  bad.close();
  const fresh=load(chart);
  assert.equal(fresh.ast().container.propertyParts.core,undefined);
  revise(fresh,change);
  const created=cold(fresh,'new-core-part.docx');
  assert.equal(created.ast().container.properties.core.title,change.value);
  assert.equal(typeAt(created,created.ast().container.propertyParts.core),'application/vnd.openxmlformats-package.core-properties+xml');
  created.close();
  evidence.core={original:detail.coreDiagnostics,invalid:initial.container.coreDiagnostics};
});

test('PK-13 editor and Agent share core property state, revision guards and undo history',()=>withWorkspace(async(call,project,runtime)=>{
  const path=join(project,ledger), part='ledger/description.xml';
  writeFileSync(path,fixture(ledger));
  const {id}=await call('document.open',{path});
  await call('document.mode',{id,edit:true});
  const read=async()=>{
    let reply=await call('tool.invoke',{name:'document_read',input:{id,word:{scope:'package',id:part}}});
    if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok,true);
    return JSON.parse(reply.text);
  };
  const first=await read();
  const command={kind:'word.setCoreProperty',name:'title',value:'Updated archive title'};
  await call('document.command',{id,revision:first.document.revision,command:{kind:'document.batch',commands:[command]}});
  const second=await read();
  assert.equal(second.content.word.part.coreProperties.title,command.value);
  const edit={name:'document_edit',input:{id,revision:second.document.revision,command:{...command,name:'creator',value:'Archive desk'}}};
  assert.equal((await call('tool.invoke',edit)).value.id,id);
  await assert.rejects(call('tool.invoke',edit),/读取当前文档版本/u);
  const preview=async()=>(await call('document.preview',{id})).content.wordPackage.properties.core;
  assert.equal((await preview()).creator,'Archive desk');
  await call('document.command',{id,direction:'undo'});
  assert.equal((await preview()).creator,first.content.word.part.coreProperties.creator);
  await call('document.command',{id,direction:'redo'});
  await call('document.save',{id});
  const saved=readFileSync(path), cold=open(ledger,saved);
  assert.equal(cold.ast().container.properties.core.creator,'Archive desk');
  assert.equal(cold.ast().container.properties.core.title,command.value);
  assert.ok(cold.readPart(part).toString().includes('<other:title>Unqualified collision</other:title>'));
  evidence.outputs['agent-core.docx']={hash:hash(saved),part};
  cold.close();
}));
