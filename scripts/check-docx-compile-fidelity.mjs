// SV-04. Never call session.entries(), serialize() or save() to seed a compiler:
// these APIs already run the incremental writer. Bind each independent input
// to the exact frozen AST and to opaque parts read at that same revision.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync,readdirSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {SaxesParser} from 'saxes';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {createDocxDocumentSession as open,inspectDocxContainer} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import {compileDocxArchive} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import {originalDocxXmlPartBytes} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js';
import {readOoxmlArchive} from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';

const root=resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1');
const fixture=join(root,'__echoink_document_fixtures__','docx');
const output=resolve(process.argv[3]??'dist/test-results/docx-compile-fidelity');
mkdirSync(output,{recursive:true});
const tree=readFileSync('dist/tree/tree-lock.sha256','utf8').trim();
const report={tree,samples:{},inventory:[],stages:[]};
const hash=b=>createHash('sha256').update(b).digest('hex');
const read=name=>{
  const bytes=readFileSync(join(fixture,name));
  report.samples[name]=hash(bytes);
  return bytes;
};
const first={kind:'word.insertParagraph',text:'SV04 snapshot.'};
const second={kind:'word.insertParagraph',text:'SV04 after reopening.'};
after(()=>{
  for(const [name,digest] of Object.entries(report.samples))assert.equal(hash(readFileSync(join(fixture,name))),digest);
  writeFileSync(join(output,'compile-fidelity.json'),JSON.stringify(report,null,2)+'\n');
});

// Independent Saxes reader. Compare node order, qualified and expanded names,
// namespace scopes, exact whitespace, comments, PI and CDATA with the XML AST.
function fingerprint(){
  const digest=createHash('sha256');
  return {
    add:(...row)=>digest.update(JSON.stringify(row)+'\n'),
    start:(name,uri,attrs)=>digest.update(JSON.stringify(['+',name,uri,
      attrs.sort(([a],[b])=>a<b?-1:a>b?1:0)])+'\n'),
    end:()=>digest.digest('hex'),
  };
}
function xmlDigest(bytes){
  const d=fingerprint(),p=new SaxesParser({xmlns:true});
  p.on('opentag',n=>d.start(n.name,n.uri,Object.values(n.attributes).map(a=>[a.name,a.uri,a.value])));
  p.on('closetag',n=>d.add('-',n.name));
  p.on('processinginstruction',n=>d.add('processing-instruction',n.target,n.body));
  for(const k of ['comment','text','cdata','doctype'])p.on(k,v=>d.add(k,v));
  const encoding=bytes[0]===254||bytes[0]===0?'utf-16be':bytes[0]===255||bytes[1]===0?'utf-16le':'utf-8';
  p.write(new TextDecoder(encoding,{fatal:true}).decode(bytes)).close();
  return d.end();
}
function astDigest(xml){
  const d=fingerprint();
  const visit=node=>{
    if(node.kind==='element'){
      d.start(node.name.qualifiedName,node.name.namespaceUri,node.attributes.map(a=>[a.name.qualifiedName,a.name.namespaceUri,a.value]));
      for(const child of node.children)visit(child);
      d.add('-',node.name.qualifiedName);
    }else if(node.kind==='processing-instruction')d.add(node.kind,node.target,node.value);
    else if(node.kind!=='text'||node.value)d.add(node.kind,node.value);
  };
  for(const node of xml.children)visit(node);
  return d.end();
}
const copy=resources=>new Map(Array.from(resources,([path,data])=>[path,Buffer.from(data)]));
const manifest=resources=>hash(JSON.stringify(Array.from(resources,([path,data])=>[path,hash(data)]).sort(([a],[b])=>a.localeCompare(b))));
function capture(s){
  const ast=s.ast(),revision=s.state().revision,resources=new Map();
  assert.ok(Object.isFrozen(ast));
  const xml=new Map(ast.xmlParts.map(part=>[part.path,part]));
  // No workbook edit is part of these scenarios; never feed a regenerated
  // child workbook back into a parent compilation.
  assert.ok(!ast.embeddedWorkbooks?.some(w=>w.seed||w.changes.length));
  for(const {path} of ast.container.parts){
    const part=xml.get(path);
    if(part?.modified)continue;
    const data=part?originalDocxXmlPartBytes(part):s.readPart(path);
    assert.ok(data,'missing input bytes '+path);
    resources.set(path,Buffer.from(data));
  }
  assert.equal(s.ast(),ast);
  assert.equal(s.state().revision,revision);
  return {ast,revision,resources,xml};
}
function independent(captured){
  const {ast,resources}=captured;
  const snapshot=manifest(resources);
  const inputs=Array.from({length:4},()=>copy(resources));
  const orders=['incremental','full','full','incremental'];
  const bytes={};
  const hashes=orders.map((mode,i)=>{
    const input=inputs[i];
    assert.equal(manifest(input),snapshot);
    const compiled=compileDocxArchive(ast,input,mode);
    assert.equal(manifest(input),snapshot);
    if(bytes[mode]){
      assert.equal(hash(compiled),hash(bytes[mode]),mode+' depends on the compiler order');
    }else bytes[mode]=compiled;
    return hash(compiled);
  });
  assert.equal(manifest(resources),snapshot);
  return {snapshot,orders,hashes,bytes};
}
function verifyArchive(snapshot,mode,bytes,original){
  const {xml,resources,ast}=snapshot;
  const entries=readOoxmlArchive(bytes);
  assert.deepEqual([...entries.keys()].sort(),ast.container.parts.map(p=>p.path).sort());
  let rewritten=0,opaque=0;
  const digest=createHash('sha256');
  for(const [path,data] of entries){
    const part=xml.get(path);
    if(part){
      const before=original.get(path);
      const expected=astDigest(part.tree);
      assert.equal(xmlDigest(data),expected,mode+' XML vs AST '+path);
      if(!part.modified&&before&&!Buffer.from(data).equals(before)){
        assert.equal(mode,'full',path);
        assert.equal(xmlDigest(before),expected,'unchanged source XML '+path);
        rewritten++;
      }
      digest.update(JSON.stringify([path,expected]));
    }else{
      assert.ok(Buffer.from(data).equals(resources.get(path)),mode+' opaque '+path);
      digest.update(JSON.stringify([path,hash(data)]));
      opaque++;
    }
  }
  return {rewritten,opaque,logical:digest.digest('hex')};
}
function verifyStage(label,name,snapshot,source,check){
  const {ast,revision}=snapshot;
  const {bytes,...summary}=independent(snapshot);
  const stage={label,name,revision,...summary,modes:{}};
  for(const [mode,data] of Object.entries(bytes)){
    const proof=verifyArchive(snapshot,mode,data,source);
    const file=label+'-'+mode+'-'+name;
    writeFileSync(join(output,file),data);
    const cold=open(name,readFileSync(join(output,file)));
    assert.deepEqual(cold.ast().container.relationshipSets,ast.container.relationshipSets,mode+' relationships');
    assert.deepEqual(cold.ast().word.blocks.map(b=>[b.id,b.text]),ast.word.blocks.map(b=>[b.id,b.text]),mode+' reopened blocks');
    check(cold);
    const before=cold.ast();
    assert.ok(cold.apply(second).changed);
    const after=cold.ast();
    assert.ok(cold.undo()&&cold.ast()===before);
    assert.ok(cold.redo()&&cold.ast()===after);
    assert.equal(cold.state().legacyFallbackCount,0);
    const beforeSave=capture(cold);
    const continued=cold.save();cold.close();
    const reopened=open(name,continued);
    check(reopened);
    assert.equal(reopened.ast().word.blocks.at(-1).text,second.text);
    const saved=verifyArchive(beforeSave,'incremental',continued,readOoxmlArchive(data));
    reopened.close();
    stage.modes[mode]={...proof,continued:hash(continued),after:saved.logical};
  }
  assert.equal(stage.modes.incremental.logical,stage.modes.full.logical);
  return stage;
}
function change(s,command){
  const prior=s.ast();
  const receipt=s.apply(command),updated=s.ast();
  assert.equal(receipt.changed,true);
  assert.ok(s.undo()&&s.ast()===prior);
  assert.ok(s.redo()&&s.ast()===updated);
  assert.equal(s.state().legacyFallbackCount,0);
  return receipt.changedParts;
}
test('SV-04 compiler order and two generations for every editable Word sample',()=>{
  const failures=[];
  for(const name of readdirSync(fixture).filter(n=>/\.do[tc][xm]$/iu.test(n)&&!n.startsWith('~$')).sort()){
    if(process.env.SV04_NAME&&!name.includes(process.env.SV04_NAME))continue;
    let s;
    try{
      const data=read(name);
      if(inspectDocxContainer(data).kind!=='ooxml'||['docx-103-truncated-package-directory.docx','docx-41-invalid-document-crc.docx'].includes(name))continue;
      s=open(name,data);
      const before=s.ast();
      if(before.container.signatureInspection.signatures.length||before.word.settings?.documentProtection?.enforcement
        ||['docx-65-protected-mail-merge.docx','docx-76-protected-inspection-form.docx','mokrew-docx-visual-protected-equation-20261211-01.docx'].includes(name)){
        assert.throws(()=>s.apply(first),/signed|protect|受保护|保护|只读/iu);
        assert.equal(s.ast(),before);
        report.inventory.push({name,blocked:true});
        continue;
      }
      const changed=change(s,first);
      const captured=capture(s);
      assert.deepEqual(changed,[before.mainPart.path]);
      s.close();s=undefined;
      const row=verifyStage('corpus',name,captured,readOoxmlArchive(data),doc=>{
        assert.ok(doc.ast().word.blocks.some(b=>b.text===first.text));
      });
      report.inventory.push(row);
    }catch(error){
      console.error(name,error.message.slice(0,175));
      failures.push([name,error.message.slice(0,175)]);
    }finally{s?.close()}
  }
  assert.deepEqual(failures,[]);
  if(!process.env.SV04_NAME){
    assert.equal(report.inventory.length,150);
    assert.equal(report.inventory.filter(row=>!row.blocked).length,146);
  }
});

test('SV-04 stage, replace and delete shared images, compile AFTER newer revisions and session close',()=>{
  const name='docx-23-valve-marker-pictures.docx';
  const source=read(name),original=readOoxmlArchive(source),s=open(name,source);
  const imageA='word/media/image1.png',base=hash(original.get(imageA));
  const imageB=read('docx-72-berth-route.png'),imageC=read('docx-87-fallback-certificate.png');
  const added=hash(imageB),replaced=hash(imageC);
  const pic=(doc,id)=>doc.read({scope:'drawings',id}).word.item.resourceId;
  assert.equal(pic(s,'1'),imageA);assert.equal(pic(s,'2'),imageA);
  const stages=[];
  const take=(label,command,expected)=>{
    const changed=change(s,command);
    const state=capture(s);
    stages.push({label,state,changed,expected});
  };
  const p=s.ast().word.blocks.find(b=>b.type==='paragraph'&&b.text.length>6);
  const add={kind:'word.insertImage',paragraphId:p.id,offset:1,width:32,height:32,
    fileName:'added.png',mimeType:'image/png',base64:imageB.toString('base64')};
  take('add',add,{'1':base,'2':base,new:added});
  const id=s.ast().word.blocks.flatMap(b=>b.runs??[]).map(x=>x.image?.drawingId).find(v=>v&&!['1','2'].includes(v));
  assert.ok(id);
  take('replace',{kind:'word.replaceImage',drawingId:'1',fileName:'replacement.png',mimeType:'image/png',
    base64:imageC.toString('base64')},{'1':replaced,'2':base,new:added});
  take('delete-final-original',{kind:'word.deleteDrawing',drawingId:'2'},{'1':replaced,new:added});
  assert.throws(()=>s.readPreviewResource(imageA));
  take('delete-added',{kind:'word.deleteDrawing',drawingId:id},{'1':replaced});
  assert.ok(s.undo()&&s.undo()&&s.undo()&&s.undo());
  take('delete-first-shared',{kind:'word.deleteDrawing',drawingId:'1'},{'2':base});
  take('delete-last-shared',{kind:'word.deleteDrawing',drawingId:'2'},{});
  s.close();
  for(const {label,state,changed,expected} of stages.reverse()){
    const verify=doc=>{
      const unique=new Set();
      const drawings=doc.ast().word.blocks.flatMap(b=>b.runs??[]).map(x=>x.image).filter(Boolean);
      assert.equal(drawings.length,Object.keys(expected).length,label);
      for(const [key,digest] of Object.entries(expected)){
        const path=pic(doc,key==='new'?id:key);
        assert.equal(hash(doc.readPreviewResource(path).bytes),digest,label);
        unique.add(path);
      }
      const rels=doc.ast().container.relationshipSets.find(r=>r.sourcePart===doc.ast().word.documentPart).relationships;
      const targets=rels.filter(r=>r.type.endsWith('/image')).map(r=>r.resolvedTarget).sort();
      assert.deepEqual(targets,[...unique].sort());
      assert.deepEqual(doc.ast().container.parts.filter(p=>p.path.startsWith('word/media/')).map(p=>p.path).sort(),targets);
      assert.deepEqual(doc.ast().container.missingTargets,[]);
    };
    const row=verifyStage(label,name,state,original,verify);
    report.stages.push({...row,changed,expected});
    const missing=copy(state.resources);
    const path=[...missing.keys()].find(path=>path.startsWith('word/media/'));
    if(path){
      missing.delete(path);
      for(const mode of ['incremental','full'])assert.throws(()=>compileDocxArchive(state.ast,missing,mode),
        error=>error.message.includes('resource for compilation is missing: '+path));
    }
  }
});

test('SV-04 preserve unprojected block contents, unknown prefix scope, native ids and exact text events',()=>{
  const name='docx-36-north-weir-package-ledger.docx',parts=unzipSync(read(name));
  const path='manuscript/pages/field-ledger.xml';
  const record='<probe:record xmlns:probe="urn:sv04:inside" probe:label="  A&#x9;B&#xD;&#xA;C  ">'+
    '  lead&#xD;  <!-- Local secret --><?hold local?><![CDATA[  a<&>b  ]]>'+
    '<probe:flag xmlns:probe="urn:sv04:rebound" probe:id="0007"/> tail  </probe:record>';
  const prepared=strFromU8(parts[path]).replace('mc:Ignorable="old legacy w14"',
    'xmlns:probe="urn:sv04:inside" mc:Ignorable="old legacy w14 probe"')
    .replace('<w:p w14:paraId="36100001">','<w:p w14:paraId="36100001">'+record+'<w:proofErr w:type="spellStart"/>')
    .replace('Sheet 04</w:t></w:r>','Sheet 04</w:t></w:r><w:proofErr w:type="spellEnd"/>');
  parts[path]=strToU8(prepared);
  const data=Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)})),s=open(name,data);
  const source=readOoxmlArchive(data),before=s.ast();
  const id='word:para:36100001';
  const p=before.word.blocks.find(b=>b.id===id);
  assert.ok(!p.text.includes('lead'));
  const native=before.word.blocks.map(b=>b.id);
  const links=before.container.relationshipSets;
  const proof=doc=>{
    const raw=doc.readPart(path).toString();
    const section=raw.match(/<probe:record\b[\s\S]*?<\/probe:record>/u)?.[0];
    assert.equal(section,record);
    assert.ok(raw.includes('<w:proofErr w:type="spellStart"/>')&&raw.includes('<w:proofErr w:type="spellEnd"/>'));
    assert.ok(raw.includes('<old:detail sequence="2">Serial proof 489-C</old:detail>'));
    assert.ok(raw.includes('Later gate datum • secondary choice'));
    assert.ok(raw.includes('Fallback datum • legacy file readers'));
    assert.deepEqual(doc.ast().word.blocks.slice(0,native.length).map(b=>b.id),native);
    assert.equal(doc.ast().word.blocks.find(b=>b.id===id).text,p.text);
    assert.equal(doc.ast().word.blocks.find(b=>b.id===id).paragraphFormat.alignment,'right');
    assert.deepEqual(doc.ast().container.relationshipSets,links);
    assert.deepEqual(doc.readPart('ledger/scan-index.bin'),Buffer.from(source.get('ledger/scan-index.bin')));
  };
  const command={kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{alignment:'right'}};
  change(s,command);
  proof(s);
  const snapshot=capture(s);
  s.close();
  const row=verifyStage('markup',name,snapshot,source,proof);
  report.stages.push({...row,command,unknownDigest:hash(record),nativeIds:native,opaque:hash(source.get('ledger/scan-index.bin'))});
});
