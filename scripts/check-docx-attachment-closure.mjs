// WC-101..103. The only viewed resources are static PNGs. OLE is parsed as data.
import CFB from 'cfb';
import {attachmentCommand,attachmentName,attachmentDocument as original,fallbackImage} from './docx-attachment-cases.mjs';
import {SaxesParser} from 'saxes';
import assert from 'node:assert/strict';
import {before,after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import {RunningTree} from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
const root=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const out=resolve(process.argv[3]??'dist/test-results/docx-attachment-closure');

const sha=data=>createHash('sha256').update(data).digest('hex');
const read=name=>readFileSync(join(root,name));
const fixtures=Object.fromEntries([original,attachmentName,fallbackImage].map(name=>[name,sha(read(name))]));
const log={tree:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),fixtures,edits:[],refused:[],previews:[],invalid:[]};
const dir=realpathSync(mkdtempSync(join(tmpdir(),'docx-attachment-')));
const project=join(dir,'copies');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let runtime,workspace;
before(async()=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(dir,'workspace');
  mkdirSync(project);mkdirSync(out,{recursive:true});
  runtime=new RunningTree(join(dir,'runtime'));
  workspace=(await runtime.dispatch('workspace.add',{path:project,name:'Attachment copies'})).id;
});
after(async()=>{
  try{
    for(const [name,digest] of Object.entries(fixtures))assert.equal(sha(read(name)),digest);
    writeFileSync(join(out,'attachments.json'),JSON.stringify(log,null,2)+'\n');
  }finally{
    await runtime?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(dir,{recursive:true,force:true});
  }
});

const main='word/document.xml',rels='word/_rels/document.xml.rels',types='[Content_Types].xml';
const changed=(prior,after)=>[...new Set([...Object.keys(prior),...Object.keys(after)])]
  .filter(k=>!prior[k]||!after[k]||sha(prior[k])!==sha(after[k])).sort();
function elements(pkg,part,tag){
  const data=[],parser=new SaxesParser({xmlns:true});
  parser.on('opentag',node=>{
    if(!tag||node.local===tag)data.push({name:node.local,ns:node.uri,...Object.fromEntries(
      Object.values(node.attributes).map(attr=>[attr.local,attr.value]))});
  });
  parser.write(Buffer.from(pkg[part]).toString()).close();
  return data;
}
const bytes=read(original),png=read(fallbackImage),csv=read(attachmentName);
const second=Buffer.concat([csv,Buffer.from('\n11,12,13\n')]);
const picture={fileName:fallbackImage,mimeType:'image/png',base64:png.toString('base64')};
const icon=Buffer.from(unzipSync(bytes)['word/media/image1.png']);
const alternate={fileName:'replacement.png',mimeType:'image/png',base64:icon.toString('base64')};
const archive='archive-capsule-preview';
const embedded=s=>s.ast().word.blocks.filter(b=>b.drawingKind==='embedded-object');
const setPicture=(drawingId,previewImage)=>({kind:'word.setEmbeddedObjectPreview',drawingId,previewImage});
const replace=(drawingId,withIcon=false)=>({kind:'word.replaceFileAttachment',drawingId,
  fileName:'水库记录 87.txt',base64:Buffer.from('Revised inspection\n').toString('base64'),...(withIcon?{previewImage:alternate}:{})});
const oleType='application/vnd.openxmlformats-officedocument.oleObject';
const eqParts=(actual,expected)=>assert.deepEqual(actual,[...expected].sort());
const byId=(items,id)=>items.find(i=>i.drawingId===id);
const ids=items=>items.map(i=>i.drawingId).sort();
function payload(pkg,item,name,data){
  const {drawingId,partPath,previewResourceId,relationshipId}=item;
  assert.equal(item.attachmentName,name);assert.equal(item.programId,'Package');
  assert.equal(item.objectType,'embed');assert.equal(item.drawAspect,'icon');
  const host=elements(pkg,main,'OLEObject').find(obj=>obj.ShapeID===drawingId);
  assert.equal(host.id,relationshipId);assert.equal(host.Type,'Embed');assert.equal(host.ProgID,'Package');
  assert.equal(elements(pkg,main,'shape').find(shape=>shape.id===drawingId).alt,name);
  const link=elements(pkg,rels,'Relationship').find(r=>r.Id===relationshipId);
  assert.ok(link.Type.endsWith('/oleObject')&&link.TargetMode!=='External');
  assert.equal('word/'+link.Target,partPath);
  assert.equal(elements(pkg,types,'Override').find(t=>t.PartName==='/'+partPath).ContentType,oleType);
  assert.ok(pkg[previewResourceId]&&partPath!==previewResourceId);
  const file=CFB.read(Buffer.from(pkg[partPath]),{type:'buffer'});
  assert.equal(file.FileIndex[0].clsid.toLowerCase(),'0c00030000000000c000000000000046');
  assert.ok(CFB.find(file,'/\x01Ole'));
  const stream=Buffer.from(CFB.find(file,'/\x01Ole10Native').content);
  assert.equal(stream.readUInt32LE(0),stream.length-4);
  const label=stream.indexOf(0,6),path=stream.indexOf(0,label+1);
  assert.ok(label>6&&path>label);
  const offset=path+9+stream.readUInt32LE(path+5);
  let end=offset+4+stream.readUInt32LE(offset);
  assert.deepEqual(stream.subarray(offset+4,end),data);
  for(let i=0;i<3;i++){
    const size=stream.readUInt32LE(end)*2;
    assert.equal(stream.subarray(end+4,end+4+size).toString('utf16le'),name);
    end+=4+size;
  }
  assert.equal(end,stream.length);
  return {id:drawingId,part:partPath,sha:sha(data),image:sha(pkg[previewResourceId]),type:oleType};
}
async function exercise(key,input,task){
  for(const actor of ['editor','agent']){
    const path=join(project,key+'-'+actor+'.docx');
    writeFileSync(path,input);
    const call=(action,args)=>runtime.dispatch('document.'+action,{workspace,...args});
    let id;
    const attach=async()=>{
      ({id}=await call('open',{path,editor:true}));
      await call('mode',{id,edit:true});
    };
    const native=()=>runtime.tree.startById('mokrew.document.docx').get(id).native;
    const status=()=>call('status',{id});
    const invoke=async(name,args)=>{
      let reply=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...args}});
      if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
      if(!reply.ok)throw new Error(reply.text);
      return JSON.parse(reply.text);
    };
    const query=async(scope,selector={})=>{
      const obj=await invoke('document_read',{word:{scope,limit:100,...selector}});
      assert.deepEqual(obj.source,{kind:'session',id,revision:(await status()).revision});
      return obj.content.word;
    };
    const edit=(command,revision)=>actor==='agent'
      ?invoke('document_edit',{command,revision}):call('command',{id,command,revision});
    const reject=async(command,pattern,revision)=>{
      const before=await status(),ast=native().ast(),disk=sha(readFileSync(path)),live=sha(native().serialize());
      await assert.rejects(edit(command,revision??before.revision),error=>{
        assert.match(error.message,pattern);
        log.refused.push({actor,key,kind:command.kind,reason:error.message.slice(0,120)});
        return true;
      });
      assert.strictEqual(native().ast(),ast);
      assert.deepEqual(await status(),before);
      assert.equal(sha(readFileSync(path)),disk);
      assert.equal(sha(native().serialize()),live);
    };
    const cycle=async(label,command,verify)=>{
      const prior=readFileSync(path),initial=await status(),before=native().ast(),states=[];
      const inspect=async stage=>{
        const ast=native().ast(),state=await status(),s=native().state(),history=native().historyUsage();
        const list=embedded(native()),body=await call('preview',{id});
        const drawings=await query('drawings'),resources=await query('resources');
        assert.equal(body.document.revision,state.revision);
        assert.deepEqual(list.map(i=>i.drawingId),body.content.word.blocks.filter(b=>b.drawingKind==='embedded-object').map(i=>i.drawingId));
        for(const object of list){
          const {drawingId,previewResourceId,partPath}=object;
          const detail=(await query('drawings',{id:drawingId})).item;
          const summary=drawings.items.find(x=>x.id===drawingId);
          for(const entry of [detail,summary]){
            assert.equal(entry.previewResourceId,previewResourceId);
            assert.equal(entry.objectPartPath,partPath);
            assert.equal(entry.previewOnly,!object.attachmentName);
            assert.deepEqual(entry.operations,['word.setEmbeddedObjectPreview',...(object.attachmentName?['word.replaceFileAttachment']:[])]);
          }
          assert.equal(detail.attachmentName,object.attachmentName);
          const resource=resources.items.find(r=>r.id===previewResourceId);
          assert.equal(resource.mimeType,'image/png');assert.ok(resource.nodeRef);
          assert.notEqual(previewResourceId,partPath);
          const image=await call('resource',{id,resource:previewResourceId,revision:state.revision,nodeRef:resource.nodeRef});
          assert.equal(image.mime,'image/png');
          const decoded=Buffer.from(image.base64,'base64');
          assert.ok([sha(icon),sha(png)].includes(sha(decoded)));
          assert.equal(sha(decoded),sha(native().readPreviewResource(previewResourceId).bytes));
        }
        assert.deepEqual(ast.container.missingTargets,[]);
        assert.equal(s.legacyFallbackCount,0);
        assert.strictEqual(native().ast(),ast);
        assert.deepEqual(native().state(),s);
        assert.deepEqual(await status(),state);
        assert.deepEqual(native().historyUsage(),history);
        states.push([stage,s.revision,s.cursor,s.dirty,s.canUndo,s.canRedo]);
        log.previews.push([key,actor,stage,state.revision,state.dirty,list.length]);
        return list.map(({drawingId,partPath,previewResourceId,relationshipId,attachmentName,programId,objectType,drawAspect,width,height})=>
          ({drawingId,partPath,previewResourceId,relationshipId,attachmentName,programId,objectType,drawAspect,width,height}));
      };
      const old=await inspect('initial');
      const result=await edit(command,initial.revision);
      const live=await status(),updated=native().ast(),current=await inspect('edited');
      assert.equal(result.change.origin,actor);
      assert.equal(live.cursor,initial.cursor+1);
      assert.equal(live.revision,initial.revision+1);
      assert.equal(live.dirty,true);
      const compiled=unzipSync(native().serialize());
      const parts=changed(unzipSync(prior),compiled);
      await assert.rejects(call('resource',{id,resource:old[0].previewResourceId,revision:initial.revision}),/版本|revision/iu);
      const undo=await call('command',{id,direction:'undo',revision:live.revision});
      assert.strictEqual(native().ast(),before);
      assert.equal(undo.dirty,false);
      assert.equal(sha(native().serialize()),sha(prior));
      assert.deepEqual(await inspect('undo'),old);
      const redo=await call('command',{id,direction:'redo',revision:undo.revision});
      assert.strictEqual(native().ast(),updated);
      assert.deepEqual(await inspect('redo'),current);
      assert.deepEqual(unzipSync(native().serialize()),compiled);
      assert.equal(sha(readFileSync(path)),sha(prior));
      const saved=await call('save',{id,revision:redo.revision});
      const bytes=readFileSync(path);
      assert.equal(saved.version,sha(bytes));
      assert.deepEqual(unzipSync(bytes),compiled);
      await call('discard',{id});id=undefined;
      await attach();
      assert.notStrictEqual(native().ast(),updated);
      assert.deepEqual(await inspect('reopened'),current);
      assert.equal((await status()).dirty,false);
      const check=await native().validateSchema();
      assert.deepEqual(check.issues,[]);
      const detail=verify({old,current,parts,prior:unzipSync(prior),compiled});
      log.edits.push({actor,key,label,kind:command.kind,input:sha(prior),output:sha(bytes),states,parts,detail});
    };
    await attach();
    try{await task({actor,cycle,reject,native})}finally{if(id)await call('discard',{id})}
  }
}

test('WC-103 view the static picture without editing, explicitly replace only the selected fallback',()=>
  exercise('WC-103',bytes,async({cycle,reject})=>{
    await reject(replace(archive),/local DOCX Package/iu);
    await reject(setPicture(archive),/requires a fallback picture/iu);
    await reject(setPicture(archive,null),/requires a fallback picture/iu);
    await reject(setPicture(archive,{...picture,base64:csv.toString('base64')}),/declared format/iu);
    await cycle('static fallback',setPicture(archive,picture),({current,old,parts,compiled,prior})=>{
      const [before]=old,[target]=current;
      eqParts(parts,[main,rels,target.previewResourceId]);
      assert.notEqual(target.previewResourceId,before.previewResourceId);
      assert.deepEqual({...target,previewResourceId:before.previewResourceId},before);
      assert.deepEqual(compiled[before.partPath],prior[before.partPath]);
      assert.deepEqual(compiled[before.previewResourceId],prior[before.previewResourceId]);
      assert.equal(sha(compiled[target.previewResourceId]),sha(png));
      return {unchanged:sha(compiled[before.partPath]),previous:sha(icon),next:sha(png)};
    });
  }));
test('WC-101 and WC-102 same-name files retain separate payloads and icons across two replacement modes',()=>
  exercise('WC-101-102',bytes,async({native,cycle,reject})=>{
    const byPayload=new Map();
    for(const data of [csv,second]){
      await cycle('insert same name',attachmentCommand(native(),data,picture),({old,current,parts,compiled})=>{
        const added=current.filter(item=>!ids(old).includes(item.drawingId));
        assert.equal(added.length,1);
        const [target]=added;
        assert.deepEqual(current.filter(i=>i!==target),old);
        eqParts(parts,[main,rels,types,target.partPath,target.previewResourceId]);
        byPayload.set(target.drawingId,data);
        const details=[...byPayload].map(([id,value])=>payload(compiled,byId(current,id),attachmentName,value));
        assert.equal(new Set(details.map(d=>d.part)).size,byPayload.size);
        assert.equal(new Set(details.map(d=>d.sha)).size,byPayload.size);
        assert.ok(details.every(d=>d.image===sha(png)));
        return details;
      });
    }
    const [picked,other]=byPayload.keys();
    const command=replace(picked);
    await reject({...command,fileName:'../outside.csv'},/filename/iu);
    await reject({...command,base64:'not base64'},/attachment bytes/iu);
    await reject({...command,previewImage:{...alternate,base64:csv.toString('base64')}},/declared format/iu);
    await reject({...command,drawingId:'unknown'},/not found/iu);
    const selected=(list,id)=>list.filter(item=>item.drawingId!==id);
    for(const withIcon of [false,true]){
      const change=replace(picked,withIcon);
      if(withIcon){
        change.fileName='更新说明 87.txt';
        change.base64=Buffer.from('Second edit\n').toString('base64');
      }
      await cycle(withIcon?'replace with new icon':'replace and keep icon',change,({old,current,parts,compiled,prior})=>{
        const before=byId(old,picked),after=byId(current,picked);
        assert.deepEqual(selected(current,picked),selected(old,picked));
        assert.notEqual(before.partPath,after.partPath);assert.ok(!compiled[before.partPath]);
        assert.ok(!elements(compiled,types,'Override').some(r=>r.PartName==='/'+before.partPath));
        assert.ok(!elements(compiled,rels,'Relationship').some(r=>r.Id===before.relationshipId));
        const expected=[main,rels,types,before.partPath,after.partPath];
        if(withIcon){
          assert.notEqual(before.previewResourceId,after.previewResourceId);
          assert.ok(!compiled[before.previewResourceId]);
          expected.push(before.previewResourceId,after.previewResourceId);
        }else{
          assert.equal(before.previewResourceId,after.previewResourceId);
          assert.deepEqual(compiled[after.previewResourceId],prior[before.previewResourceId]);
        }
        eqParts(parts,expected);
        const updated=payload(compiled,after,change.fileName,Buffer.from(change.base64,'base64'));
        assert.equal(updated.image,sha(withIcon?icon:png));
        const unchanged=payload(compiled,byId(current,other),attachmentName,second);
        assert.equal(unchanged.image,sha(png));
        return {updated,unchanged};
      });
    }
  }));

function variant(edit){
  const seed=open(original,bytes);
  try{
    seed.apply(attachmentCommand(seed,csv,picture));
    const pkg=unzipSync(seed.serialize()),item=embedded(seed).find(b=>b.attachmentName);
    const xml=part=>Buffer.from(pkg[part]).toString();
    const doc=xml(main);
    const host=doc.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gu).find(p=>p.includes('ProgID="Package"'));
    assert.ok(host&&host.includes(item.drawingId));
    const next=edit({doc,host,item,links:xml(rels)});
    pkg[main]=Buffer.from(next.doc??doc);
    if(next.links)pkg[rels]=Buffer.from(next.links);
    return {input:zipSync(pkg),id:item.drawingId};
  }finally{seed.close()}
}

test('WC-102 shared OLE and image IDs survive replacement, WC-103 independent Package preview leaves both payloads intact',()=>{
  const {input,id}=variant(({doc,host})=>{
    const clone=host.replace(/w14:paraId="\w+"/u,'w14:paraId="87A01234"').replaceAll('1025','9125');
    return {doc:doc.replace(host,host+clone)};
  });
  return exercise('WC-102-shared',input,async({cycle})=>{
    const command=replace(id,true);
    let other;
    await cycle('split shared references',command,({old,current,parts,prior,compiled})=>{
      const before=byId(old,id),target=byId(current,id);
      const sibling=old.find(i=>i.attachmentName&&i.drawingId!==id);
      other=sibling.drawingId;
      assert.equal(before.relationshipId,sibling.relationshipId);
      assert.equal(before.previewResourceId,sibling.previewResourceId);
      assert.deepEqual(byId(current,other),sibling);
      assert.deepEqual(compiled[sibling.partPath],prior[sibling.partPath]);
      assert.deepEqual(compiled[sibling.previewResourceId],prior[sibling.previewResourceId]);
      eqParts(parts,[main,rels,types,target.partPath,target.previewResourceId]);
      return {retained:payload(compiled,sibling,attachmentName,csv),
        updated:payload(compiled,target,command.fileName,Buffer.from(command.base64,'base64'))};
    });
    await cycle('update Package icon alone',setPicture(other,alternate),({old,current,parts,prior,compiled})=>{
      const before=byId(old,other),after=byId(current,other);
      eqParts(parts,[main,rels,before.previewResourceId,after.previewResourceId]);
      assert.deepEqual({...after,previewResourceId:before.previewResourceId},before);
      assert.deepEqual(byId(current,id),byId(old,id));
      assert.equal(sha(compiled[after.previewResourceId]),sha(icon));
      for(const item of old)assert.deepEqual(compiled[item.partPath],prior[item.partPath]);
      return {retained:payload(compiled,after,attachmentName,csv)};
    });
  });
});

test('WC-102 and WC-103 reject linked packages, incorrect relationship roles and fallback IDs pointing to payloads',()=>{
  const cases={
    linked:({doc,host})=>({doc:doc.replace(host,host.replace('Type="Embed"','Type="Link"'))}),
    role:({links,item})=>({links:links.replace(new RegExp('<Relationship Id="'+item.relationshipId+'"[^>]*>','u'),
      tag=>tag.replace('/oleObject"','/image"'))}),
    'payload-as-image':({doc})=>({doc:doc.replace(/<v:imagedata\b[^>]*r:id="rId9"/u,tag=>tag.replace('rId9','rOpaqueCapsule'))}),
  };
  for(const [label,edit] of Object.entries(cases)){
    const {input,id}=variant(edit),s=open(original,input);
    try{
      const before=s.ast(),state=s.state();
      const object=s.read({scope:'drawings',id:label==='payload-as-image'?archive:id}).word.item;
      if(label==='payload-as-image'){
        assert.ok(object.objectResourceId);
        assert.equal(object.previewResourceId,undefined);
        assert.deepEqual(object.operations,[]);
      }else{
        assert.equal(object.previewOnly,true);assert.equal(object.attachmentName,undefined);
        assert.ok(!object.operations.includes('word.replaceFileAttachment'));
        assert.throws(()=>s.apply(replace(id)),/local DOCX Package/iu);
      }
      assert.strictEqual(s.ast(),before);assert.deepEqual(s.state(),state);
      assert.equal(sha(s.serialize()),sha(input));
      log.invalid.push({label,operations:object.operations,unchanged:true});
    }finally{s.close()}
  }
});
