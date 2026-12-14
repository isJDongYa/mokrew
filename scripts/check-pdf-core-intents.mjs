import assert from 'node:assert/strict';
import {test} from 'node:test';
import {copyFileSync,readFileSync,writeFileSync,mkdirSync,mkdtempSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
const fixture='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const source=join(resolve(process.argv[2]),fixture),output=resolve(process.argv[3]);
mkdirSync(output,{recursive:true});
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const line=value=>'UPPER '+value+' TIDE LOWER';
const sha=data=>createHash('sha256').update(data).digest('hex');
test('PDF-K-032/038/043/044/046/225 same-baseline intents, rejected replay and lost responses preserve one history',async()=>{
  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-intents-')));
  const project=join(root,'project'),state=join(root,'state');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  let runtime=new RunningTree(state);
  const evidence={fixture,source:sha(readFileSync(source)),receipts:[]};
  try {
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'PDF intents'});
    const send=(name,args)=>runtime.dispatch(name,{workspace,...args});
    const tool=async(name,input)=>{
      let r=await send('tool.invoke',{name,input});
      if (r.detailResource) r=JSON.parse(runtime.resources.bytes(r.detailResource));
      if (!r.ok) throw new Error(r.text);
      return JSON.parse(r.text);
    };
    const read=id=>tool('document_read',{id,pdf:{scope:'text'}});
    const inspect=async id=>(await read(id)).content.items[1];
    const history=(id,direction)=>send('document.command',{id,direction});
    const open=async label=>{
      const file=join(project,label+'.pdf');
      copyFileSync(source,file);
      const {id}=await send('document.open',{path:file});
      await send('document.mode',{id,edit:true});
      return {id,file};
    };
    const edit=(target,value)=>({operation:'replaceText',pageNumber:1,target,text:line(value)});
    const legacy=({operation,...args})=>({...args,kind:'pdf.'+operation});
    const paths=[
      ['workbench',args=>send('document.pdfEdit',args)],
      ['native',({edit,...args})=>send('document.command',{...args,command:legacy(edit)})],
      ['agent',args=>tool('document_edit',args)],
      ['legacy-agent',({edit,...args})=>tool('document_edit',{...args,command:legacy(edit)})],
    ];
    for (const [label,apply] of paths) {
      const {id,file}=await open(label);
      const {document,content}=await read(id);
      const request={id,requestId:'once-'+label,revision:document.revision,edit:edit(content.items[1].editTarget,'BLUE')};
      const reply=await apply(request);
      assert.equal(reply.pdfTransaction.actor,label.includes('agent')?'agent':'user');
      assert.deepEqual(reply.pdfTransaction.operations,['pdf.replaceText']);
      assert.equal(reply.pdfChange.changed,true);
      assert.equal(reply.pdfChange.affectedPages.length,1);
      assert.equal(reply.pdfChange.affectedPages[0].after,1);
      assert.equal(reply.pdfChange.documentId,content.documentId);
      const {region}=reply.pdfChange.affectedPages[0];
      assert.equal(region.extent,'crop');
      assert.deepEqual(region.before,[20,20,260,420]);
      assert.deepEqual(region.after,region.before);
      const changed=reply.pdfChange.changes.find(link=>link.nodeId===content.items[1].editTarget.nodeId);
      assert.ok(changed.before && changed.after);
      const stream=reply.pdfChange.changes.find(link=>link.kind==='replace-object');
      // Page 3 0 uses an indirect /Contents array (10 0), whose first element is stream 7 0.
      assert.deepEqual(stream.before.incoming,[{ref:'10 0',path:['0']}]);
      assert.deepEqual(stream.before.incoming,stream.after.incoming);
      const again=await apply(request);
      assert.ok(again.duplicate && again.inCurrentHistory);
      assert.equal(again.appliedAt,reply.revision);
      assert.equal(again.revision,reply.revision);
      await assert.rejects(apply({...request,edit:{...request.edit,text:'REUSE'}}),/请求标识/u);
      const before=await read(id);
      assert.equal(before.content.items[1].text,line('BLUE'));
      await assert.rejects(apply({...request,requestId:'stale'}),/版本|revision/u);
      const noChange=await apply({id,revision:reply.revision,edit:edit(before.content.items[1].editTarget,'BLUE')});
      assert.equal(noChange.revision,reply.revision);
      assert.deepEqual(await read(id),before);
      await history(id,'undo');
      assert.equal((await inspect(id)).text,line('RED'));
      assert.equal((await apply(request)).inCurrentHistory,false);
      await history(id,'redo');
      assert.equal((await inspect(id)).text,line('BLUE'));
      await send('document.save',{id});
      const bytes=readFileSync(file);
      assert.deepEqual(bytes.subarray(0,readFileSync(source).length),readFileSync(source));
      copyFileSync(file,join(output,label+'.pdf'));
      const saved=await tool('document_read',{path:file,pdf:{scope:'search',query:'BLUE TIDE'}});
      assert.equal(saved.content.items.length,1);
      evidence.receipts.push({label,sha:sha(bytes),change:reply.pdfChange,transaction:reply.pdfTransaction});
    }
    for(const {change,sha:hash} of evidence.receipts) {
      const comparable=({documentId,...impact})=>JSON.parse(JSON.stringify(impact));
      assert.deepEqual(comparable(change),comparable(evidence.receipts[0].change));
      assert.equal(hash,evidence.receipts[0].sha);
    }
    const {id,file}=await open('contention');
    const current=await read(id);
    const revision=current.document.revision;
    const target=current.content.items[1].editTarget;
    for (const command of [{kind:'document.batch',commands:[]},{kind:'pdf.restoreObjectGraph',revision:0},{kind:'document.batch',commands:[
      legacy(edit(target,'BAD')),{kind:'pdf.restoreObjectGraph',revision:0}]}]) {
      await assert.rejects(tool('document_edit',{id,revision,command}));
      await assert.rejects(send('document.command',{id,revision,command}));
    }
    assert.deepEqual(await read(id),current);
    const distinct=await Promise.allSettled([send('document.pdfEdit',{id,revision,edit:edit(target,'BLUE')}),
      tool('document_edit',{id,revision,edit:edit(target,'GREEN')})]);
    assert.equal(distinct.filter(r=>r.status==='fulfilled').length,1);
    const next=await read(id);
    const color=next.content.items[1].text;
    assert.ok([line('BLUE'),line('GREEN')].includes(color));
    const batch={id,revision:next.document.revision,requestId:'insert-once',
      edit:{operation:'batch',edits:[edit(next.content.items[1].editTarget,'NAVY'),{operation:'insertBlankPage',position:2,width:200,height:300}]}};
    const published=await tool('document_edit',batch);
    const overview=async()=>(await tool('document_read',{id,pdf:{scope:'overview'}})).content;
    assert.equal((await overview()).pageCount,4);
    assert.ok((await tool('document_edit',batch)).duplicate);
    assert.equal((await overview()).pageCount,4);
    assert.equal(published.pdfTransaction.operations.length,2);
    await history(id,'undo');
    assert.equal((await inspect(id)).text,color);
    assert.equal((await overview()).pageCount,3);
    await runtime.close();
    runtime=new RunningTree(state);
    assert.equal((await inspect(id)).text,color);
    await history(id,'redo');
    assert.equal((await overview()).pageCount,4);
    assert.equal((await inspect(id)).text,line('NAVY'));
    await history(id,'undo');
    const mid=await read(id);
    const fork=await send('document.pdfEdit',{id,revision:mid.document.revision,edit:edit(mid.content.items[1].editTarget,'GOLD')});
    assert.ok(!fork.canRedo);
    await history(id,'redo');
    assert.equal((await inspect(id)).text,line('GOLD'));
    assert.equal((await overview()).pageCount,3);
    assert.deepEqual(readFileSync(file),readFileSync(source));
    await send('document.save',{id});
    assert.equal((await tool('document_read',{path:file})).content.items[1].text,line('GOLD'));
    copyFileSync(file,join(output,'branch.pdf'));
    evidence.contention={results:distinct.map(r=>r.status),color,batch:published.pdfTransaction,branch:fork.pdfTransaction,
      persisted:sha(readFileSync(file))};
    writeFileSync(join(output,'intents.json'),JSON.stringify(evidence,null,2));
  } finally {
    await runtime.close();
    rmSync(root,{recursive:true,force:true});
  }
});
