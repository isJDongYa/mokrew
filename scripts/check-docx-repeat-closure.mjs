import { editableOrderSample } from './docx-control-design-cases.mjs';
// WC-160. Compare native repeat ownership, custom XML bindings and independently decoded XML.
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
const root=resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1');
const out=resolve(process.argv[3]??'dist/test-results/docx-repeat-closure');
const bound='sample1-content-controls-e2e.docx',plain='docx-43-east-canal-shift-register.docx';
const sha=data=>createHash('sha256').update(data).digest('hex');
const read=name=>readFileSync(join(root,name===bound?'__echoink_docx_e2e__':'__echoink_document_fixtures__/docx',name));
const editable = name => name === bound ? editableOrderSample(read(name)) : read(name);
const fixtures=Object.fromEntries([bound,plain].map(name=>[name,sha(read(name))]));
const log={tree:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),fixtures,edits:[],refused:[],limits:[]};
const dir=realpathSync(mkdtempSync(join(tmpdir(),'docx-repeat-')));
const project=join(dir,'copies');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let runtime,workspace;
before(async()=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(dir,'workspace');
  mkdirSync(project);mkdirSync(out,{recursive:true});
  runtime=new RunningTree(join(dir,'runtime'));
  workspace=(await runtime.dispatch('workspace.add',{path:project,name:'Repeating item copies'})).id;
});
after(async()=>{
  try{
    for(const [name,digest] of Object.entries(fixtures))assert.equal(sha(read(name)),digest);
    writeFileSync(join(out,'repeat.json'),JSON.stringify(log,null,2)+'\n');
  }finally{
    await runtime?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(dir,{recursive:true,force:true});
  }
});

const changed=(prior,after)=>[...new Set([...Object.keys(prior),...Object.keys(after)])]
  .filter(k=>!prior[k]||!after[k]||sha(prior[k])!==sha(after[k])).sort();
const main='word/document.xml',store='customXml/item1.xml';
const controls=s=>s.ast().word.contentControls;
const section=s=>controls(s).find(c=>c.type==='repeating-section');
const owners=s=>controls(s).filter(c=>c.type==='repeating-section-item');
const remove=(contentControlId,itemIndex)=>({kind:'word.deleteRepeatingSectionItem',contentControlId,itemIndex});
const insert=contentControlId=>({kind:'word.insertRepeatingSectionItem',contentControlId,itemIndex:0,position:'after'});
const schema=async s=>(await s.validateSchema()).issues.map(x=>x.part+' '+x.detail);
function seed(name){
  const s=open(name,editable(name));
  try{
    const group=section(s);
    s.apply(insert(group.contentControlId));
    const child=controls(s).find(c=>c.type==='plain-text'&&c.repeatingSectionItemIndex===1);
    s.apply({kind:'word.updateContentControl',contentControlId:child.contentControlId,value:'Middle'});
    assert.equal(owners(s).length,3);
    return s.save();
  }finally{s.close()}
}
function entries(s){
  const group=section(s),items=owners(s),all=controls(s);
  assert.equal(group.repeatingSection.itemCount,items.length);
  assert.equal(new Set(all.map(c=>c.contentControlId)).size,all.length);
  assert.equal(group.text,items.map(c=>c.text).join(''));
  if(group.dataBinding){
    assert.ok(group.dataBinding.connected);
    assert.equal(group.dataBinding.matchedNodeCount,items.length);
    assert.equal(group.dataBinding.customXmlPartPath,store);
  }
  return items.map((item,index)=>{
    assert.equal(item.parentContentControlId,group.contentControlId);
    assert.equal(item.repeatingSectionParentId,group.contentControlId);
    assert.equal(item.repeatingSectionItemIndex,index);
    const children=all.filter(c=>c.parentContentControlId===item.contentControlId);
    assert.equal(children.length,1);
    const [nested]=children;
    assert.equal(nested.repeatingSectionParentId,group.contentControlId);
    assert.equal(nested.repeatingSectionItemIndex,index);
    assert.ok(item.text.endsWith(nested.text));
    if(group.dataBinding){
      assert.equal(nested.dataBinding?.xpath,group.dataBinding.xpath+'/c:title');
      assert.equal(nested.dataBinding.value,nested.text);
      assert.equal(nested.dataBinding.matchedNodeCount,items.length);
    }else assert.equal(nested.dataBinding,undefined);
    return [item.id,nested.id,nested.text];
  });
}

// An independent SAX walk keeps the order and ancestry of every content control.
// Compare authored properties, not generated paragraph and table identities.
function tree(bytes){
  const root={name:'root',children:[]},stack=[root],p=new SaxesParser({xmlns:true});
  p.on('opentag',e=>{
    const n={name:e.local,children:[],attrs:Object.fromEntries(Object.values(e.attributes)
      .filter(a=>!['paraId','textId','Ignorable'].includes(a.local)&&a.prefix!=='xmlns'
        && !(a.uri==='https://echo.ink/ns/word-identifiers/2026'&&a.local==='id'&&['tbl','tr','tc'].includes(e.local)))
      .map(a=>[a.local,a.value]))};
    stack.at(-1).children.push(n);stack.push(n);
  });
  p.on('text',v=>{
    const node=stack.at(-1);
    if(v.trim()||node.name==='t')node.text=(node.text??'')+v;
  });
  p.on('closetag',()=>stack.pop());
  p.write(Buffer.from(bytes).toString()).close();
  return root;
}
const find=(n,name)=>n.children.find(c=>c.name===name);
const id=n=>find(find(n,'sdtPr'),'id').attrs.val;
function verifyXml(before,after,groupId,index,current){
  const prior=tree(before[main]),next=tree(after[main]);
  const region=root=>{
    const group=find(find(root,'document'),'body').children.find(node=>node.name==='sdt'&&id(node)===groupId);
    assert.ok(find(find(group,'sdtPr'),'repeatingSection'));
    return find(group,'sdtContent').children;
  };
  const previous=region(prior),remaining=region(next);
  previous.splice(index,1);
  assert.deepEqual(remaining.map(node=>{
    assert.ok(find(find(node,'sdtPr'),'repeatingSectionItem'));
    const content=find(node,'sdtContent');
    const child=find(content,'sdt')??find(find(content,'p'),'sdt');
    return [id(node),id(child)];
  }),current.map(row=>row.slice(0,2)));
  // Everything outside the removed subtree, including the next paragraph,
  // enclosing tags and unrelated controls, must be structurally unchanged.
  assert.equal(sha(JSON.stringify(next)),sha(JSON.stringify(prior)));
  if(groupId==='8200'){
    const source=tree(before[store]),target=tree(after[store]);
    const orders=root=>find(find(root,'customer'),'orders').children;
    orders(source).splice(index,1);
    assert.deepEqual(orders(target).map(item=>find(item,'title').text),current.map(row=>row[2]));
    assert.deepEqual(target,source);
  }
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
    const cycle=async(index,expected)=>{
      const group=section(native());
      const command=remove(group.contentControlId,index);
      const label=group.repeatingSection.itemCount+'→'+(group.repeatingSection.itemCount-1);
      const issues=await schema(native());
      const prior=readFileSync(path),initial=await status(),before=native().ast(),states=[];
      const inspect=async stage=>{
        const ast=native().ast(),s=native().state(),all=controls(native());
        const list=await query('controls');
        assert.deepEqual(list.items.map(c=>[c.id,c.type,c.text,c.parentContentControlId]),
          all.map(c=>[c.contentControlId,c.type,c.text,c.parentContentControlId]));
        for(const c of all.filter(c=>c.repeatingSectionItemIndex!==undefined&&c.type==='plain-text')){
          const {control}=await query('controls',{id:c.contentControlId});
          assert.equal(control.parentContentControlId,c.parentContentControlId);
          assert.equal(control.binding?.value,c.dataBinding?.value);
        }
        assert.equal(s.legacyFallbackCount,0);assert.strictEqual(native().ast(),ast);
        states.push([stage,s.revision,s.cursor,s.dirty,s.canUndo,s.canRedo]);
        return entries(native());
      };
      const old=await inspect('initial');
      const result=await edit(command,initial.revision);
      const live=await status(),updated=native().ast(),current=await inspect('edited');
      assert.equal(result.change.origin,actor);
      assert.equal(live.cursor,initial.cursor+1);
      assert.equal(live.revision,initial.revision+1);
      assert.equal(live.dirty,true);
      const compiled=unzipSync(native().serialize());
      assert.deepEqual(changed(unzipSync(prior),compiled),[...expected].sort());
      const undo=await call('command',{id,direction:'undo',revision:live.revision});
      assert.strictEqual(native().ast(),before);
      assert.equal(undo.dirty,false);
      assert.equal(sha(native().serialize()),sha(prior));
      assert.deepEqual(await inspect('undo'),old);
      await reject(remove(group.contentControlId,old.length),/out of range/iu);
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
      const left=old.filter((_,i)=>i!==index);
      assert.deepEqual(current,left);
      verifyXml(unzipSync(prior),compiled,group.id,index,current);
      const remaining=await schema(native());
      const priorIssues=[...issues];
      for(const message of remaining){
        const at=priorIssues.indexOf(message);
        assert.ok(at>=0,'unexpected schema error '+message);
        priorIssues.splice(at,1);
      }
      const detail={index,old,current,issues:[issues.length,remaining.length]};
      writeFileSync(join(out,key+'-'+actor+'.docx'),bytes);
      log.edits.push({actor,key,label,kind:command.kind,input:sha(prior),output:sha(bytes),states,parts:expected,detail});
    };
    await attach();
    try{await task({actor,cycle,reject,native})}finally{if(id)await call('discard',{id})}
  }
}

for(const name of [bound,plain]){
  const role=name===bound?'mapped':'D067';
  const expected=name===bound?[store,main]:[main];
  for(const [label,index] of [['first',0],['middle',1],['end',2],['pair',1]]){
    test('WC-160 '+role+' '+label,()=>exercise(role+'-'+label,label==='pair'?editable(name):seed(name),async({cycle,native,reject})=>{
      const group=section(native());
      await reject(remove(group.contentControlId,-1),/out of range/iu);
      await cycle(index,expected);
      const fresh=section(native());
      if(label==='pair')await reject(remove(fresh.contentControlId,0),/保留一条记录作为模板/u);
      await reject(remove(fresh.contentControlId,index+3),/out of range/iu);
    }));
  }
}

function derivative(part,change){
  const parts=unzipSync(editable(bound));
  const xml=Buffer.from(parts[part]).toString(),next=change(xml);
  assert.notEqual(xml,next);
  parts[part]=Buffer.from(next);
  return zipSync(parts);
}
const lock=(id,value)=>xml=>xml.replace('<w:id w:val="'+id+'"/>',tag=>tag+'<w:lock w:val="'+value+'"/>');
const wrap=(xml,from,to)=>xml.replace('<w:t>Book</w:t>',match=>from+match)
  .replace('<w:t>Pen</w:t>',match=>match+to);
test('WC-160 protected items, invalid roles, mismatched mappings and split anchors stay intact',()=>{
  const cases=[
    ['item lock',main,lock(8202,'sdtLocked'),1,/locked/u],
    ['child lock',main,lock(8212,'sdtContentLocked'),1,/locked/u],
    ['parent content lock',main,lock(8200,'contentLocked'),0,/locked/u],
    ['allowInsertDelete off',main,x=>x.replace('doNotAllowInsertDeleteSection w:val="0"','doNotAllowInsertDeleteSection w:val="true"'),0,/locked/u],
    ['invalid item',main,x=>x.replace('<w15:repeatingSectionItem/>','<w:richText/>'),0,/unexpected control/u],
    ['missing XML row',store,x=>x.replace('<c:order><c:title>Book</c:title></c:order>',''),0,/exactly one XML element/u],
    ['surplus XML row',store,x=>x.replace('</c:orders>','<c:order><c:title>Extra</c:title></c:order></c:orders>'),0,/exactly one XML element/u],
    ['field end',main,x=>wrap(x,'<w:fldChar w:fldCharType="begin"/>','<w:fldChar w:fldCharType="end"/>'),1,/field crosses.*repeating item/iu],
    ['bookmark start',main,x=>x.replace('<w:r><w:t>Book</w:t></w:r>',m=>'<w:bookmarkStart w:id="981" w:name="Orders"/>'+m)
      .replace('<w:r><w:t>Pen</w:t></w:r>',m=>m+'<w:bookmarkEnd w:id="981"/>'),0,/bookmark crosses.*repeating item/iu],
    ['comment end',main,x=>x.replace('<w:r><w:t>Book</w:t></w:r>',m=>'<w:commentRangeStart w:id="982"/>'+m)
      .replace('<w:r><w:t>Pen</w:t></w:r>',m=>m+'<w:commentRangeEnd w:id="982"/>'),1,/comment crosses.*repeating item/iu],
  ];
  for(const [name,part,modify,index,reason] of cases){
    const input=derivative(part,modify),s=open(bound,input);
    try{
      const ast=s.ast(),state=s.state(),group=section(s).contentControlId;
      assert.throws(()=>s.apply(remove(group,index)),e=>{
        assert.match(e.message,reason);
        log.limits.push({name,index,reason:e.message});return true;
      });
      assert.strictEqual(s.ast(),ast);assert.deepEqual(s.state(),state);assert.equal(sha(s.serialize()),sha(input));
    }finally{s.close()}
  }
});

test('WC-160 retain a usable template in a wrapper locked against deletion, including failed two-item batch',()=>{
  const source=derivative(main,lock(8200,'sdtLocked'));
  const s=open(bound,source);
  try{
    const parent=section(s).contentControlId;
    const original=s.ast(),state=s.state();
    assert.equal(section(s).lock,'control');
    assert.throws(()=>s.apply({kind:'document.batch',commands:[remove(parent,1),remove(parent,0)]}),e=>{
      assert.equal(e.commandIndex,1);assert.match(e.message,/保留一条记录作为模板/u);return true;
    });
    assert.strictEqual(s.ast(),original);assert.deepEqual(s.state(),state);
    assert.equal(sha(s.serialize()),sha(source));
    for(const bad of [-1,1.5,2,Number.MAX_SAFE_INTEGER])assert.throws(()=>s.apply(remove(parent,bad)),/out of range/u);
    assert.throws(()=>s.apply(remove(owners(s)[0].contentControlId,0)),/not a repeating section/u);
    s.apply(remove(parent,1));
    const one=s.ast();
    assert.deepEqual(entries(s),[['8201','8211','Book']]);
    assert.equal(section(s).lock,'control');
    assert.throws(()=>s.apply(remove(parent,0)),/保留一条记录作为模板/u);
    assert.strictEqual(s.ast(),one);
    s.apply(insert(parent));
    const nested=controls(s).find(c=>c.type==='plain-text'&&c.repeatingSectionItemIndex===1);
    s.apply({kind:'word.updateContentControl',contentControlId:nested.contentControlId,value:'Replacement'});
    const both=s.ast();
    s.apply(remove(parent,0));
    assert.deepEqual(entries(s).map(i=>i[2]),['Replacement']);
    assert.ok(s.undo());assert.strictEqual(s.ast(),both);
    assert.ok(s.redo());
    const file=join(out,'retained-template.docx');
    writeFileSync(file,s.save());
    const cold=open(file,readFileSync(file));
    try{
      assert.equal(section(cold).lock,'control');assert.deepEqual(entries(cold).map(i=>i[2]),['Replacement']);
      log.limits.push({name:'single-template',batchRolledBack:true,outerLock:'control',replacement:entries(cold)});
    }finally{cold.close()}
  }finally{s.close()}
});
