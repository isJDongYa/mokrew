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
import assert from 'node:assert/strict';
import test from 'node:test';
import * as fs from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { WorkspaceAccess } from '../dist/tree/node_modules/@mokrew/growth.entry/dist/mobile-access.js';

test('each mobile viewer gets handles and sessions scoped to one workspace and one runtime',async t=>{
  const root=fs.realpathSync(fs.mkdtempSync(join(tmpdir(),'mokrew-scope-')));
  t.after(()=>fs.rmSync(root,{recursive:true,force:true}));
  const w={id:'visible',name:'Shared',path:join(root,'work')};
  fs.mkdirSync(w.path);
  fs.writeFileSync(join(w.path,'hello.txt'),'hello');
  fs.writeFileSync(join(w.path,'.env'),'private');
  fs.writeFileSync(join(root,'outside.txt'),'elsewhere');
  const session=(id,workspaceId,permissionMode)=>({id,workspaceId,permissionMode,turns:[],queue:[]});
  const state={tree:'first',streams:{},providers:[{key:'secret'}],workspaces:[w,{id:'another',name:'other'}],sessions:[
    session('one',w.id,'read-only'),session('two',w.id,'approval'),session('three',w.id,'full'),
    session('hidden','another','read-only'),
  ]};
  const calls=[];
  const port={files:fs,snapshot:()=>state,run:async(op,args)=>{
    calls.push({op,args});
    return op==='session.new'?{id:'new'}:{sessionId:args.session,state:'queued'};
  }};
  const make=()=>{
    const access=new WorkspaceAccess(port,w,state.tree);
    return (role,op,args={})=>access.call(role,op,args,new AbortController().signal);
  };
  const first=make(), second=make();
  const view=await first('view','state');
  assert.deepEqual(view.sessions.map(row=>row.id),['one','two','three']);
  assert.deepEqual(view.providers,[]);
  assert.equal(view.workspaces.length,1);
  const id=view.workspaces[0].root;
  const list=await first('view','files.list',{id});
  assert.deepEqual(list.items.map(item=>item.name),['hello.txt']);
  const file=list.items[0];
  assert.equal((await first('view','preview.open',file)).text,'hello');
  await assert.rejects(second('view','preview.open',file));
  await assert.rejects(first('agent','preview.open',{id:join(root,'outside.txt')}));
  if (process.platform!=='win32') {
    fs.unlinkSync(join(w.path,file.name));
    fs.symlinkSync(join(root,'outside.txt'),join(w.path,file.name));
    await assert.rejects(first('view','preview.open',file));
  }
  const message=session=>({session,text:'hello',requestId:'once'});
  await assert.rejects(first('view','session.new',{workspace:w.id}));
  await assert.rejects(first('chat','message.send',message('two')));
  await assert.rejects(first('agent','message.send',message('hidden')));
  await assert.rejects(first('agent','message.send',message('three')));
  await assert.rejects(first('agent','provider.set'));
  await assert.rejects(first('agent','files.export',file));
  await assert.rejects(first('chat','approval.resolve',{session:'one',turnId:'a',decision:'allow'}));
  assert.deepEqual(calls,[]);
  await first('chat','session.new',{workspace:w.id,permissionMode:'full'});
  await first('agent','session.new',{workspace:w.id,permissionMode:'full'});
  assert.deepEqual(calls.map(x=>x.args.permissionMode),['read-only','approval']);
  await first('chat','message.send',message('one'));
  await first('agent','message.send',message('two'));
  state.tree='replacement';
  await assert.rejects(first('agent','state'));
  await assert.rejects(first('view','files.list',{id}));
});
