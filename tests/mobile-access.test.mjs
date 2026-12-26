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
import { DeviceHost } from '../dist/tree/node_modules/@mokrew/growth.entry/dist/devices.js';
import { Models } from '../dist/tree/node_modules/@mokrew/growth.models/dist/models.js';
import { mobileProjection } from '../dist/tree/node_modules/@mokrew/growth.entry/dist/mobile-preview.js';
import { randomBytes } from 'node:crypto';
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
  const message=session=>({session,text:'hello',requestId:'once-'+session});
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

function fixture(t) {
  const path=fs.realpathSync(fs.mkdtempSync(join(tmpdir(),'mokrew-devices-')));
  t.after(()=>fs.rmSync(path,{recursive:true,force:true}));
  const workspace={id:'work',name:'Shared',path};
  const input={source:{kind:'user'},requestId:'r',text:'question',references:[]};
  const turn={id:'turn',status:'waiting',stage:'tools',input,steps:[{kind:'assistant',text:'',tools:[]}],
    supplements:[],cancelledSupplements:[]};
  const one={id:'one',workspaceId:'work',name:'session',permissionMode:'approval',queue:[],turns:[turn],activeTurnId:turn.id};
  const s={tree:'tree',cursor:{boot:'boot',sequence:1},workspaces:[workspace],sessions:[one],streams:{},
    available:{tools:['file_write','terminal_run','ask_user']},
    templates:[{id:'private',source:'user'},{id:'bundled',source:'bundled',entryVersion:'1'}],
    providers:[{id:'p',name:'host',protocol:'openai-chat',secret:'secret-id',url:'https://hidden.invalid',key:'secret',
      models:[{id:'model',thinking:{levels:['high','low']}}],manualModels:[]}]};
  const calls=[],receipts=new Map();
  const port={files:fs,snapshot:()=>s,run:async(op,args)=>{
    calls.push({op,args});
    if (op==='message.receipt') return receipts.get(args.requestId)??null;
    if (['message.send','goal.set','message.retry'].includes(op)) {
      const sessionId=args.session??one.id;
      const receipt={requestId:args.requestId,sessionId,state:'queued',pendingId:'P1'};
      receipts.set(args.requestId,{sessionId,receipt});
      return receipt;
    }
    if (op==='skill.list') return [{id:'private',scope:'user'},{id:'public',scope:'bundled'}];
    if (op==='skill.show') return {id:args.id,scope:args.id==='public'?'bundled':'user',body:'ok',path:'/private',version:'1'};
    return {};
  }};
  const make=(options=[],workspaceApproval=false)=>{
    const access=new WorkspaceAccess(port,workspace,s.tree,{features:new Set(options),workspaceApproval,tools:new Set(s.available.tools)});
    return (op,args={},role='agent')=>access.call(role,op,args,AbortSignal.timeout(4000));
  };
  return {s,one,turn,path,workspace,calls,port,make,receipts};
}

test('Agent first send, scoped receipt, references, models and bundled content are capability checked',async t=>{
  const {s,make,calls,path,receipts}=fixture(t);
  fs.mkdirSync(join(path,'folder'));
  fs.writeFileSync(join(path,'folder','result.txt'),'ready');
  const call=make(['models','skills','templates']);
  const state=await call('state');
  assert.equal(state.capabilities.firstSend,true);
  assert.ok(state.capabilities.actions.includes('model.use'));
  assert.deepEqual(state.providers[0].models,['model']);
  assert.deepEqual(state.templates.map(it=>it.id),['bundled']);
  assert.doesNotMatch(JSON.stringify(state),/secret|hidden\.invalid|private/);
  assert.deepEqual((await call('skill.list')).items.map(it=>it.id),['public']);
  await assert.rejects(call('skill.show',{id:'private'}));
  await assert.rejects(call('model.use',{provider:'p',modelId:'model'}));
  await assert.rejects(call('model.use',{session:'one',provider:'p',modelId:'model',thinking:{level:'bad'}}));
  await call('model.use',{session:'one',provider:'p',modelId:'model',thinking:{level:'high'}});
  assert.equal(calls.at(-1).args.scope,'session');
  const root=state.workspaces[0].root;
  const list=await call('files.list',{id:root,q:'result'});
  const id=list.items[0].id;
  const args={workspace:'work',mode:'approval',text:'test',requestId:'req1',template:'bundled',templateVersion:'1',
    references:[{kind:'file',id,path:'/untrusted'},{kind:'skill',id:'public',version:'1'}]};
  const result=await call('message.send',args);
  assert.equal(calls.at(-1).args.references[0].path,join(path,'folder','result.txt'));
  assert.deepEqual(result,await call('message.receipt',{requestId:'req1'}));
  assert.deepEqual(result,await call('message.send',args));
  assert.equal(calls.filter(c=>c.op==='message.send').length,1);
  await assert.rejects(call('message.send',{...args,text:'changed'}));
  await assert.rejects(make()('message.receipt',{requestId:'req1'}));
  await assert.rejects(call('message.send',{...args,mode:'full',requestId:'req2'}));
  await assert.rejects(call('message.send',{...args,requestId:'req3'},'chat'));
  receipts.set('unrelated',{sessionId:'other',receipt:{requestId:'unrelated',sessionId:'other'}});
  await assert.rejects(call('message.receipt',{requestId:'unrelated'}));
  fs.writeFileSync(join(path,'folder','result.txt'),'changed');
  await assert.rejects(call('preview.open',{id}));
  await assert.rejects(call('message.send',{...args,requestId:'req4'}));
  s.cursor.boot='new';
  await assert.rejects(call('state'));
});

test('Agent queue, steer, goals, approval scopes and question ownership follow the active turn',async t=>{
  const {one,turn,make,calls,path}=fixture(t);
  const args={session:'one'};
  one.queue.push({...turn.input,pendingId:'queued',pendingVersion:2,text:'private queued input'});
  one.goal={id:'g',status:'active',revision:3,objective:'goal'};
  const tool={id:'op',name:'file_write',input:{env:{KEY:'secret'}},state:'permission',
    authorization:{id:'approval',targets:[{kind:'file',value:join(path,'note')}],directoryTargets:[{kind:'directory',value:path}]}};
  turn.steps[0].tools.push(tool);
  const call=make([],true);
  const state=await call('state',args);
  assert.equal(state.sessions[0].stage,'approval');
  const card=state.messages.find(m=>m.role==='approval');
  assert.deepEqual(card.scopes,['session','workspace']);
  assert.deepEqual(card.ranges,['file','directory']);
  assert.doesNotMatch(card.details,/secret/);
  assert.doesNotMatch(JSON.stringify(await call('state',args,'view')),/private queued input|"approvalId"/);
  const decision={...args,...card,scope:'workspace',target:'directory',decision:'allow'};
  await assert.rejects(make()('approval.resolve',decision));
  await call('approval.resolve',decision);
  assert.equal(calls.at(-1).args.target,'directory');
  tool.binding='plugin';
  await assert.rejects(call('approval.resolve',decision));
  delete tool.binding;
  tool.name='terminal_run';
  await assert.rejects(call('approval.resolve',decision));
  tool.name='ask_user';tool.state='running';delete tool.authorization;
  tool.question={id:'q',questions:[{type:'text',question:'name',options:[]}]};
  await call('question.answer',{...args,turnId:turn.id,requestId:'q',answers:[{text:'test'}]});
  await assert.rejects(call('question.answer',{...args,turnId:'wrong',requestId:'q',answers:[{text:'test'}]}));
  await call('message.send',{...args,text:'steer',requestId:'steer',turnId:turn.id,delivery:'steer'});
  assert.equal(calls.at(-1).args.mode,'steer');
  await call('message.queue',{...args,action:'move',target:state.queue[0],order:state.queueOrder,position:1});
  await assert.rejects(call('message.queue',{...args,action:'move',target:state.queue[0],order:'stale',position:1}));
  await assert.rejects(call('message.queue',{...args,action:'remove',target:{...state.queue[0],version:1}}));
  await call('goal.edit',{...args,goalId:'g',revision:3,objective:'updated'});
  assert.equal(calls.at(-1).args.text,'updated');
  await assert.rejects(call('goal.edit',{...args,goalId:'g',revision:1,objective:'updated'}));
  await assert.rejects(call('session.permissionMode',{...args,mode:'full'}));
});

test('Browser observations expire, remote tools are bound to explicit read-only exports',async t=>{
  const {s,make,port}=fixture(t);
  s.browser=[{id:'page',url:'https://example.org/',backend:'embedded',sessionId:'one'},
    {id:'chrome',url:'https://example.org/',backend:'chrome',sessionId:'one'}];
  let capability='public';
  port.peerExports=()=>[{growth:'test',operation:'describe',capability}];
  port.readExport=async key=>{assert.equal(key,'public');return {text:'ok'}};
  port.observePage=async()=>({url:s.browser[0].url,token:'current',controls:[{label:'Button',selector:'1'}]});
  const call=make(['growth','browser']);
  const args={session:'one',id:'page'};
  await assert.rejects(make()('browser.observe',args));
  await assert.rejects(call('browser.observe',{...args,id:'chrome'}));
  const {viewId}=await call('browser.observe',args);
  const act={...args,viewId,action:'click',selector:'1'};
  await assert.rejects(call('browser.act',{...act,selector:'input'}));
  await call('browser.act',act);
  await assert.rejects(call('browser.act',act));
  const tool={session:'one',id:'test',tool:'describe'};
  assert.equal((await call('growth.invoke',tool)).text,'ok');
  capability='different installation';
  await assert.rejects(call('growth.invoke',tool));
});

test('Remote PDF and image previews never return source bytes',async()=>{
  const png=Buffer.from('89504e470d0a1a0a','hex');
  const canvas={context:async()=>({loadImage:async()=>({width:120,height:80}),
    createCanvas:()=>({getContext:()=>({fillRect(){},drawImage(){}}),encode:async()=>Buffer.from('jpeg projection')})})};
  let closed=0;
  const project=mobileProjection(canvas,()=>({
    open:async({path,isolatedRead})=>{assert.equal(path,undefined);assert.equal(isolatedRead,true)},
    project:async()=>({pageCount:2}),render:async(id,page)=>{assert.equal(page,2);return {bytes:png}},close:()=>closed++,
  }));
  const signal=AbortSignal.timeout(5000);
  const page=await project(Buffer.from('original pdf'),'pdf',1,signal);
  assert.equal(Buffer.from(page.data,'base64').toString(),'jpeg projection');
  assert.equal(page.count,2);
  await assert.rejects(project(Buffer.alloc(0),'pdf',2,signal));
  await assert.rejects(project(Buffer.from('<svg/>'),'png',0,signal));
  assert.equal(closed,2);
});

test('Desktop connects to an authorized peer over the same encrypted protocol without revealing a ticket',async t=>{
  const {port,workspace}=fixture(t);
  const token=()=>randomBytes(32).toString('base64url');
  const peer=token(),host=token(),epoch=token(),ticket=token();
  let publicKey,waiting,deliver;
  const account={
    snapshot:()=>({state:'signed-in',profile:{id:'owner'}}),subscribe:()=>()=>{},
    async deviceRequest(route,data,signal) {
      if (route==='poll') return new Promise((resolve,reject)=>{
        waiting=resolve;
        signal.addEventListener('abort',()=>reject(signal.reason),{once:true});
      });
      if (route==='send') {
        assert.equal(data.ticket,ticket);
        assert.ok(!data.payload.includes('state'));
        return new Promise(resolve=>{deliver=resolve;waiting({...data,peer,role:'agent',proof:token()})});
      }
      if (route==='reply') {deliver({payload:data.payload});return {}}
      if (data.action==='publish') {publicKey=data.publicKey;return {epoch}}
      if (data.action==='connect') return {host,peer,epoch,ticket,publicKey,name:'tablet',role:'agent',until:Date.now()+90000};
      if (data.action==='check') return {role:'agent',own:true};
      return {};
    },
  };
  const publisher=new DeviceHost(account,port),client=new DeviceHost(account,port);
  t.after(()=>{publisher.close();client.close()});
  const signal=AbortSignal.timeout(5000);
  await publisher.manage({action:'publish',mode:'agent',workspace:workspace.id},signal);
  const connected=await client.manage({action:'connect',host},signal);
  assert.ok(!JSON.stringify(connected).includes(ticket));
  const call={action:'remote',op:'state',connection:connected.connection};
  const shared=await client.manage(call,signal);
  assert.equal(shared.workspaces[0].id,workspace.id);
  await assert.rejects(client.manage({...call,op:'provider.set'},signal));
  await client.manage({action:'disconnect',connection:connected.connection},signal);
  await assert.rejects(client.manage(call,signal));
});

test('Removing a provider or manual model protects live tasks and cleans routes and unused credentials',()=>{
  const selected={providerId:'p',modelId:'m'};
  const session={activeTurnId:'t',model:selected,turns:[{id:'t',model:selected,supplements:[]}],queue:[]};
  const provider={id:'p',secret:'credential',manualModels:[{id:'m'}],mediaOverrides:{m:{imageOutput:true}}};
  const state={providers:[provider],activeProviderId:'p',defaultModel:selected,mediaModels:{image:selected},sessions:[session]};
  const removed=[];
  const models=new Models({read:()=>state,write:fn=>fn(state)},{remove:secret=>removed.push(secret)},
    {catalogModels:()=>[{id:'builtin'}]},()=>({}));
  assert.throws(()=>models.remove('p','builtin'));
  assert.throws(()=>models.remove('p','m'));
  assert.throws(()=>models.remove('p'));
  assert.deepEqual(removed,[]);
  delete session.activeTurnId;
  models.remove('p','m');
  assert.deepEqual(provider.manualModels,[]);
  assert.equal(session.model,undefined);
  assert.equal(session.turns[0].model,selected);
  assert.equal(state.mediaModels.image,undefined);
  assert.equal(state.defaultModel,undefined);
  models.remove('p');
  assert.equal(state.activeProviderId,undefined);
  assert.deepEqual(removed,['credential']);
});
