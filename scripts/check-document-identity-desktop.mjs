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
// Replace content in the workbench, then deliver a previously prepared AST edit.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync, readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';

const sha=data=>createHash('sha256').update(data).digest('hex');
export async function checkSessionDesktop(ctx, options) {
  const {host, project, tree, savedChecklistSamples:out, openOffice, reopenSavedOffice, saveDocument,
    activeDocument, resize, hit, evaluate, ui, until, call, shot, pressEnter, gridValue}=ctx;
  const {name,scope={},surface,initial,show}=options;
  const file=join(project,name), disk=()=>sha(readFileSync(file));
  const data={name,original:disk(),build:sha(readFileSync(join(tree,'tree-lock.json'))),steps:[]};
  const log=(stage,info={})=>{
    data.steps.push({stage,disk:disk(),...info});
    writeFileSync(join(out,'history.json'),JSON.stringify(data,null,2)+'\n');
    console.log('Identity',stage);
  };
  await resize(1620,970);
  await openOffice(name,surface);
  let id=await activeDocument();
  const app=host.runtime;
  const workspace=ctx.workspace?.id??(await app.dispatch('document.status',{id,...scope})).workspaceId;
  const status=()=>app.dispatch('document.status',{id,workspace,...scope});
  const {format}=await status();
  const service=app.tree.startById('mokrew.documents');
  const engine=app.tree.startById('mokrew.document.'+format);
  const entry=()=>service.store.read().documents.find(e=>e.id===id);
  const snapshot=async()=>{
    const {revision,cursor,historyNode,savedNode,version,binding,dirty}=await status();
    return {id,revision,cursor,historyNode,savedNode,version,binding,dirty,history:sha(JSON.stringify(entry().history)),disk:disk()};
  };
  async function invoke(name,input) {
    let result=await app.dispatch('tool.invoke',{...scope,workspace,name,input:{id,...input}});
    if(result.detailResource)result=JSON.parse(app.resources.bytes(result.detailResource).toString('utf8'));
    if(!result.ok) throw new Error(result.text);
    return result.value??JSON.parse(result.text);
  }
  const read=arg=>invoke('document_read',arg);
  const mode=async()=>{
    if ((await status()).mode!=='edit') await hit('edit', 'button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','editing enabled');
  };
  const exists=selector=>evaluate('Boolean('+ui(selector)+')');
  const wait=selector=>until(()=>exists(selector),selector);
  const key=async (key,code,extra={})=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code,...extra});
  };
  const frame=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  async function mutate(label,action) {
    const prev=await snapshot();
    await action();
    await until(async()=>(await status()).revision>prev.revision,label+' committed');
    const state=await snapshot();
    assert.equal(state.disk,data.original);
    assert.notEqual(state.historyNode,prev.historyNode);
    log(label,{state,kind:entry().history[state.cursor-1]?.kind});
    await frame();
  }
  await show(initial);
  await mode();
  const detail=await options.query(read);
  const original=await snapshot();
  const old={command:options.agent(detail),revision:original.revision,requestId:'old-object'};
  if (format==='pptx') old.command={kind:'presentation.setShapeTextCharacters',slideId:detail.slideId,shapeId:detail.shapeId,
    replacements:[{paragraphIndex:0,runIndex:1,expected:'417',text:'4172'}]};
  log('agent-read',{before:original,old,detail});
  let inspect,display,apply,changed;
  if (format==='docx') {
    const paragraphId=detail.id;
    const title=ui(surface+' p[data-paragraph]');
    const paragraph=async id=>(await read({word:{scope:'paragraph',id}})).content.word;
    const control=await paragraph('word:para:E0000001');
    inspect=async()=>{
      const word=await paragraph(paragraphId);
      assert.equal((await paragraph('word:para:E0000001')).text,control.text);
      return {value:word.text,id:paragraphId,runs:word.runs};
    };
    display=show;
    changed='ALPHA 419';
    apply=()=>({kind:'word.editTextSelection',paragraphId,startOffset:8,endOffset:9,text:'9'});
    const select=async(a,b)=>{
      await until(()=>evaluate(title+'?.isContentEditable'),'editable first paragraph');
      await evaluate(`(()=>{
        const p=${title};p.closest('[contenteditable=true]').focus();
        const point=i=>{
          const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
          for(let n;n=walker.nextNode();){if(i<=n.length)return [n,i];i-=n.length;}
          throw new Error('offset outside text');
        };
        getSelection().setBaseAndExtent(...point(${a}),...point(${b}));
      })()`);
      await frame();
    };
    await select(6,9);
    await mutate('delete-range',()=>key('Backspace',8));
    const empty=await inspect();
    assert.equal(empty.value,'ALPHA ');
    log('removed',empty);
    await select(6,6);
    await mutate('insert-same-text',()=>call('Input.insertText',{text:'417'}));
  } else if(format==='xlsx') {
    const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
    const overview=async()=> (await read({xlsx:{scope:'overview'}})).content.xlsx.items;
    const add=async label=>{
      await mutate('create-'+label,async()=>{
        await evaluate(ui('.worksheet-new-tab')+".dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}))");
        const input='.form-popover input[aria-label="工作表名"]';
        await wait(input);
        await evaluate(`(()=>{const e=${ui(input)};e.value=${JSON.stringify(label)};e.dispatchEvent(new Event('input',{bubbles:true}))})()`);
        await hit('create','.form-popover button[type=submit]:not(:disabled)');
      });
      await wait(tab(label));
    };
    await add('Control');
    const control=(await overview()).find(s=>s.name==='Control');
    await mutate('remove-Data',async()=>{
      await evaluate(ui(tab('Data'))+".dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}))");
      await hit('delete Data','[role=menuitem][aria-label="删除工作表"]');
      await hit('confirm deletion','.sheet-tab-dialog[open] button[aria-label="删除"]');
    });
    await until(async()=>!(await exists(tab('Data'))),'tab removed');
    assert.ok(!(await overview()).some(s=>s.name==='Data'));
    await add('Data');
    await hit('select recreated worksheet',tab('Data'));
    await wait(tab('Data')+'[aria-selected=true]');
    const input=async (ref,value)=>{
      await pressEnter('.worksheet-formula > input:first-child',ref);
      await wait('td.worksheet-active-cell[data-cell="'+ref+'"]');
      await mutate('insert-'+ref,()=>pressEnter('.worksheet-formula-input',value));
    };
    await input('A1','417');
    await input('B1','=A1+1');
    inspect=async()=>{
      const sheets=await overview();
      const sheet=sheets.find(s=>s.name==='Data');
      assert.equal(sheets.find(s=>s.name==='Control').id,control.id);
      const cell=async cell=>(await read({xlsx:{scope:'cell',sheetId:sheet.id,cell}})).content.xlsx.cell;
      const a=await cell('A1'), b=await cell('B1');
      assert.equal(b.formula.text,'A1+1');
      assert.equal(b.value,a.value+1);
      return {id:sheet.id,value:a.value,formula:b.formula.text,dependent:b.value};
    };
    assert.notEqual((await inspect()).id,detail.sheetId);
    display=async n=>{await gridValue('Data','A1',String(n));await gridValue('Data','B1',String(n+1))};
    apply=target=>({kind:'sheet.setCell',sheet:target.id,cell:'A1',value:4172});
    changed=4172;
  } else if(format==='pptx') {
    const selection=surface+' [data-slide-shape="'+detail.shapeId+'"]';
    const button=label=>'.document-ribbon:not([hidden]) button[aria-label="'+label+'"]:not(:disabled)';
    const list=async()=> (await read({pptx:{scope:'slide',page:1}})).content.pptx.shapes.items;
    const other=(await list()).filter(sh=>sh.shapeId!==detail.shapeId).map(sh=>[sh.shapeId,sh.name]);
    assert.equal(other.length,3);
    const lookup=async()=>{
      const items=await list();
      const isOther=item=>other.some(([id])=>id===item.shapeId);
      assert.deepEqual(items.filter(isOther).map(sh=>[sh.shapeId,sh.name]),other);
      const shapes=items.filter(sh=>!isOther(sh));
      assert.equal(shapes.length,1);
      const {shapeId}=shapes[0];
      const snapshot=await read({pptx:{scope:'shape',slideId:detail.slideId,shapeId,detail:true}});
      const item=snapshot.content.pptx.shape;
      return {id:item.shapeId,value:item.text,bounds:item.bounds,source:item.sourcePart};
    };
    const originalShape=await lookup();
    inspect=async()=>{
      const current=await lookup();
      assert.deepEqual(current.bounds,originalShape.bounds);
      assert.equal(current.source,originalShape.source);
      return current;
    };
    changed='ALPHA 4172';
    display=async text=>until(()=>evaluate('[...'+ui(surface)+'.querySelectorAll("[data-slide-text-object]")].some(e=>e.textContent.trim()==='+JSON.stringify(text)+')'),'recreated title '+text);
    apply=target=>({kind:'presentation.setShapeTextCharacters',slideId:detail.slideId,shapeId:target.id,
      replacements:[{paragraphIndex:0,runIndex:1,expected:target.value.slice(6),text:'4172'}]});
    // The renderer owns this clipboard for the lifetime of its test window.
    // Store real ClipboardItem objects without touching the user's pasteboard.
    await evaluate(`(() => {
      let data=[];
      Object.defineProperty(navigator,'clipboard',{configurable:true,value:{
        write:async items=>{data=items},read:async()=>data,readText:async()=>data.length?(await data[0].getType('text/plain')).text():''
      }});
    })()`);
    await hit('home','.document-ribbon:not([hidden]) [role=tab][aria-label="开始"]');
    await wait(selection);
    const point=await until(()=>evaluate(`(()=>{
      const node=${ui(selection)};
      if(!node)return;
      const b=node.getBoundingClientRect();
      for (const sx of [.9,.8,.6,.3,.05]) for (const sy of [.8,.15,.5]) {
        const x=b.left+b.width*sx,y=b.top+b.height*sy;
        const e=document.elementFromPoint(x,y);
        if(e?.closest('[data-slide-shape]')===node&&!e.closest('[data-slide-text-offset],button,a'))return {x,y};
      }
    })()`),'empty patch of title');
    for (const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await wait(selection+'.office-active-object');
    await hit('home','.document-ribbon:not([hidden]) [role=tab][aria-label="开始"]');
    await frame();
    await mutate('cut-title',()=>hit('cut',button('剪切')));
    assert.deepEqual((await list()).map(sh=>[sh.shapeId,sh.name]),other);
    await until(()=>evaluate('navigator.clipboard.readText().then(t=>t==="ALPHA 417")'),'native title clipboard');
    log('removed',{originalShape});
    await mutate('paste-title',()=>hit('paste',button('粘贴')));
    await display(initial);
  } else if(format==='pdf') {
    const page='.pdf-stage[data-page="1"]:not([hidden])';
    const title=detail.reply.content.items[0];
    const ribbon='.document-ribbon:not([hidden]) ';
    const point=async at=>{
      for (const type of ['mousePressed','mouseReleased'])
        await call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    };
    const contents=async()=>{
      const items=(await read({pdf:{scope:'text',page:1}})).content.items;
      assert.equal(items.filter(v=>v.text==='CONTROL  /  Native page text').length,1);
      return items.filter(v=>v.text.startsWith('ALPHA'));
    };
    inspect=async()=>{
      const items=await contents();
      assert.equal(items.length,1);
      const [v]=items;
      assert.ok(Math.abs(title.x-v.x)<1 && Math.abs(title.y-v.y)<1,JSON.stringify([title.x,title.y,v.x,v.y]));
      assert.notEqual(v.editTarget.nodeId,title.editTarget.nodeId);
      return {value:v.text,id:v.editTarget.nodeId,target:v.editTarget,x:v.x,y:v.y};
    };
    display=show;
    changed=initial+'2';
    apply=target=>({kind:'pdf.replaceText',pageNumber:1,target:target.target,text:changed});
    await hit('native text controls',ribbon+'[role=tab][aria-label="编辑"]');
    const run='[...document.querySelectorAll('+JSON.stringify(page+' [data-pdf-inline-text-target]')+')].find(v=>v.textContent==='+JSON.stringify(initial)+')';
    const focus=await until(()=>evaluate(`(()=>{
      const node=${run};if(!node)return;
      node.scrollIntoView({block:'center',inline:'nearest'});
      const rect=node.getBoundingClientRect();
      return {x:rect.left+Math.min(12,rect.width*.4),y:rect.top+rect.height/2};
    })()`),'native text target');
    await point(focus);
    await evaluate(run+'.focus()');
    await mutate('delete-title',async()=>{
      await key('Delete',46);
      await hit('confirm delete','[role=menuitem][aria-label="删除文字块"]');
    });
    assert.deepEqual(await contents(),[]);
    await until(()=>evaluate('!'+run),'original text node removed');
    log('removed',{oldTarget:title.editTarget,x:title.x,y:title.y});
    await hit('edit page',ribbon+'[role=tab][aria-label="编辑"]');
    await hit('add at original position',ribbon+'button[aria-label="在页上添加文字"]:enabled');
    await wait('[data-pdf-drawing="text-area"]');
    const position=await evaluate(`(()=>{
      const rect=${ui(page+' .pdf-surface')}.getBoundingClientRect();
      return {x:rect.left+rect.width*${title.x/600},y:rect.top+rect.height*${1-title.y/720}};
    })()`);
    await point(position);
    await until(()=>evaluate('document.activeElement==='+ui(page+' .pdf-inline-text-input')),'new native text entry');
    await call('Input.insertText',{text:initial});
    await mutate('recreate-title',()=>hit('apply native text','.pdf-context:not([hidden]) button[aria-label="应用改字"]:enabled'));
    await display(initial);
  } else throw new Error('Unsupported identity case '+format);
  const same=await inspect();
  assert.equal(same.value,initial);
  await display(initial);
  const replacing=await snapshot();
  log('replacement',{same,replacing});
  await shot('replaced');
  const root=engine.get(id).native.ast();
  await assert.rejects(invoke('document_edit',old),e=>{
    log('rejected',{message:e.message});
    return /修订|过期|版本|失效|重新读取|已变更|变化|revision|stale|changed/iu.test(e.message);
  });
  assert.equal(engine.get(id).native.ast(),root);
  assert.deepEqual(await snapshot(),replacing);
  assert.deepEqual(await inspect(),same);
  const edit=async target=>{
    const state=await snapshot();
    return invoke('document_edit',{revision:state.revision,command:apply(target),requestId:'fresh-'+state.id+'-'+state.revision});
  };
  await edit(same);
  const advance=async(label,expected)=>{
    await display(expected);
    const state=await snapshot(),current=await inspect();
    assert.equal(current.value,expected);
    log(label,{state,current});
  };
  await advance('new-edit',changed);
  for (const [title,expected] of [['撤销',initial],['重做',changed]]) {
    await hit(title,'.office-quick-actions button[aria-label="'+title+'"]:not(:disabled)');
    await advance(title,expected);
  }
  await saveDocument();
  const saved=await snapshot();
  assert.equal(saved.dirty,false);
  assert.notEqual(saved.disk,data.original);
  copyFileSync(file,join(out,name));
  await reopenSavedOffice(name,surface);
  id=await activeDocument();
  assert.notEqual(id,original.id);
  await advance('reopened',changed);
  await mode();
  const next=await snapshot();
  const command=apply(await inspect());
  if(format==='docx')command.text='8';
  else if(format==='xlsx')command.value=4173;
  else if(format==='pptx') command.replacements[0].text='4173';
  else if(format==='pdf') command.text='ALPHA 4173';
  await invoke('document_edit',{revision:next.revision,command});
  await advance('continued',format==='docx'?'ALPHA 418':format==='xlsx'?4173:'ALPHA 4173');
  assert.equal(disk(),saved.disk);
  log('verified',{saved});
}
