import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,renameSync,statSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx'];
const [source]=fixtures;
const build=()=>readFileSync('dist/tree/tree-lock.sha256','utf8').trim();
const sha=b=>createHash('sha256').update(b).digest('hex');
const modal='dialog.editor-close-dialog[open][data-word-close]';
const menu='.menu[role=menu]';
const label=(s,text)=>s+' button[aria-label='+JSON.stringify(text)+']';
const title=file=>'.tab button.title[aria-label='+JSON.stringify(file)+']';
const paragraph=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
const tag=i=>'〔校稿'+String.fromCharCode(65+i)+'〕';
const files=[source,'巡检乙.docx','巡检丙.docx','巡检丁.docx'];

async function batch(context,key,size){
  const d=localDocxDriver(context);
  const {project,evaluate,call,until,shot,mouseClick,resize,activeDocument,saveDocument,toggleMax,openOffice,passed}=context;
  const guide=assertTestCopy(project,source),path=i=>join(project,files[i]);
  const before=unzipSync(readFileSync(path(0))),names=files.slice(0,size);
  const original=guide.hash,report={build:build(),source:original,names,steps:[]};
  const disk=i=>sha(readFileSync(path(i)));
  for(let i=1;i<size;i++){
    copyFileSync(path(0),path(i));assert.equal(disk(i),original);
    assert.notEqual(statSync(path(i)).ino,statSync(path(0)).ino);
  }
  const ids=[],expected=[],base=[];
  const note=(step,extra={})=>{
    const result={step,...extra};console.log(step,JSON.stringify(result).slice(0,230));
    report.steps.push(result);d.record(key,null,report);
  };
  const tick=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const ui=async()=>evaluate('('+function(selector){
    const dialog=document.querySelector(selector);
    const tabs=Array.from(document.querySelectorAll('.tab[data-document-id]'),tab=>({
      name:tab.querySelector('button.title').ariaLabel,id:tab.dataset.documentId,active:tab.dataset.active==='true',
      dirty:!!tab.querySelector('.tab-dirty:not([hidden])')}));
    const editor=document.querySelector('[data-window=editor]');
    return {tabs,activeTitle:document.querySelector('[data-editor-tabs] .tab[data-active=true] button.title')?.ariaLabel,allTabs:[...document.querySelectorAll('[data-editor-tabs] .tab')].map(t=>t.querySelector('.title')?.ariaLabel),prompt:dialog&&[...dialog.querySelectorAll('li')].map(n=>n.textContent),
      actions:dialog&&[...dialog.querySelectorAll('.actions button')].map(n=>n.ariaLabel),
      active:tabs.find(t=>t.active)?.name??null,surface:!!document.querySelector('.document-body .office-page'),
      workspace:!!document.querySelector('#activity'),empty:!tabs.length?editor?.innerText.slice(0,240):undefined};
  }+')('+JSON.stringify(modal)+')');
  const initial=await ui();
  const snapshot=async(step,open,active,dirty)=>{
    const state=await ui();note(step,{...state,hashes:names.map((_,i)=>disk(i))});
    assert.deepEqual(state.tabs.map(t=>t.name),open.map(i=>files[i]));
    assert.deepEqual(state.allTabs,[...initial.allTabs,...open.map(i=>files[i])]);
    assert.deepEqual(state.tabs.filter(t=>t.dirty).map(t=>t.name),dirty.map(i=>files[i]));
    assert.equal(state.active,files[active]??null);
    assert.equal(state.activeTitle,files[active]??initial.activeTitle);
    assert.deepEqual(state.tabs.map(t=>t.id),open.map(i=>ids[i]));
    assert.ok(state.workspace);assert.equal(state.prompt,null);
    await shot(key+'-'+step);
    return state;
  };
  await resize(1740,1000);
  await evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}))');
  const add=async(i,mode='dirty')=>{
    if(i>0)await toggleMax(false);
    await d.scenario(files[i]);await tick();ids[i]=await activeDocument();
    const w=await d.word(),p=w.blocks[1],s=paragraph(p);
    base[i]={text:p.text,style:p.styleId,size:p.runs[0].fontSize};
    expected[i]=p.text;
    if(mode!=='clean'){
      const offset=p.text.length;
      await d.clickGlyph(s,offset);await d.select(s,s,offset,offset);await d.typing(tag(i));
      const changed=p.text+tag(i);
      await d.expect(s,changed);await until(async()=>(await d.status()).dirty,'dirty '+i);
      await d.roundtrip(x=>x.blocks[1].text===p.text,x=>x.blocks[1].text===changed);
      expected[i]=changed;
      if(mode==='saved')await saveDocument();
    }
    await until(async()=>(await ui()).tabs.find(t=>t.id===ids[i])?.dirty===(mode==='dirty'),'tab marker '+i);
    assert.equal(disk(i)===original,mode!=='saved');
    note('open-'+i,{id:ids[i],file:files[i],mode,marker:mode==='clean'?undefined:tag(i),undoRedo:mode!=='clean',hash:disk(i),ui:await ui()});
  };
  const right=async(i,step)=>{
    const selector=title(files[i]);await d.observe(selector);
    const point=await evaluate('('+function(s){
      const t=document.querySelector(s);t.scrollIntoView({block:'nearest',inline:'nearest',behavior:'instant'});
      const box=t.getBoundingClientRect();return {x:box.x+box.width/2,y:box.y+box.height/2};
    }+')('+JSON.stringify(selector)+')');
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await d.observe(label(menu,'关闭其他'));await tick();
    const options=await evaluate('('+function(m){
      const p=document.querySelector(m);
      return {target:p.querySelector('.menu-label').textContent,
        commands:Object.fromEntries([...p.querySelectorAll('button')].map(b=>[b.ariaLabel,!b.disabled]))};
    }+')('+JSON.stringify(menu)+')');
    note(step,{point,options,ui:await ui()});assert.equal(options.target,files[i]);
    if(!options.commands['取消固定'])assert.ok(options.commands['关闭']&&options.commands['关闭全部']);
    await shot(key+'-'+step);return options.commands;
  };
  const run=async(caption)=>mouseClick(label(menu,caption)+':enabled');
  const reply=async(i,choice,step,open)=>{
    await until(async()=>(await ui()).prompt?.[0]===files[i],'one prompt for '+files[i]);await tick();
    const state=await ui();note(step,{choice,...state,hashes:names.map((_,j)=>disk(j))});
    assert.deepEqual(state.prompt,[files[i]]);assert.deepEqual(state.actions,['不保存','取消','保存']);
    assert.deepEqual(state.tabs.map(t=>t.name),open.map(j=>files[j]));await shot(key+'-'+step);
    await mouseClick(label(modal+' .actions',choice));
    if(choice==='取消')await until(async()=>!(await ui()).prompt,'cancel');
    else await until(async()=>!(await ui()).tabs.some(t=>t.id===ids[i]),'remove tab '+i);
    await tick();
  };
  const inspect=async(i,saved)=>{
    const bytes=readFileSync(path(i)),parts=unzipSync(bytes),xml=strFromU8(parts['word/document.xml']);
    const changes=Object.keys({...before,...parts}).filter(k=>!parts[k]||!before[k]||!Buffer.from(parts[k]).equals(before[k]));
    assert.deepEqual(changes,saved?['word/document.xml']:[]);
    assert.equal(sha(bytes)===original,!saved);
    for(let j=0;j<size;j++)assert.equal(xml.includes(tag(j)),j===i&&saved);
    note('disk-'+i,{file:files[i],saved,changes,hash:sha(bytes)});
  };
  const verify=async(i,saved)=>{
    await inspect(i,saved);
    // Match reopenSavedOffice. The saved runtime document can outlive
    // the tab. Release only its clean cache after independently checking disk.
    if(saved)await context.host.runtime.dispatch('document.discard',{id:ids[i]});
    const exists=await evaluate('Boolean(document.querySelector("[data-window=editor] .dock-nav-menu"))');
    if(exists)await toggleMax(false);
    if(!await evaluate('Boolean(document.querySelector(".file-list"))'))await mouseClick('#activity [data-rail-view=files]');
    await openOffice(files[i],'.office-page');await tick();
    const id=await activeDocument();assert.notEqual(id,ids[i]);
    const p=(await d.word()).blocks[1],target=saved?expected[i]:base[i].text;
    assert.equal(p.text,target);assert.equal(p.styleId,base[i].style);assert.equal(p.runs[0].fontSize,base[i].size);
    await d.expect(paragraph(p),target);assert.equal((await d.status()).dirty,false);
    note('cold-'+i,{file:files[i],prior:ids[i],id,marker:saved?tag(i):null,style:p.styleId,size:p.runs[0].fontSize});
    await shot(key+'-cold-'+i);
  };
  const live=async i=>{
    if((await ui()).active!==files[i])await mouseClick(title(files[i]));
    await until(async()=>await activeDocument()===ids[i],'tab retained '+i);await d.observe('.document-body .office-page');
    const p=(await d.word()).blocks[1];assert.equal(p.text,expected[i]);await d.expect(paragraph(p),expected[i]);
    note('live-'+i,{file:files[i],id:ids[i],text:p.text,dirty:(await d.status()).dirty});
  };
  const finish=id=>{
    guide.check();report.finishBuild=build();d.record(key,source,report);passed(id);
  };
  return {add,run,right,reply,verify,snapshot,inspect,live,finish,ui,d,note};
}

export async function checkNativeIdentity(context){
  const key='nativeFileIdentity';
  const {runNativeMenu}=await import('./check-docx-menu-pages-desktop.mjs');
  await runNativeMenu(context,key,async(send,rows,helper)=>{
    const {add,ui,d,note,inspect,snapshot,run,right,reply,finish}=await batch(context,key,2);
    const {call,activeDocument,evaluate,until,project,shot}=context;
    const ids=[],points=[];
    // Check receipt independently of the visible result. Choosing an
    // already active recent document deliberately keeps its current view.
    await evaluate('window.fileIdentityMenu=[];window.mokrew.onWordMenu((_token,version,index)=>window.fileIdentityMenu.push([version,index]));true');
    const press=async(...args)=>{
      const n=await evaluate('window.fileIdentityMenu.length');
      await send(...args);
      await until(()=>evaluate('window.fileIdentityMenu.length==='+ (n+1)),'native command received '+args[1]);
      note('native command',{group:args[0],title:args[1],events:await evaluate('window.fileIdentityMenu')});
    };
    const position=async(i,offset)=>{
      const p=(await d.word()).blocks[1];
      const s=paragraph(p);
      await d.clickGlyph(s,offset);await d.select(s,s,offset,offset);
      const point=await d.cursor();
      assert.equal(point.id,p.id);assert.equal(point.offset,offset);assert.ok(point.visible);
      ids[i]=await activeDocument();points[i]=point;
      note('file position',{i,point,id:ids[i]});
    };
    const recent=()=>rows('文件').map(r=>r.route[1]).filter(s=>/^[12] /u.test(s));
    const open=()=>rows('工作区').map(r=>[r.route[1],r.checked,r.enabled]);
    const check=async(i,stage,count=2)=>{
      await helper('document/focus');
      const title=files[i]+' · mokrew';
      const names=files.slice(0,count);
      const order=[i,1-i].slice(0,ids.length).map((n,index)=>(index+1)+' '+files[n]);
      const workspace=names.map(name=>[name,name===files[i],true]);
      await until(async()=>{
        if(await activeDocument()!==ids[i])return false;
        return JSON.stringify(open())===JSON.stringify(workspace)&&JSON.stringify(recent())===JSON.stringify(order)&&
          await evaluate('document.title')===title;
      },stage+' menu, title, recent order and document identity').catch(async error=>{
        note(stage+' timeout',{recent:recent(),workspace:open(),tabs:await ui(),id:await activeDocument(),
          title:await evaluate('document.title'),commands:await evaluate('window.fileIdentityMenu||[]'),
          focus:await evaluate('({active:document.hasFocus(),dialog:!!document.querySelector("dialog[open]"),element:document.activeElement?.className})')});
        throw error;
      });
      await d.observe('.document-body .office-page');
      await until(async()=>{
        const p=await d.cursor();
        return p?.id===points[i].id&&p.offset===points[i].offset&&p.visible;
      },stage+' restore editable insertion point');
      const point=await d.cursor(),tabs=await ui(),status=await d.status();
      const {targetInfo}=await call('Target.getTargetInfo');
      note(stage,{recent:recent(),workspace:open(),point,tabs,title:targetInfo.title,id:status.id});
      assert.equal(targetInfo.title,title);assert.equal(tabs.active,files[i]);
      assert.equal(status.id,ids[i]);assert.equal(status.path,join(project,files[i]));assert.ok(status.dirty);
      assert.deepEqual(tabs.tabs.map(t=>t.id),ids.slice(0,count));
      assert.deepEqual(point,points[i]);
      const p=(await d.word()).blocks[1];assert.ok(p.text.endsWith(tag(i)));
      await shot('native-identity-'+stage);
      // An edit, a page focus and a tab switch can each replace the native
      // menu. Do not start an AX traversal across two menu generations.
      const path=join(context.savedChecklistSamples,'menu-items.json');
      let generation,stableSince;
      await until(async()=>{
        const stamp=statSync(path).mtimeMs;
        if(stamp!==generation) {generation=stamp;stableSince=performance.now();return false}
        return performance.now()-stableSince>=200&&await evaluate('document.hasFocus()')&&
          JSON.stringify(open())===JSON.stringify(workspace)&&JSON.stringify(recent())===JSON.stringify(order);
      },stage+' stable foreground menu');

    };
    await add(0);await position(0,4);await check(0,'first',1);
    await add(1);await position(1,11);await check(1,'second');
    for(const i of [0,1]){
      await press('工作区',files[i],{[files[i]]:false,[files[1-i]]:true});
      await check(i,'workspace-'+i);
    }
    await press('文件','1 '+files[1]);
    await check(1,'current');

    for(const i of [0,1]){
      await press('文件','2 '+files[i]);
      await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
      note('after recent '+i,{id:await activeDocument(),tabs:await ui(),recent:recent(),workspace:open(),title:await evaluate('document.title'),notice:await evaluate('document.getElementById("notice").textContent')});
      await check(i,'recent-'+i);
    }
    await right(1,'close-second');await run('关闭');await reply(1,'保存','save-second',[0,1]);
    await check(0,'first-again',1);await inspect(1,true);
    const path=join(project,files[1]),moved=path+'.moved';
    renameSync(path,moved);
    try{
      await press('文件','2 '+files[1]);
      const feedback=await until(()=>evaluate('document.getElementById("notice").textContent||false'),'missing recent file');
      note('missing file',{feedback,point:await d.cursor()});
      assert.equal(feedback,'文件已移走或无法读取。');
      await check(0,'missing',1);
    }finally{renameSync(moved,path)}
    await inspect(1,true);await inspect(0,false);
    await snapshot('only-first',[0],0,[0]);finish('UI-N029');
    context.passed('UI-N124');
  });
}

export async function checkSingle(context){
  const {add,run,right,reply,snapshot,live,inspect,finish}=await batch(context,'z033',2);
  await add(0);await add(1);
  await snapshot('before',[0,1],1,[0,1]);
  const options=await right(0,'menu');assert.ok(options['关闭其他']&&options['关闭右侧']);
  await run('关闭');await reply(0,'取消','cancel',[0,1]);
  await snapshot('return',[0,1],1,[0,1]);await live(1);await live(0);
  await inspect(0,false);await inspect(1,false);finish('UI-Z033');
}

export async function checkOther(context){
  const {add,run,right,reply,snapshot,live,inspect,verify,finish,d}=await batch(context,'z034',4);
  await add(0);
  const only=await right(0,'single');assert.equal(only['关闭其他'],false);assert.equal(only['关闭右侧'],false);
  await d.press('Escape','Escape',27);
  await add(1,'saved');await add(2);await add(3);
  await snapshot('before',[0,1,2,3],3,[0,2,3]);
  await right(2,'menu');await run('关闭其他');
  await reply(0,'保存','save-first',[0,1,2,3]);
  await reply(3,'取消','cancel-last',[2,3]);
  await snapshot('after-cancel',[2,3],3,[2,3]);await live(3);await live(2);
  await inspect(0,true);await inspect(1,true);await inspect(2,false);await inspect(3,false);
  await right(2,'retry');await run('关闭其他');await reply(3,'不保存','discard-last',[2,3]);
  await snapshot('kept',[2],2,[2]);await live(2);
  await verify(0,true);await verify(1,true);await verify(3,false);
  finish('UI-Z034');
}

export async function checkAll(context){
  const {add,run,right,reply,snapshot,live,verify,inspect,finish}=await batch(context,'z036',3);
  await add(0);await add(1);await add(2);
  await snapshot('before',[0,1,2],2,[0,1,2]);
  await right(1,'menu');await run('关闭全部');
  await reply(0,'保存','save-first',[0,1,2]);
  await reply(1,'不保存','discard-second',[1,2]);
  await reply(2,'取消','cancel-third',[2]);
  await snapshot('after-cancel',[2],2,[2]);await live(2);
  await inspect(0,true);await inspect(1,false);await inspect(2,false);
  await right(2,'retry');await run('关闭全部');await reply(2,'保存','save-third',[2]);
  const end=await snapshot('empty',[],null,[]);assert.equal(end.surface,false);
  await verify(0,true);await verify(1,false);await verify(2,true);
  finish('UI-Z036');
}


async function withPins(context,key,size=4){
  const controls=await batch(context,key,size),{ui,d,run,right}=controls;
  const {evaluate,until,mouseClick}=context;
  const tick=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const order=async indices=>{
    const names=indices.map(i=>files[i]);
    await until(async()=>JSON.stringify((await ui()).tabs.map(t=>t.name))===JSON.stringify(names),'visible document order '+names.join(' / '));
  };
  const switchPin=async(i,pin,step,others=false,rightward=false)=>{
    const options=await right(i,step),command=pin?'固定标签':'取消固定';
    assert.equal(options[command],true);assert.ok(!((pin?'取消固定':'固定标签') in options));
    if(!pin){
      assert.equal(options['关闭'],false);assert.equal(options['关闭其他'],others);
      assert.equal(options['关闭右侧'],rightward);assert.equal(options['关闭全部'],others);
    }
    await run(command);await tick();await pinState(i,pin,step+'-state');
  };
  const pinState=async(i,pin,step)=>{
    // Inactive tabs expose their close button on hover or keyboard focus.
    if(!pin){
      await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await context.mousePoint(title(files[i]))});
      await tick();
    }
    const state=await evaluate('('+function(selector){
      const node=document.querySelector(selector).closest('.tab');
      const visible=b=>!!b&&!!b.getClientRects().length&&getComputedStyle(b).visibility!=='hidden'&&Number(getComputedStyle(b).opacity)>0;
      const icon=node.querySelector('button[aria-label=取消固定]');
      const close=node.querySelector('button[aria-label=关闭]');
      return {file:node.querySelector('.title').ariaLabel,id:node.dataset.documentId,pinned:node.hasAttribute('data-word-pinned'),
        pinButton:visible(icon),icon:icon?.querySelector('.icon')?.style.getPropertyValue('--icon'),closeButton:visible(close),dirty:!!node.querySelector('.tab-dirty:not([hidden])')};
    }+')('+JSON.stringify(title(files[i]))+')');
    controls.note(step,{state,ui:await ui()});
    assert.equal(state.file,files[i]);assert.equal(state.pinned,pin);assert.equal(state.pinButton,pin);
    assert.equal(state.closeButton,!pin);assert.equal(state.dirty,true);
    if(pin)assert.match(state.icon,/\/pin\.svg/);
    await context.shot(key+'-'+step);
  };
  const move=async(i,to,indices,step)=>{
    const before=await ui();
    const result=await evaluate('('+function(a,b){
      const source=document.querySelector(a).closest('.tab'),target=document.querySelector(b).closest('.tab');
      const dataTransfer=new DataTransfer();
      const dispatch=(el,type)=>{
        const r=el.getBoundingClientRect(),clientX=r.x+r.width/2,clientY=r.y+r.height/2;
        const hit=el.contains(document.elementFromPoint(clientX,clientY));
        const event=new DragEvent(type,{bubbles:true,cancelable:true,dataTransfer,clientX,clientY});
        el.dispatchEvent(event);return {type,clientX,clientY,hit,accepted:event.defaultPrevented};
      };
      const steps=[dispatch(source,'dragstart'),dispatch(target,'dragenter'),dispatch(target,'dragover'),dispatch(target,'drop')];
      dispatch(source,'dragend');
      return {name:dataTransfer.getData('text/plain'),steps};
    }+')('+[i,to].map(n=>JSON.stringify(title(files[n]))).join(',')+')');
    await tick();const after=await ui();controls.note(step,{before,after,result});
    assert.equal(result.name,files[i]);assert.ok(result.steps.every(s=>s.hit));
    assert.ok(result.steps.slice(-2).every(s=>s.accepted));
    assert.equal(before.active,after.active);
    await order(indices);await context.shot(key+'-'+step);
  };
  const clearIcon=async(i,step)=>{
    await mouseClick('.tab[data-word-pinned]:has(button.title[aria-label='+JSON.stringify(files[i])+']) button[aria-label=取消固定]');
    await tick();await pinState(i,false,step);
  };
  const closeRight=async(i,enabled,step)=>{
    const options=await right(i,step);
    assert.equal(options['关闭右侧'],enabled);
    if(enabled)await run('关闭右侧');
    else await d.press('Escape','Escape',27);
    await tick();
  };
  return {...controls,order,switchPin,pinState,move,clearIcon,closeRight};
}

// Z026 separately verifies the Finder selection. Keep this check in-app.
export async function checkTabContext(context){
  const {add,right,run,d,ui,reply,note,live,inspect,verify,snapshot,switchPin,finish}=await withPins(context,'tab-context',2);
  const {until,mouseClick,evaluate,waitForFolder,project}=context;
  await add(0);await add(1);
  const before=await snapshot('two-drafts',[0,1],1,[0,1]);
  const commands=['保存','另存为','打开文件位置','输出转换','历史版本','属性','固定标签','在新文稿窗口中打开','关闭','关闭其他','关闭右侧','关闭全部'];
  for(const i of [1,0]){
    const path=join(project,files[i]);
    const options=await right(i,'target-'+i);
    assert.deepEqual(Object.keys(options),commands);
    assert.deepEqual(Object.values(options),commands.map(name=>name!=='关闭右侧'||i===0));
    const unchanged=async()=>{
      const current=await ui();
      assert.deepEqual(current.tabs,before.tabs);assert.equal(current.active,files[1]);
    };
    const close=async(s,text='关闭')=>{
      await mouseClick(label(s,text));
      await until(()=>evaluate('!document.querySelector('+JSON.stringify(s)+')'),'dismiss '+s);
      await unchanged();
    };
    await run('另存为');await waitForFolder(project);
    const picker=d.picker+' .path-picker-details input';await d.observe(picker);
    const name=await evaluate('document.querySelector('+JSON.stringify(picker)+').value');
    note('save as '+i,{name});assert.equal(name,files[i]);
    await close(d.picker,'取消');
    for(const [command,panel] of [['属性','.word-file-details[open]'],['历史版本','.word-file-versions[open]']]){
      await right(i,command+'-'+i);await run(command);
      await d.observe(panel+' dt');
      const data=await evaluate('Object.fromEntries([...document.querySelectorAll('+JSON.stringify(panel+' dt')+')].map(dt=>[dt.innerText,dt.nextElementSibling.innerText]))');
      note(command,{i,data});assert.equal(data[command==='属性'?'位置':'文件来源'],path);
      await close(panel);
    }
    await right(i,'conversion-'+i);
    await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await context.mousePoint(label(menu,'输出转换'))});
    await d.observe(label(menu,'转换为图片'));await run('转换为图片');
    const pane='.word-print-preview[data-word-image-export][open]';
    await d.observe(pane+' [data-word-print-export-images]:enabled');
    const result=await evaluate('('+function(pane){
      const node=document.querySelector(pane);
      return {source:node.querySelector('.word-image-source').title,text:node.querySelector('.word-print-sheets .word-print-paper').innerText};
    }+')('+JSON.stringify(pane)+')');
    note('image preview',{i,result});assert.equal(result.source,path);
    assert.ok(result.text.includes(tag(i))&&!result.text.includes(tag(1-i)));
    await close(pane);
    await switchPin(i,true,'pin-'+i);
    await switchPin(i,false,'unpin-'+i,true,i===0);
    await unchanged();
    await right(i,'close-'+i);await run('关闭');await reply(i,'取消','keep-'+i,[0,1]);
    await unchanged();
  }
  for(const [i,command,target] of [[1,'关闭其他',0],[0,'关闭右侧',1],[1,'关闭全部',0]]){
    await right(i,command);await run(command);await reply(target,'取消',command+'-cancel',[0,1]);
    assert.deepEqual((await ui()).tabs,before.tabs);
  }
  await right(0,'save-background');await run('保存');
  await until(async()=>!(await ui()).tabs[0].dirty,'only background saved');
  await inspect(0,true);await inspect(1,false);await snapshot('after-save',[0,1],1,[1]);
  await right(1,'close-active');await run('关闭');await reply(1,'保存','save-active',[0,1]);
  await snapshot('survivor',[0],0,[]);await live(0);
  await inspect(0,true);await inspect(1,true);
  await right(0,'close-last');await run('关闭');
  await until(async()=>!(await ui()).tabs.length,'last document closed');
  await snapshot('empty',[],null,[]);await verify(0,true);await verify(1,true);
  finish('UI-F005');
}

export async function checkPin(context){
  const {add,run,right,reply,order,live,switchPin,pinState,move,clearIcon,closeRight,snapshot,verify,finish,inspect}=await withPins(context,'z031');
  for(let i=0;i<4;i++)await add(i);
  await live(0);await snapshot('before',[0,1,2,3],0,[0,1,2,3]);
  await switchPin(1,true,'pin');
  await move(1,3,[0,2,3,1],'move-pin');
  await pinState(1,true,'moved');
  await closeRight(2,true,'right');
  await reply(3,'保存','right-save',[0,2,3,1]);await order([0,2,1]);
  await snapshot('right-kept',[0,2,1],0,[0,2,1]);await pinState(1,true,'after-right');
  await right(0,'others');await run('关闭其他');
  await reply(2,'不保存','others-discard',[0,2,1]);await order([0,1]);
  await snapshot('others-kept',[0,1],0,[0,1]);await pinState(1,true,'after-others');
  const all=await right(0,'all');assert.equal(all['关闭其他'],false);assert.equal(all['关闭右侧'],false);
  await run('关闭全部');
  await reply(0,'保存','all-save',[0,1]);await order([1]);
  await snapshot('all-kept',[1],1,[1]);await pinState(1,true,'after-all');await live(1);
  await clearIcon(1,'icon-cleared');await switchPin(1,true,'repin');
  await switchPin(1,false,'menu-cleared');await live(1);await inspect(1,false);
  await verify(0,true);await verify(2,false);await verify(3,true);
  finish('UI-Z031');
}

export async function checkRight(context){
  const {add,reply,order,live,switchPin,pinState,move,closeRight,snapshot,verify,finish,inspect}=await withPins(context,'z035');
  for(let i=0;i<4;i++)await add(i,i===3?'saved':'dirty');
  await live(0);await switchPin(1,true,'pin');
  await move(1,3,[0,2,3,1],'move-pin');
  await move(0,1,[2,3,1,0],'target-last');
  await closeRight(0,false,'last-disabled');
  await snapshot('last-kept',[2,3,1,0],0,[2,1,0]);
  await move(0,3,[2,0,3,1],'target-middle');
  await closeRight(0,true,'middle');
  await order([2,0,1]);
  await snapshot('middle-kept',[2,0,1],0,[2,0,1]);await inspect(3,true);
  await closeRight(0,false,'only-pinned-disabled');await pinState(1,true,'pin-kept');
  await move(0,2,[0,2,1],'target-first');
  await closeRight(0,true,'first');
  await reply(2,'保存','save-right',[0,2,1]);await order([0,1]);
  await snapshot('first-kept',[0,1],0,[0,1]);await pinState(1,true,'pin-final');
  await live(0);await live(1);await inspect(0,false);await inspect(1,false);
  await verify(2,true);await verify(3,true);
  finish('UI-Z035');
}
