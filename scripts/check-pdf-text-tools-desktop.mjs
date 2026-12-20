import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {editReady,page,tool,action} from './check-pdf-core-metrics-desktop.mjs';
import {compactPdfEditor,gesture,glyph,key,historyStep,openText,theme} from './check-pdf-local-desktop.mjs';

const file='pdf-ui-visual-native-backgrounds-20261210.pdf';
export const fixtures=[file];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const menu='.pdf-text-style-menu input[role=combobox]';
const toolbar=name=>'.document-ribbon '+action(name);
const summary='.pdf-text-appearance-summary';
const target='.document-body.pdf-document';
const toggle=key=>'.document-ribbon button[data-pdf-style-toggle="'+key+'"]';

export function profile(ctx,compact) {
  const {evaluate,ui,shot,savedChecklistSamples}=ctx;
  const events=[];
  const checkSize=async()=>{
    if(compact)await compactPdfEditor(ctx);
    const [width,height,editor]=await evaluate(`[innerWidth,innerHeight,${ui('[data-window="editor"] .document-pane')}.getBoundingClientRect().width]`);
    console.log('window',width,height,editor);
    if(compact)assert.ok(Math.abs(editor-416)<2,'416 DIP');
    else assert.deepEqual([width,height],[1460,980]);
  };
  const record=async (name,where,details={})=>{
    const view=await evaluate(`(()=>{
      const pane=${ui('[data-window=editor] .document-pane')},focus=document.activeElement;
      const describe=e=>e && [e.tagName,e.getAttribute('aria-label'),e.className?.baseVal??e.className];
      const point=${JSON.stringify(where)??'null'};
      const caption=${ui('.pdf-page-status')}?.textContent;
      const slot=document.querySelector('.pdf-stage[data-page="'+(parseInt(caption,10)||1)+'"]');
      return {window:[innerWidth,innerHeight],scale:devicePixelRatio,pane:pane.getBoundingClientRect().width,
        theme:document.documentElement.dataset.theme,zoom:${ui('.pdf-zoom-status')}?.textContent,
        tool:${ui(target)}?.dataset.pdfTool,focus:describe(focus),hit:point&&describe(document.elementFromPoint(point.x,point.y)),
        page:slot?.dataset.page,caption,
        selection:getSelection().toString(),run:${ui('.pdf-context-range')}?.textContent};
    })()`);
    const id=await ctx.activeDocument();
    const status=await ctx.host.runtime.dispatch('document.status',{id});
    const damaged=(details.file??details.source)==='partially-damaged-scan.pdf' && view.page==='1' &&
      await evaluate('Boolean('+ui('.pdf-stage[data-page="1"] .pdf-page-error')+')');
    const projection=await ctx.host.runtime.dispatch('document.preview',{id,page:Number(view.page)||1}).catch(error=>{
      if(!damaged||!error.message.includes('15 0 R'))throw error;
      return {error:error.message};
    });
    // A conversion test opens the published DOCX, XLSX or PPTX in its
    // native editor. Those previews have no PDF pages or PDF AST revision.
    const page=projection.content?.pages?.[0];
    if(!page && !projection.error)assert.match(details.name??details.file??details.source,/\.(docx|xlsx|pptx)$/i);
    events.push({name,view,id,revision:status.revision,ast:projection.content?.astRevision,pageNumber:page?.pageNumber,
      rotation:page?(page.rotation??0):undefined,pageError:projection.error,cursor:status.cursor,dirty:status.dirty,where,details});
    writeFileSync(join(savedChecklistSamples,'trace.json'),JSON.stringify(events,null,2));
    await shot('pdf-tools-'+name);
  };
  return {record,checkSize};
}
async function check(ctx,compact) {
  const {hit,evaluate,ui,call,until,host,activeDocument,shot,project,savedChecklistSamples}=ctx;
  const path=join(project,file);
  const baseline=readFileSync(path);
  const {record,checkSize}=profile(ctx,compact);
  await editReady(ctx,file,1);
  await checkSize();
  const query=async()=> (await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content;
  const chars=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true});
    return content.pages[0].textItems.filter(r=>Math.abs(r.y-264)<.01).sort((a,b)=>a.x-b.x)
      .flatMap(row=>[...row.text].map(character=>({character,size:row.fontSize,bold:!!row.editorAppearance.bold,
        italic:!!row.editorAppearance.italic,color:row.editorAppearance.color,font:row.fontName})));
  };
  const cursor=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const before=await chars();
  assert.equal(before.map(x=>x.character).join(''),'Plain BOLD Italic');
  const select=async(a,b,c,d,word)=>{
    const point=await glyph(ctx,a,b);
    await gesture(ctx,point,await glyph(ctx,c,d),true);
    await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(word)),'select '+word);
    return point;
  };
  const mixed=await select('BOLD ',0,'Italic',4,'BOLD Ital');
  const endpoints=()=>evaluate(`(()=>{
    const r=getSelection();
    return [r.anchorNode?.textContent,r.anchorOffset,r.focusNode?.textContent,r.focusOffset,r.toString()];
  })()`);
  const beforeMenu=await endpoints();
  await until(()=>evaluate(`['family','size','bold','italic','color'].every(p=>
    ${ui(summary)}?.querySelector('[data-pdf-text-style="'+p+'"][data-pdf-mixed]'))`),'mixed selection');
  await record('mixed-before',mixed,{before,hash:hash(baseline)});
  await hit('open mixed fonts',toolbar('选择字体')+':enabled');
  await until(()=>evaluate('document.activeElement==='+ui(menu)),'font search');
  await record('mixed-open',mixed);
  await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui(menu)),'dismiss fonts');
  assert.deepEqual(await endpoints(),beforeMenu);
  await hit('open the font size list on mixed text',toolbar('选择字号')+':enabled');
  await until(()=>evaluate('document.activeElement==='+ui(menu)),'size search on mixed selection');
  await key(ctx,'ArrowUp',38);
  const overflow=await until(()=>evaluate(`(()=>{
    const input=${ui(menu)},list=${ui('.pdf-text-style-options')},last=list?.lastElementChild;
    if(!last||input.getAttribute('aria-activedescendant')!==last.id)return;
    const panel=input.closest('.pdf-text-style-menu').getBoundingClientRect(),b=last.getBoundingClientRect();
    return {reachable:last.contains(document.elementFromPoint(b.left+b.width/2,b.bottom-3)),
      last:last.textContent,scroll:list.scrollTop,overflow:list.scrollHeight-list.clientHeight,
      onScreen:panel.left>=0&&panel.top>=0&&panel.right<=innerWidth&&panel.bottom<=innerHeight};
  })()`),'wrap to final size in a scrollable palette');
  console.log('final size in overflowing palette',overflow);
  assert.ok(overflow.onScreen && overflow.reachable && overflow.scroll>0 && overflow.overflow>0);
  await record('mixed-last-option',mixed,{overflow});
  await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui(menu)),'dismiss overflowing size list');
  assert.deepEqual(await endpoints(),beforeMenu);
  assert.equal(await evaluate('document.activeElement==='+ui(target)),true);
  assert.deepEqual(await chars(),before);
  assert.equal(await cursor(),0);
  await record('mixed-cancelled',mixed,{beforeMenu,afterMenu:await endpoints()});
  const range=await select('BOLD ',0,'BOLD ',4,'BOLD');
  await hit('font size',toolbar('选择字号')+':enabled');
  await until(()=>evaluate('document.activeElement==='+ui(menu)),'size search');
  await evaluate(ui(menu)+'.select()');
  await call('Input.insertText',{text:'23'});
  await record('size-open',range);
  await key(ctx,'Enter',13);
  await until(()=>evaluate('!'+ui(menu)+' && '+ui(toolbar('选择字号'))+'?.getAttribute("aria-description")==="23"'),'size 23');
  assert.deepEqual(await chars(),before);
  await record('size-confirmed',range);
  const start=await cursor();
  const letters=await select('BOLD ',1,'BOLD ',3,'OL');
  const pressed=(name,value)=>until(()=>evaluate(ui(toggle(name))+'?.getAttribute("aria-pressed")==="'+value+'"'),name+' '+value);
  await pressed('bold',true);
  await record('bold-before',letters);
  await hit('toggle just OL',toggle('bold')+':enabled');
  await until(async()=>await cursor()===start+1,'single bold edit');
  const changed=await chars();
  assert.ok(changed[6].bold && !changed[7].bold && !changed[8].bold && changed[9].bold);
  assert.deepEqual(changed.filter((_,i)=>i!==7&&i!==8),before.filter((_,i)=>i!==7&&i!==8));
  await pressed('bold',false);
  await record('bold-written',letters,{changed});
  await historyStep(ctx,'撤销',start);
  assert.deepEqual(await chars(),before);
  await record('bold-undone',letters);
  await historyStep(ctx,'重做',start+1);
  assert.deepEqual(await chars(),changed);
  await record('bold-redone',letters);
  const italic=await glyph(ctx,'Italic',3);
  await gesture(ctx,italic);
  await pressed('italic',true);
  await record('italic-before',italic);
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'i',code:'KeyI',windowsVirtualKeyCode:73,modifiers:4});
  await until(async()=>await cursor()===start+2,'shortcut italic');
  await pressed('italic',false);
  const final=await chars();
  assert.deepEqual(final.slice(0,11),changed.slice(0,11));
  assert.ok(changed.slice(11).every(x=>x.italic) && final.slice(11).every(x=>!x.italic));
  assert.deepEqual(readFileSync(path),baseline);
  await record('italic-written',italic,{final});
  await historyStep(ctx,'撤销',start+1);
  assert.deepEqual(await chars(),changed);
  await historyStep(ctx,'重做',start+2);
  assert.deepEqual(await chars(),final);
  const contents=async()=> (await query()).items.map(r=>[r.text,r.fontSize,r.style]);
  const live=await contents();
  await ctx.saveDocument();
  copyFileSync(path,join(savedChecklistSamples,'changed.pdf'));
  await ctx.reopenSavedOffice(file,page(1));
  assert.deepEqual(await contents(),live);
  assert.deepEqual(await chars(),final);
  await record('reopened',undefined,{hash:hash(readFileSync(path)),final});
  await hit('edit after reopening','button.document-mode[aria-label="编辑"]');
  await hit('text commands','.document-ribbon [role=tab][aria-label="编辑"]');
  await gesture(ctx,await glyph(ctx,'Italic',2));
  await pressed('italic',false);
  await hit('restore italic on fresh target',toggle('italic')+':enabled');
  await until(async()=>await cursor()===1,'reopened target');
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await chars(),final);
  await shot('pdf-tools-fresh-target');
}
export const checkWide=ctx=>check(ctx,false);
export const checkCompact=ctx=>check(ctx,true);

async function checkHistory(ctx,compact) {
  const {hit,evaluate,ui,call,until,activeDocument,project,savedChecklistSamples}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await editReady(ctx,file,1);
  await checkSize();
  const path=join(project,file),original=readFileSync(path);
  const before='White native text',after='While native text';
  const input='.pdf-inline-text-input',preview='.pdf-inline-page-preview';
  const query=async()=> (await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content;
  const baseline=await query();
  const check=async(text)=>{
    const run=(await query()).items.find(r=>r.text===text);
    assert.deepEqual(run?.style.color,[1,1,1]);
    return run;
  };
  const old=await check(before);
  const location=await glyph(ctx,before,3);
  await record('before',location,{source:hash(original),old});
  await evaluate(`(()=>{
    window.pdfTestHits=[];
    const stop=new AbortController();
    document.addEventListener('pointerdown',e=>{
      window.pdfTestHits.push([e.clientX,e.clientY,e.target.tagName,e.target.textContent.slice(0,32),e.target.getBoundingClientRect().top]);
      if(window.pdfTestHits.length===2)stop.abort();
    },{capture:true,signal:stop.signal});
  })()`);
  await openText(ctx,before,3).catch(async error=>{
    console.log('hits',JSON.stringify(await evaluate('window.pdfTestHits')));
    await ctx.shot('missed-text');
    throw error;
  });
  const hits=await evaluate('window.pdfTestHits');
  assert.deepEqual(hits.map(row=>[row[2],row[3],row[4]]),[['SPAN',before,hits[0][4]],['SPAN',before,hits[0][4]]]);
  await evaluate(ui(input)+'.setSelectionRange(3,4)');
  await call('Input.insertText',{text:'l'});
  const paint=async()=>until(()=>evaluate(`(()=>{
    const a=${ui('.pdf-stage[data-page="1"] canvas.pdf-page')},b=${ui(preview)},input=${ui(input)},caret=${ui('.pdf-inline-caret')};
    if(!a||!b||a.width!==b.width||a.height!==b.height)return;
    const pixels=c=>c.getContext('2d').getImageData(0,0,c.width,c.height).data;
    const x=pixels(a),y=pixels(b);
    let changed=0,addedWhite=0,bounds=[a.width,a.height,0,0];
    for(let i=0;i<x.length;i+=4)if(x[i]!==y[i]||x[i+1]!==y[i+1]||x[i+2]!==y[i+2]||x[i+3]!==y[i+3]){
      const left=i/4%a.width,top=Math.floor(i/4/a.width);
      bounds=[Math.min(left,bounds[0]),Math.min(top,bounds[1]),Math.max(left,bounds[2]),Math.max(top,bounds[3])];
      if(y[i]>234&&y[i+1]>234&&y[i+2]>234)addedWhite++;
      changed++;
    }
    if(!changed)return;
    return {changed,addedWhite,bounds,background:getComputedStyle(input).backgroundColor,
      caret:caret?getComputedStyle(caret).stroke:getComputedStyle(input).caretColor,
      halo:caret&&getComputedStyle(caret).filter,visible:caret&&getComputedStyle(caret).visibility,
      projected:caret?.getBoundingClientRect().height,value:input.value,selection:input.selectionStart,size:[a.width,a.height]};
  })()`),'native white text and caret');
  const draft=await paint().catch(async error=>{
    console.log('paint diagnostics',await evaluate('({focus:document.activeElement.tagName,input:'+ui(input)+'?.value,notice:'+ui('.pdf-inline-text-error')+'?.textContent,sheets:[...document.querySelectorAll("canvas")].map(e=>[e.className,e.width,e.height])})'));
    await ctx.shot('draft-diagnostic');throw error;
  });
  console.log('draft',JSON.stringify(draft));
  assert.equal(draft.value,after);
  assert.equal(draft.background,'rgba(0, 0, 0, 0)');
  assert.notEqual(draft.caret,'none');
  assert.equal(draft.visible,'visible');
  assert.match(draft.halo,/drop-shadow/);
  assert.ok(draft.projected>8 && draft.addedWhite>100);
  assert.ok(draft.changed<draft.size[0]*draft.size[1]*.01);
  assert.deepEqual(await query(),baseline);
  await record('dark-draft',location,{draft,hits});
  await theme(ctx,true);
  await evaluate(ui(input)+'.focus({preventScroll:true})');
  const light=await paint();
  assert.equal(light.value,draft.value);
  assert.deepEqual(light.bounds,draft.bounds);
  assert.equal(light.changed,draft.changed);
  assert.equal(light.visible,'visible');
  assert.notEqual(light.halo,draft.halo);
  assert.deepEqual(await query(),baseline);
  await record('light-draft',location,{light});
  await hit('commit one letter','.pdf-context '+action('应用改字')+':enabled');
  await until(()=>evaluate('!'+ui(input)),'one committed operation');
  await check(after);
  await record('committed',location);
  const focus=()=>evaluate(`({tag:document.activeElement.tagName,cls:document.activeElement.className,
    text:document.activeElement.closest('[data-pdf-inline-text-target]')?.textContent,selection:getSelection().toString(),
    offset:getSelection().focusOffset,redo:${ui('.office-quick-actions '+action('重做'))}?.disabled})`);
  await historyStep(ctx,'撤销',0);
  await check(before);
  await until(()=>evaluate('!!'+ui('[data-pdf-inline-text-target]')),'fresh targets');
  await until(()=>evaluate('!'+ui('.office-quick-actions '+action('重做'))+'?.disabled'),'redo available');
  const undo=await until(async()=>{const f=await focus();if(f.text===before&&f.offset===3)return f},'caret before edit')
    .catch(async error=>{console.log('undo diagnostics',JSON.stringify(await focus()));await ctx.shot('missed-undo');throw error});
  await record('undone',location,{undo});
  await historyStep(ctx,'重做',1);
  await check(after);
  await until(()=>evaluate('!!'+ui('[data-pdf-inline-text-target]')),'fresh targets');
  await until(()=>evaluate('!!'+ui('.office-quick-actions '+action('重做'))+'?.disabled'),'redo at stack end');
  const redo=await until(async()=>{const f=await focus();if(f.text===after&&f.offset===4)return f},'caret after edit')
    .catch(async error=>{console.log('redo diagnostics',JSON.stringify(await focus()));await ctx.shot('missed-redo');throw error});
  await record('redone',location,{redo});
  console.log('focus',JSON.stringify({undo,redo}));
  assert.deepEqual(readFileSync(path),original);
  await ctx.saveDocument();
  copyFileSync(path,join(savedChecklistSamples,'white.pdf'));
  await ctx.reopenSavedOffice(file,page(1));
  const reopened=await check(after);
  await record('reopened',location,{saved:hash(readFileSync(path)),reopened});
  await hit('edit after reopening','button.document-mode[aria-label="编辑"]');
  await hit('text commands','.document-ribbon [role=tab][aria-label="编辑"]');
  await openText(ctx,after,3).catch(async error=>{
    console.log('hits',JSON.stringify(await evaluate('window.pdfTestHits.slice(-9)')));
    await ctx.shot('reopened-missed-text');throw error;
  });
  await call('Input.insertText',{text:'x'});
  await until(()=>evaluate('!!'+ui(preview)),'new draft');
  await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui(input)),'discard fresh draft');
  await check(after);
  await record('discarded',location);
  assert.deepEqual([undo.text,redo.text,redo.redo],[before,after,true]);
}
export const checkHistoryWide=ctx=>checkHistory(ctx,false);
export const checkHistoryCompact=ctx=>checkHistory(ctx,true);

async function checkColor(ctx,compact) {
  const {hit,call,ui,evaluate,until,host,activeDocument,project,savedChecklistSamples,valueOf,waitForForm}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await editReady(ctx,file,1);
  await checkSize();
  const path=join(project,file),original=readFileSync(path),word='White native text';
  const caption='.pdf-context '+action('键入即编辑'),form='.form-popover ',field=form+'input[aria-label="字色（#RRGGBB）"]';
  const query=async()=> (await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content;
  const style=async()=> (await query()).items.find(row=>row.text===word).style;
  const start=await query();
  const color=async c=>assert.deepEqual((await style()).color,c);
  const cursor=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const toggle=async pressed=>{
    await hit('toggle type to edit',caption+'[aria-pressed="'+!pressed+'"]');
    await until(()=>evaluate(ui(caption)+'?.getAttribute("aria-pressed")==="'+pressed+'"'),'type to edit '+pressed);
  };
  await toggle(true);
  await toggle(false);
  const at=await glyph(ctx,word,3);
  await gesture(ctx,at);
  const typing=async()=>{
    const prior=await query();
    assert.deepEqual(prior.items,start.items);
    assert.equal(prior.revision,start.revision);
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'x',text:type==='keyDown'?'x':'',code:'KeyX',windowsVirtualKeyCode:88});
    assert.ok(await evaluate('!'+ui('.pdf-inline-text-input')));
    assert.equal(await cursor(),0);
    assert.deepEqual(await query(),prior);
    assert.deepEqual(readFileSync(path),original);
  };
  await typing();
  await record('typing-off-edit',at);
  await hit('read mode','button.document-mode[aria-label="只读"]:not([aria-busy])');
  await until(()=>evaluate('!!'+ui('button.document-mode[aria-label="编辑"]:not([aria-busy])')+' && !'+ui('[data-pdf-inline-text-target]')),'reader');
  const spot=await glyph(ctx,word,3,'.pdf-stage .pdf-text span');
  await gesture(ctx,spot);
  await typing();
  await record('typing-off-read',spot);
  await hit('editable again','button.document-mode[aria-label="编辑"]');
  await hit('native text','.document-ribbon [role=tab][aria-label="编辑"]');
  await until(()=>evaluate(ui(caption)+'?.getAttribute("aria-pressed")==="false"'),'type remains off');
  const white=[1,1,1],red=[1,0,0];
  const apply=async (value,c,n)=>{
    const where=await glyph(ctx,word,5);
    await gesture(ctx,where);
    await hit('open formatting',toolbar('所选文字格式')+':enabled');
    await until(()=>evaluate('!!'+ui(field)),'color input');
    await valueOf(field,value);
    await record('color-'+n+'-draft',where,{value});
    await hit('confirm color',form+'button[type=submit]');
    await waitForForm();
    await until(async()=>await cursor()===n,'change '+n);
    await color(c);
    await record('color-'+n+'-changed',where,{style:await style()});
  };
  const pixels=()=>until(()=>evaluate(`(()=>{
    const c=${ui('.pdf-stage[data-page="1"] canvas.pdf-page')};
    if(!c?.width)return;
    const bytes=c.getContext('2d').getImageData(0,0,c.width,c.height).data;
    let hash=2166136261,white=0,red=0,dark=0;
    for(let i=0;i<bytes.length;i+=4){
      for(let j=0;j<4;j++)hash=Math.imul(hash^bytes[i+j],16777619);
      const x=(i/4%c.width)/c.width,y=Math.floor(i/4/c.width)/c.height;
      if(x<.08||x>.41||y<.08||y>.17)continue;
      const [r,g,b]=[bytes[i],bytes[i+1],bytes[i+2]];
      if(r>240&&g>240&&b>240)white++;
      if(r>235&&g<30&&b<30)red++;
      if(r<50&&g<70&&b<100)dark++;
    }
    if(dark>100)return {hash:hash>>>0,white,red,dark,size:[c.width,c.height]};
  })()`),'paper pixels');
  await color(white);
  const first=await pixels();
  const restored=async expected=>{
    const next=await until(async()=>{const value=await pixels();if(value.hash===expected.hash)return value},'history repaint');
    assert.deepEqual(next,expected);
  };
  assert.ok(first.white>100 && first.red===0);
  await apply('#ff0000',red,1);
  const redProof=await pixels();
  assert.ok(redProof.red>100 && redProof.white===0);
  await apply('#ffffff',white,2);
  const dark=await pixels();
  assert.ok(dark.white>100 && dark.red===0);
  await record('white-dark',undefined,{first,redProof,dark});
  await theme(ctx,true);
  assert.deepEqual(await pixels(),dark);
  await record('white-light',undefined,{dark});
  await historyStep(ctx,'撤销',1);
  await color(red);
  await restored(redProof);
  await record('white-undone');
  await historyStep(ctx,'重做',2);
  await color(white);
  await restored(dark);
  await record('white-redone');
  assert.deepEqual(readFileSync(path),original);
  await ctx.saveDocument();
  copyFileSync(path,join(savedChecklistSamples,'color.pdf'));
  await ctx.reopenSavedOffice(file,page(1));
  await color(white);
  const final=await pixels();
  assert.ok(final.white>100 && final.red===0);
  await record('color-reopened',undefined,{final,hash:hash(readFileSync(path))});
}
export const checkColorWide=ctx=>checkColor(ctx,false);
export const checkColorCompact=ctx=>checkColor(ctx,true);

async function checkSwitch(ctx,compact) {
  const {hit,call,ui,evaluate,until,host,mouseClick,activeDocument,project,savedChecklistSamples}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await editReady(ctx,file,1);
  await checkSize();
  const path=join(project,file),original=readFileSync(path);
  const prior='White native text',next='While native text';
  const input='.pdf-inline-text-input',dialog='.pdf-draft-switch[open]';
  const tab=name=>'.document-ribbon [role=tab][aria-label="'+name+'"]';
  const query=async()=> (await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content;
  const status=async()=>await host.runtime.dispatch('document.status',{id:await activeDocument()});
  const initial=await query();
  const open=async ()=>{
    await openText(ctx,prior,3);
    await evaluate(ui(input)+'.setSelectionRange(3,4)');
    await call('Input.insertText',{text:'l'});
    await until(()=>evaluate(ui(input)+'?.value==="'+next+'" && !!'+ui('.pdf-inline-page-preview')),'paint a private candidate');
    await evaluate(ui(input)+'.setSelectionRange(2,4,"backward")');
    return await state();
  };
  const state=()=>evaluate(`(()=>{
    const e=${ui(input)};
    return e&&{start:e.selectionStart,end:e.selectionEnd,direction:e.selectionDirection,value:e.value,focused:document.activeElement===e};
  })()`);
  const where=await glyph(ctx,prior,3);
  const point=await open();
  assert.deepEqual(point,{start:2,end:4,direction:'backward',value:next,focused:true});
  const choose=async(label,stage)=>{
    await mouseClick(tab('批注'));
    await until(()=>evaluate('document.querySelectorAll("'+dialog+'").length===1'),'single draft prompt');
    assert.deepEqual(await query(),initial);
    assert.equal((await status()).cursor,0);
    await record(stage+'-prompt',where,{point});
    if(label)await mouseClick(dialog+' '+action(label));
    else await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(dialog)),'no repeated prompt');
  };
  for(const [button,label] of [['取消切换','stay'],[undefined,'escape']]){
    await choose(button,label);
    await until(()=>evaluate('document.activeElement==='+ui(input)),'return to the text input');
    assert.deepEqual(await state(),point);
    assert.deepEqual(await query(),initial);
    assert.equal(await evaluate(ui(target)+'.dataset.pdfTool'),'content');
    await record(label+'-restored',where,{focus:await state()});
  }
  const comment=()=>until(()=>evaluate(ui(target)+'.dataset.pdfTool==="annotation" && !'+ui(input)),'switched to comments');
  await choose('放弃改字并切换','discard');
  await comment();
  assert.deepEqual(await query(),initial);
  assert.equal((await status()).cursor,0);
  await record('discarded',where);
  await hit('restore content editing',tab('编辑'));
  await open();
  await choose('应用改字并切换','accept');
  await comment();
  assert.ok((await query()).items.some(item=>item.text===next));
  assert.equal((await status()).cursor,1);
  await record('accepted',where);
  await historyStep(ctx,'撤销',0);
  assert.ok((await query()).items.some(item=>item.text===prior));
  await record('undone',where);
  await historyStep(ctx,'重做',1);
  assert.ok((await query()).items.some(item=>item.text===next));
  assert.deepEqual(readFileSync(path),original);
  await record('redone',where);
  await ctx.saveDocument();
  copyFileSync(path,join(savedChecklistSamples,'switched.pdf'));
  await ctx.reopenSavedOffice(file,page(1));
  assert.ok((await query()).items.some(item=>item.text===next));
  await record('reopened',undefined,{source:hash(original),saved:hash(readFileSync(path))});
}
export const checkSwitchWide=ctx=>checkSwitch(ctx,false);
export const checkSwitchCompact=ctx=>checkSwitch(ctx,true);
