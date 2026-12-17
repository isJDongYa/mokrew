import {selectSlideText,commitSlideText} from './check-pptx-text-input.mjs';
import {createHash} from 'node:crypto';
import {basename,join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import assert from 'node:assert/strict';
import {peer} from './check-document-peer.mjs';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

export const slideWindowsFixtures=['regressions/pptx-88-picture-anchors-and-shared-assets.pptx'];
const file=basename(slideWindowsFixtures[0]);
const screen='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const stage='.office-slideshow[open] .office-slideshow-stage';
const sha=b=>createHash('sha256').update(b).digest('hex');

function inspect(screen,stage){
  const q=s=>document.querySelector(s);
  const surface=q(screen),show=q(stage);
  return {id:q('.tab[data-active=true]')?.dataset.documentId,revision:surface?.dataset.documentRevision,
    title:surface?.querySelector('[data-slide-shape="10"] .slide-text-box')?.textContent,
    selected:surface?.querySelector('.office-active-object[data-slide-shape]')?.dataset.slideShape,
    show:show?.dataset.slideId,content:show?.textContent,width:show?.getBoundingClientRect().width};
}

export async function checkSlideWindows(ctx){
  const {ui,until,activeDocument,host,firstChat,tree,project,savedChecklistSamples:out}=ctx;
  const select=async view=>{
    const click=async s=>{
      await until(()=>view.evaluate('Boolean('+ui(s)+')'),'available '+s);
      await view.evaluate(ui(s)+'.click()');
    };
    const chat='[data-session="'+firstChat.id+'"] .tree-label';
    if(!await view.evaluate('Boolean('+ui(chat)+')'))await click('#activity [data-rail-view="sessions"]');
    await click(chat);
    if(!await view.evaluate('Boolean('+ui('.file-list')+')'))await click('#activity [data-rail-view="files"]');
  };
  const path=join(project,file);
  const report={file,source:sha(readFileSync(path)),build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),entries:[]};
  const write=()=>writeFileSync(join(out,'views.json'),JSON.stringify(report,null,2));
  await ctx.resize(1710,1030);
  await select(ctx);
  const g=pptxGuideDesktopDriver(ctx);
  await g.open(file);
  const id=await activeDocument();
  const original='Pressure gauge inspection',changed='Inspection shared by two windows';
  const before=await g.status();
  const source=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
  const ast=source.ast();
  await peer(ctx,async other=>{
    const read=view=>view.evaluate('('+inspect+')('+JSON.stringify(screen)+','+JSON.stringify(stage)+')');
    const both=async(label,accept)=>{
      let a,b;
      try{
        await until(async()=>{
          [a,b]=await Promise.all([read(ctx),read(other)]);
          return a.id===id && b.id===id && a.revision && a.revision===b.revision && accept(a,b);
        },label);
      }catch(error){
        console.log('windows',label,a,b);
        await other.shoot('stalled');
        await ctx.shot('stalled');
        throw error;
      }
      const {revision,cursor,dirty}=await g.status();
      report.entries.push({label,a,b,revision,cursor,dirty});
      console.log(label,a.revision,a.selected,b.selected,a.show,b.show);
      write();
      assert.equal(String(revision),a.revision);
      return {a,b,revision,cursor,dirty};
    };
    const click=async(view,s)=>{
      await until(()=>view.evaluate('Boolean('+ui(s)+'?.getClientRects().length)'),'visible '+s);
      await view.evaluate(ui(s)+'.click()');
    };
    const key=async(view,key,windowsVirtualKeyCode)=>{
      for(const type of ['keyDown','keyUp'])await view.call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
    };
    await until(()=>other.evaluate('Boolean('+ui('#activity [data-rail-view="files"]')+' && document.body.innerText.includes("Desktop fixture session"))'),'second workbench');
    await select(other).catch(async error=>{
      await other.shoot('peer-select-session');
      throw error;
    });
    await click(other,'.file-row[aria-label="'+file+'"]');
    await both('simultaneous editing',(a,b)=>a.title===original && b.title===original);
    if(await other.evaluate('Boolean('+ui('.document-mode[aria-label="编辑"]')+')'))
      await click(other,'.document-mode[aria-label="编辑"]');
    const choose=async(view,n)=>{
      const shape=screen+' [data-slide-shape="'+n+'"]';
      const point=await view.evaluate('(()=>{const shape='+ui(shape)+';shape.scrollIntoView({block:"center",inline:"nearest"});const {x,y,width,height}=shape.getBoundingClientRect();return {x:x+width*.38,y:y+height*.43}})()');
      for(const type of ['mousePressed','mouseReleased'])await view.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    };
    await choose(ctx,'10');
    await choose(other,'2');
    await both('two selections',(a,b)=>a.selected==='10'&&b.selected==='2');
    await choose(ctx,'3');
    await both('first changed only',(a,b)=>a.selected==='3'&&b.selected==='2');
    await other.shoot('selection');await ctx.shot('selection');
    const start=async view=>{
      const ribbon='.document-ribbon:not([hidden]) ';
      await click(view,ribbon+'[role=tab][aria-label="放映"]');
      await click(view,ribbon+'button[aria-label="从头放映"]');
    };
    await start(ctx);
    await start(other);
    await both('both started',(a,b)=>a.show==='256'&&b.show==='256');
    await key(ctx,'ArrowRight',39);
    const separate=await both('independent progress',(a,b)=>a.show==='257'&&b.show==='256'&&a.content!==b.content);
    assert.equal(source.ast(),ast);
    assert.equal(separate.revision,before.revision);
    assert.equal(separate.cursor,before.cursor);
    assert.equal(separate.dirty,false);
    await other.shoot('page-one');await ctx.shot('page-two');
    await key(other,'Escape',27);
    await both('one show remains',(a,b)=>a.show==='257'&&!b.show);
    await key(ctx,'Escape',27);
    await both('returned',(a,b)=>!a.show&&!b.show);
    const title=screen+' [data-slide-shape="10"]';
    await ctx.evaluate(ui(title)+'.focus({preventScroll:true})');
    await key(ctx,'F2',113);
    const editor=ui(title+' [data-slide-inline-editor]');
    await until(()=>ctx.evaluate('document.activeElement==='+editor),'edit the title in the first window');
    await ctx.evaluate(selectSlideText(editor,0,original.length));
    await ctx.call('Input.insertText',{text:changed});
    await commitSlideText(ctx);
    const updated=await both('one accepted edit',(a,b)=>a.title===changed&&b.title===changed);
    assert.equal(updated.cursor,before.cursor+1);
    assert.equal(updated.revision,before.revision+1);
    await g.history('撤销');
    await both('undo',(a,b)=>a.title===original&&b.title===original);
    await g.history('重做');
    await both('redo',(a,b)=>a.title===changed&&b.title===changed);
    await ctx.saveDocument();
    await both('saved',(a,b)=>a.title===changed&&b.title===changed);
    await other.shoot('saved');await ctx.shot('saved');
    const bytes=readFileSync(path);
    report.saved=sha(bytes);writeFileSync(join(out,'saved.pptx'),bytes);
  });
  await ctx.reopenSavedOffice(file,screen);
  assert.notEqual(await activeDocument(),id);
  await g.edit();
  const deck=await g.deck();
  assert.equal(deck.slides[0].elements.find(s=>s.id==='10').text,changed);
  report.reopened=await until(async()=>{
    const a=await ctx.evaluate('('+inspect+')('+JSON.stringify(screen)+','+JSON.stringify(stage)+')');
    return a.title===changed&&a;
  },'reopened title');
  write();
}
