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
import { hash, profile, tab } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {action,editReady,owner,page,reader,stage,tool} from './check-pdf-core-metrics-desktop.mjs';
import {gesture,glyph,historyStep,key,openText,theme} from './check-pdf-local-desktop.mjs';

const mixed='pdf-ui-visual-native-backgrounds-20261210.pdf';
const intent='pdf-58-native-icc-profile-and-rendering-intents.pdf';
const notes='pdf-18-annotation-review-and-measurement.pdf';
const fields='pdf-ui-overlap-routing-20261210.pdf';
export const basePapers=[mixed,intent];
export const fieldPaper=[fields];
export const notePaper=[notes];
export const imagePaper=[mixed];
const change={
  [fields]:{operation:'updateFormField',pageNumber:2,fieldId:'field:10:0',settings:{widgetId:'annot:10:0',
    style:{ink:[0,.5,.12],size:14,background:[1,.9,.7],border:[.1,.2,.9],width:2,line:'D'}}},
  [notes]:{operation:'updateShapeAnnotation',pageNumber:1,annotationId:'annot:14:0',color:[.11,.23,.87],opacity:.75}
};

async function verifyAppearance(ctx,file,edited) {
  const field=file===fields;
  const pageNumber=field?2:1;
  const id=await ctx.activeDocument();
  const result=await tool(ctx,'document_read',{id,pdf:{scope:field?'fields':'annotations',page:pageNumber}});
  const rows=result.content.items;
  if(field){
    const f=rows.find(x=>x.name==='next'),widget=f.widgets[0];
    assert.equal(f.value,'Next value');
    assert.equal(f.defaultAppearance,edited?'/Helv 14 Tf 0 0.5 0.12 rg':'/Helv 12 Tf .1 .1 .1 rg');
    assert.equal(widget.borderStyle.style,edited?'D':'S');
    const colors=widget.appearanceCharacteristics;
    assert.deepEqual(colors.backgroundColor,edited?[1,.9,.7]:[1,1,1]);
    assert.deepEqual(colors.borderColor,edited?[.1,.2,.9]:[.1,.1,.1]);
    if(edited)assert.deepEqual(widget.borderStyle.dashPattern,[3]);
    return {paint:f.defaultAppearance,colors,line:widget.borderStyle,ref:widget.appearance.normal[0].ref};
  }
  const [note,box]=rows.map(r=>r.annotation);
  assert.equal(note.contents,'Check gate clearance');
  assert.equal(box.subtype,'Square');
  assert.equal(note.appearance.normal[0].ref,'11:0');
  if(edited){
    assert.equal(box.opacity,.75);
    assert.deepEqual(box.color,[.11,.23,.87]);
  }
  return {note:note.appearance,box:box.appearance,color:box.color,opacity:box.opacity};
}

async function paint(ctx,n,key) {
  const {ui,evaluate,until,savedChecklistSamples}=ctx;
  let prior;
  const result=await until(async()=>{
    const drawn=await evaluate(`(()=>{
      const c=${ui(page(n))};
      if(!c?.width || !c?.height || c.getBoundingClientRect().height<1)return;
      const style=getComputedStyle(c);
      const pixels=c.getContext('2d').getImageData(0,0,c.width,c.height).data;
      let ink=0,yellow=0,blue=0,green=0,amber=0,red=0;
      for(let i=0;i<pixels.length;i+=4){
        const r=pixels[i],g=pixels[i+1],b=pixels[i+2];
        if(r<224||g<224||b<224)ink++;
        if(r>238&&g>187&&g<227&&b<23)yellow++;
        if(b-r>60&&b>g+48&&b>178)blue++;
        if(g-r>62&&g-b>41)green++;
        if(r>240&&g>207&&g<241&&b>157&&b<199)amber++;
        if(r>175&&r-g>80&&r-b>80)red++;
      }
      const b=c.getBoundingClientRect();
      return {png:c.toDataURL(),size:[c.width,c.height],viewport:[b.width,b.height],
        filter:style.filter,opacity:style.opacity,theme:document.documentElement.dataset.theme,
        colors:{ink,yellow,blue,green,amber,red},where:{x:b.x+b.width*.42,y:b.y+b.height*.53}};
    })()`);
    if(!drawn||drawn.colors.ink<100)return;
    const bytes=Buffer.from(drawn.png.split(',')[1],'base64');
    const digest=hash(bytes);
    if(prior!==digest){prior=digest;return}
    writeFileSync(join(savedChecklistSamples,key+'.png'),bytes);
    const {png,...facts}=drawn;
    return {...facts,digest};
  },'stable underlying canvas for '+key);
  assert.equal(result.filter,'none');
  assert.equal(result.opacity,'1');
  console.log(key,JSON.stringify(result));
  return result;
}

async function fixed(ctx,n) {
  const {ui,evaluate,until,valueOf}=ctx;
  if(n>1)await valueOf(reader+' input[type=number]',String(n));
  await valueOf(reader+' input[data-zoom]','100');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent==="100%" && !!'+ui(page(n))),'set actual page and zoom');
  await evaluate(ui(page(n))+'?.scrollIntoView({block:"center",inline:"center"})');
}

async function paper(ctx,compact,files) {
  const {hit,until,resize,evaluate,ui,project,host,activeDocument,saveDocument,savedChecklistSamples}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await resize(1460,980);await owner(ctx);
  for(const [i,file] of files.entries()){
    const path=join(project,file);
    const bytes=readFileSync(path);
    const n=file===fields?2:1;
    const label=file.split('-')[1]+'-'+i;
    if(i){
      if(!compact)await ctx.toggleMax(false);
      if(!await evaluate('Boolean('+ui('.file-list')+')'))await ctx.rail('files');
      await resize(1460,980);
    }
    await ctx.openOffice(file,page(1));
    await checkSize();
    await fixed(ctx,n);
    const id=await activeDocument();
    const status=()=>host.runtime.dispatch('document.status',{id});
    const initial=await paint(ctx,n,label+'-initial');
    await record(label+'-initial',initial.where,{initial,file,sha:hash(bytes)});
    if(change[file]){
      const before=await verifyAppearance(ctx,file,false);
      await hit('enter editing','button.document-mode[aria-label="编辑"]');
      await until(async()=>(await status()).mode==='edit','editing permission for the active PDF');
      const dispatch=async()=>host.runtime.dispatch('document.pdfEdit',{id,revision:(await status()).revision,edit:change[file]});
      await dispatch();
      const committed=await verifyAppearance(ctx,file,true);
      for(const direction of ['undo','redo']){
        await host.runtime.dispatch('document.command',{id,direction});
        assert.deepEqual(await verifyAppearance(ctx,file,direction==='redo'),direction==='redo'?committed:before);
      }
      assert.deepEqual(readFileSync(path),bytes);
      await record(label+'-prepared',undefined,{before,committed});
      await host.runtime.dispatch('document.save',{id,revision:(await status()).revision});
      copyFileSync(path,join(savedChecklistSamples,label+'-style.pdf'));
      if(compact)await ctx.toggleMax(true);
      await ctx.reopenSavedOffice(file,page(1));
      if(compact)await checkSize();
      await fixed(ctx,n);
      assert.deepEqual(await verifyAppearance(ctx,file,true),committed);
    }
    const edited=readFileSync(path),ref=await activeDocument();
    const state=()=>host.runtime.dispatch('document.status',{id:ref});
    const prior=await state();
    const first=await paint(ctx,n,label+'-dark');
    assert.equal(first.theme,'dark');
    if(file===notes){
      assert.ok(initial.colors.red>20);
      assert.ok(first.colors.yellow>16&&first.colors.blue>16);
      assert.equal(first.colors.yellow,initial.colors.yellow);
    }
    if(file===fields)assert.ok(first.colors.green>10&&first.colors.amber>35&&first.colors.blue>20);
    if(change[file])assert.notEqual(first.digest,initial.digest);
    await record(label+'-dark',first.where,{first});
    await theme(ctx,true);
    await fixed(ctx,n);
    const light=await paint(ctx,n,label+'-light');
    assert.equal(light.theme,'light');assert.deepEqual(light.colors,first.colors);
    assert.equal(light.digest,first.digest);
    await record(label+'-light',light.where,{light});
    await theme(ctx,false);
    await fixed(ctx,n);
    const restored=await paint(ctx,n,label+'-restored');
    assert.equal(restored.digest,first.digest);
    if(change[file])await verifyAppearance(ctx,file,true);
    assert.deepEqual(await state(),prior);
    assert.deepEqual(readFileSync(path),edited);
    await record(label+'-restored',restored.where,{restored});
  }
}
export const baseWide=ctx=>paper(ctx,false,basePapers);
export const baseCompact=ctx=>paper(ctx,true,basePapers);
export const fieldWide=ctx=>paper(ctx,false,fieldPaper);
export const fieldCompact=ctx=>paper(ctx,true,fieldPaper);
export const noteWide=ctx=>paper(ctx,false,notePaper);
export const noteCompact=ctx=>paper(ctx,true,notePaper);

async function draft(ctx,compact) {
  const {ui,evaluate,hit,until,host,activeDocument,call,project,savedChecklistSamples}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await editReady(ctx,mixed,1);await checkSize();
  const path=join(project,mixed),original=readFileSync(path);
  const input='.pdf-inline-text-input',preview='.pdf-inline-page-preview';
  const words=async()=> (await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content.items
    .map(r=>({color:r.style.color,text:r.text,transform:r.transform}));
  const old=await words();
  const before=await paint(ctx,1,'before');
  assert.ok(old.some(r=>r.text==='Image base'&&r.color.every(x=>x===1)));
  const target=await glyph(ctx,'Image base',4);
  await record('image-before',target,{before,old,sha:hash(original)});
  await openText(ctx,'Image base',4);
  await evaluate(ui(input)+'.setSelectionRange(4,4)');
  await call('Input.insertText',{text:'x'});
  const inspect=async label=>{
    const data=await until(()=>evaluate(`(()=>{
      const c=${ui(preview)},field=${ui(input)},caret=${ui('.pdf-inline-caret')},sheet=${ui(page(1))};
      if(!c?.width||!caret||field?.value!=='Imagxe base'||c.width!==sheet.width||c.height!==sheet.height)return;
      const pixels=node=>node.getContext('2d').getImageData(0,0,node.width,node.height).data;
      const a=pixels(sheet),b=pixels(c);
      const gradient=new Set();
      let outside=0,inside=0,white=0;
      for(let i=0;i<a.length;i+=4) {
        const x=(i/4%c.width)*510/c.width,y=380-Math.floor(i/4/c.width)*380/c.height;
        if(x>42&&x<220&&y>156&&y<168)gradient.add([b[i],b[i+1],b[i+2]].join());
        if(a[i]===b[i]&&a[i+1]===b[i+1]&&a[i+2]===b[i+2]&&a[i+3]===b[i+3])continue;
        if(x<30||x>238||y<140||y>220)outside++;
        else {inside++;if(b[i]>235&&b[i+1]>235&&b[i+2]>235)white++}
      }
      if(!inside&&!outside)return;
      const style=getComputedStyle(caret);
      return {inside,outside,white,gradient:gradient.size,png:c.toDataURL(),visibility:style.visibility,
         stroke:style.stroke,halo:style.filter,background:getComputedStyle(field).backgroundColor};
    })()`),'wait for real image-backed text draft '+label);
    const bytes=Buffer.from(data.png.split(',')[1],'base64');delete data.png;
    writeFileSync(join(savedChecklistSamples,label+'.png'),bytes);
    data.sha=hash(bytes);
    console.log('Image draft',label,JSON.stringify(data));
    assert.equal(data.background,'rgba(0, 0, 0, 0)');
    assert.equal(data.visibility,'visible');
    assert.ok(data.white>30&&data.gradient>12);
    assert.equal(data.outside,0);
    assert.deepEqual(await words(),old);
    assert.deepEqual(readFileSync(path),original);
    await record('image-'+label,target,data);
    return data;
  };
  const dark=await inspect('dark');
  await theme(ctx,true);
  await evaluate(ui(input)+'.focus({preventScroll:true})');
  const light=await inspect('light');
  assert.equal(light.sha,dark.sha);assert.notEqual(light.halo,dark.halo);
  await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui(preview)+'&&!'+ui(input)),'discard image draft');
  assert.deepEqual(await words(),old);
  assert.equal((await paint(ctx,1,'cancelled')).digest,before.digest);
  await record('image-cancelled',target);
  await openText(ctx,'Image base',4);
  await evaluate(ui(input)+'.setSelectionRange(4,4)');
  await call('Input.insertText',{text:'x'});
  const repeat=await inspect('again');assert.equal(repeat.sha,dark.sha);
  await hit('save inline text','.pdf-context '+action('应用改字')+':enabled');
  await until(()=>evaluate('!'+ui(input)),'apply once');
  const expected=old.map(r=>r.text==='Image base'?{...r,text:'Imagxe base'}:r);
  assert.deepEqual(await words(),expected);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await words(),old);
  await historyStep(ctx,'重做',1);assert.deepEqual(await words(),expected);
  await record('image-redone',target,{expected});
  await ctx.saveDocument();
  copyFileSync(path,join(savedChecklistSamples,'image.pdf'));
  if(compact)await ctx.toggleMax(true);
  await ctx.reopenSavedOffice(mixed,page(1));
  if(compact)await checkSize();
  assert.deepEqual(await words(),expected);
  await record('image-reopened',undefined,{sha:hash(readFileSync(path))});
}
export const imageWide=ctx=>draft(ctx,false);
export const imageCompact=ctx=>draft(ctx,true);

async function chrome(ctx,compact) {
  const {evaluate,ui,until,hit,project,toggleMax}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  const path=join(project,mixed),original=readFileSync(path);
  const id=await editReady(ctx,mixed,1);await checkSize();
  const status=()=>ctx.host.runtime.dispatch('document.status',{id});
  const first=await status();
  async function state(label) {
    const result=await until(()=>evaluate(`(()=>{
      const find=s=>document.querySelector('.document-ribbon '+s);
      const tab=find('[role=tab][aria-selected=true]'),body=find('.office-ribbon-body');
      const divider=find('.office-group-slot:not([inert]):not(:last-child)');
      const paper=${ui(page(1))},outside=${ui('.document-body.pdf-document')};
      if(!tab?.offsetWidth || !paper?.width || !body?.offsetWidth || !divider?.offsetWidth)return;
      if([tab,body,outside].some(node=>node.getAnimations().some(a=>a.playState==='running')))return;
      const t=getComputedStyle(tab),group=getComputedStyle(divider);
      const chain=[];
      for(let node=paper;node;node=node.parentElement) {
        const style=getComputedStyle(node);
        chain.push([node.className,style.filter,style.backgroundColor]);
        if (node===outside)break;
      }
      return {name:tab.getAttribute('aria-label'),background:getComputedStyle(body).backgroundColor,
        selected:t.backgroundColor,ink:t.color,mark:t.boxShadow,group:group.backgroundImage,
        focus:t.getPropertyValue('--focus'),chain,outer:getComputedStyle(outside).backgroundColor,
        surface:getComputedStyle(outside.parentElement).backgroundColor};
    })()`),'theme controls, active tab and paper are mounted');
    console.log('chrome',label,JSON.stringify(result));
    assert.ok(result.chain.every(([,filter])=>filter==='none'));
    assert.ok(result.mark.includes('inset') && result.mark.includes('-2px'));
    assert.ok(result.group.includes('gradient'));
    await record(label,null,result);
    return result;
  }
  async function visit(light) {
    const mode=light?'light':'dark';
    await hit('open home tab',tab('开始'));
    await until(()=>evaluate(ui(tab('开始'))+'.ariaSelected==="true"'),'active home');
    const home=await state('chrome-home-'+mode);
    await hit('open edit tab',tab('编辑'));
    await until(()=>evaluate(ui(tab('编辑'))+'.ariaSelected==="true"'),'active editing tab');
    const edit=await state('chrome-edit-'+mode);
    assert.deepEqual({...home,name:'编辑'},edit);
    const start=await evaluate(`(()=>{
      const b=${ui(tab('编辑'))}.getBoundingClientRect();
      return {x:b.x+b.width/2,y:b.y+b.height/2};
    })()`);
    await gesture(ctx,start);
    const actions=[];
    for(let i=0;i<6;i++) {
      await key(ctx,'Tab',9);
      const trace=await evaluate(`(()=>{
        const a=document.activeElement,s=getComputedStyle(a);
        return {tag:a.tagName,name:a.getAttribute('aria-label')||a.textContent.slice(0,24),
          disabled:a.matches(':disabled,[aria-disabled=true]'),inert:!!a.closest('[inert]'),
          visible:a.matches(':focus-visible'),ring:s.outlineWidth,stroke:s.outlineColor,background:s.backgroundColor,
          kind:s.outlineStyle,inside:!!a.closest('.document-pane'),width:a.getBoundingClientRect().width};
      })()`);
      console.log('focus',JSON.stringify(trace));
      assert.ok(trace.inside && trace.width && !trace.disabled && !trace.inert);
      assert.ok(trace.visible && parseFloat(trace.ring)>=1 && trace.kind!=='none' && trace.stroke!==trace.background);
      actions.push(trace);
    }
    assert.ok(new Set(actions.map(a=>a.name)).size>3);
    await record('chrome-keyboard-'+mode,null,{actions});
    if(!compact){
      await toggleMax(false);
      await until(()=>evaluate('!!document.querySelector(".dock > .handle.right")'),'show sidebar divider');
    }
    const pane='[data-window=editor] .document-pane';
    const from=await until(()=>evaluate(`(()=>{
      const editor=${ui('[data-window="editor"]')}.getBoundingClientRect(),pane=${ui(pane)}.getBoundingClientRect();
      const bar=[...document.querySelectorAll('.dock > .handle.right')].find(node=>{
        const r=node.getBoundingClientRect();
        return Math.abs(r.right-editor.left)<12 && r.top<editor.bottom && r.bottom>editor.top;
      });
      if (!bar)return;
      const b=bar.getBoundingClientRect(),x=b.x+b.width/2,y=b.y+b.height/2;
      return document.elementFromPoint(x,y)===bar?{x,y,width:pane.width}:null;
    })()`),'locate the real sidebar divider');
    const left={x:from.x,y:from.y},right={x:from.x-44,y:from.y};
    const currentWidth=()=>evaluate(ui(pane)+'.getBoundingClientRect().width');
    await record('chrome-divider-before-'+mode,left);
    await gesture(ctx,left,right,true);
    await until(async()=>await currentWidth()>from.width+24,'drag the sidebar to increase the work area');
    const changed=await state('chrome-divider-moved-'+mode);
    await gesture(ctx,right,left,true);
    await until(async()=>Math.abs(await currentWidth()-from.width)<2,'restore sidebar position');
    if(!compact)await toggleMax(true);
    await record('chrome-divider-restored-'+mode,null);
    return {home,actions,changed};
  }
  const dark=await visit(false);
  await theme(ctx,true);const light=await visit(true);
  for(const name of ['ink','background','group','mark'])assert.notEqual(dark.home[name],light.home[name],name);
  assert.notDeepEqual([dark.home.outer,dark.home.surface],[light.home.outer,light.home.surface]);
  assert.notEqual(dark.actions[0].stroke,light.actions[0].stroke);
  await theme(ctx,false);await hit('restore editing tab',tab('编辑'));
  assert.deepEqual(await state('chrome-restored'),dark.home.name==='编辑'?dark.home:{...dark.home,name:'编辑'});
  assert.deepEqual(await status(),first);assert.deepEqual(readFileSync(path),original);
}
export const chromeWide=ctx=>chrome(ctx,false);
export const chromeCompact=ctx=>chrome(ctx,true);
