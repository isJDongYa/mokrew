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
import { benchTab, hash, press, profile } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {basename,isAbsolute,join} from 'node:path';
import {key,exposePdfRibbonCommand as expose} from './check-pdf-local-desktop.mjs';

// Keep all of the scenario's own hit tests and PDF assertions. Only the outer
// window setup and access to controls collapsed into ribbon menus differ.
export async function replayAtWidth(ctx,routine,compact) {
  const {evaluate,ui,project}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  const resize=async(width,height)=>{
    // Exercise explicit viewport transitions before returning to the test width.
    if(name && routine.name==='checkPdfViewportDesktop' && width===1190) return ctx.resize(width,height);
    if(name && routine.name==='checkPdfLocalReadingDesktop' && width===1282)
      return compact ? ctx.resize(1510,700) : ctx.resize(width,height);
    return compact&&name?ctx.resize(1280,900):ctx.resize(1460,980);
  };
  let name,initial,serial=0,point;
  const digest=()=>hash(readFileSync(isAbsolute(name)?name:join(project,name)));
  const capture=async(label,extra)=>record(label+'-'+(++serial),point,{name,initial,...extra});
  const activePath=async()=>{
    const path=await evaluate(ui('.tab[data-active=true] button.title')+'?.title');
    if(path && isAbsolute(path)&&path.startsWith(project+'/'))return path;
    return name;
  };
  const open=fn=>async(file,...args)=>{
    if(compact && name && fn===ctx.reopenSavedOffice)await ctx.toggleMax(true);
    await resize();
    await fn(file,...args);
    name=file;
    // Extracted pages are reopened by their tree label under a subdirectory.
    const opened=await activePath();
    if(basename(opened)===basename(file))name=opened;
    initial=digest();point=undefined;
    await checkSize();
    await capture(fn===ctx.openOffice?'opened':'reopened');
  };
  const visible=selector=>evaluate(`(()=>{
    const node=${ui(selector)},b=node?.getBoundingClientRect();
    return !!b?.width&&node.contains(document.elementFromPoint(b.left+b.width/2,b.top+b.height/2));
  })()`);
  const hit=async(reason,selector,...args)=>{
    const label=selector.match(/aria-label="([^"]+)"/u)?.[1];
    if(label&&selector.startsWith('.document-ribbon')&&/\[role="?tab"?\]/u.test(selector)){
      if(await visible(selector))return press(ctx,selector);
      if(await evaluate('!!'+ui('.pdf-inline-text-input'))){
        await press(ctx,'.document-ribbon .office-tab-overflow');
        return press(ctx,'[role=menuitem][aria-label="'+label+'"]');
      }
      return benchTab(ctx,label);
    }
    if(label&&/^\.document-ribbon(?::not\(\[hidden\]\))? button/u.test(selector)&&!await visible(selector)){
      const exposed=await expose(ctx,label);
      if(selector.includes(':enabled'))assert.ok(await evaluate('!!'+ui(exposed+':enabled')));
      const result=await press(ctx,exposed);
      if(await evaluate('!!'+ui('.office-group-popup')+' && !document.querySelector(".form-popover,[role=menu]:not([hidden]),.pdf-text-style-menu")'))
        await key(ctx,'Escape',27);
      return result;
    }
    return ctx.hit(reason,selector,...args);
  };
  await routine({...ctx,resize,hit,visualWidth:compact?416:1460,
    openOffice:open(ctx.openOffice),reopenSavedOffice:open(ctx.reopenSavedOffice),
    async call(method,params,...args){
      if(method==='Input.dispatchMouseEvent')point={x:params.x,y:params.y};
      return ctx.call(method,params,...args);
    },
    async shot(label){
      await ctx.shot(label);
      // This screenshot occurs after the last document was discarded. Querying
      // that document for a trace would violate the lifetime assertion itself.
      if(routine.name==='checkPdfPrintLifetime' && label.startsWith('closed-during-print-')){
        assert.equal(await evaluate('document.querySelectorAll(".tab[data-document-id]").length'),0);
        return;
      }
      await capture(label);
    },
    async toggleMax(maximized){
      await ctx.toggleMax(maximized);
      if(maximized&&!name){
        name=await activePath();
        if(name){
          initial=digest();
          await checkSize();
          await capture('opened-alias');
        }
      }
    },
    async saveDocument(...args){
      name=await activePath();
      await capture('saving',{before:digest()});
      await ctx.saveDocument(...args);
      await capture('saved',{after:digest()});
    },
  });
}

export function legacyWidth(ctx,width){
  assert.ok(width===1460||width===416);
  const {evaluate,ui,resize}=ctx;
  const {checkSize,record}=profile(ctx,width===416);
  let serial=0,source;
  return {
    async opened(file){
      source=file;
      if(width===1460)await resize(1460,980);
      await checkSize();
      await record('open-'+(++serial),undefined,{file});
    },
    async traced(label){
      if(source&&await evaluate('!!'+ui('.pdf-stage canvas.pdf-page')))
        await record('trace-'+(++serial),undefined,{source,label});
    },
    async ribbon(selector){
      const name=selector.match(/aria-label="([^"]+)"/u)?.[1];
      if(!name||!source||!await evaluate('!!'+ui(selector)+'?.closest(".document-ribbon")'))return false;
      if(await evaluate(ui(selector)+'.matches("[role=tab]")')){
        await benchTab(ctx,name);
        return true;
      }
      if(!await evaluate('!!'+ui(selector)+'.closest(".office-group-slot")'))return false;
      const target=await expose(ctx,name);
      await press(ctx,target);
      return true;
    },
  };
}
