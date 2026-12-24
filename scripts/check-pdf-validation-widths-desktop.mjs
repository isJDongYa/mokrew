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
import {join} from 'node:path';
import {exposePdfRibbonCommand as expose,key} from './check-pdf-local-desktop.mjs';
import {owner} from './check-pdf-core-metrics-desktop.mjs';
import {checkPdfFormCalculationsDesktop,checkPdfFormValidationDesktop} from './check-pdf-form-validation-desktop.mjs';
export {pdfFormCalculationFixtures,pdfFormValidationFixtures} from './check-pdf-form-validation-desktop.mjs';

async function exercise(ctx,compact,routine) {
  const {evaluate,ui,project,activeDocument,host}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  const fields=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.formFields.map(field=>({
    name:field.name,value:field.value,widgets:field.widgets?.map(w=>w.pageNumber),
  }));
  const source=name=>hash(readFileSync(join(project,name)));
  let serial=0,prior,name;
  const capture=async(label,where,extra={})=>record(label+'-'+serial++,where,{name,prior,fields:await fields(),...extra});
  const ready=async()=>{
    await ctx.resize(1460,980);
  };
  const close=async()=>{
    if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  };
  await owner(ctx);
  await routine({...ctx,
    resize:ready,
    async openOffice(file,canvas){
      await ready();
      await ctx.openOffice(file,canvas);
      name=file;prior=source(file);
      await checkSize();
      await capture('form-initial');
    },
    async hit(reason,selector){
      if(selector.includes('[role=tab]'))return benchTab(ctx,'填写并签名');
      const match=selector.startsWith('.document-ribbon button')&&selector.match(/aria-label="([^"]+)"/u);
      if(match){
        const p=await press(ctx,await expose(ctx,match[1]));
        await close();
        return p;
      }
      return ctx.hit(reason,selector);
    },
    async shot(label){await capture(label);await ctx.shot(label)},
    async saveDocument(){
      assert.equal(source(name),prior);
      await capture('before-save');
      await ctx.saveDocument();
      assert.notEqual(source(name),prior);
    },
    async reopenSavedOffice(file,canvas){
      assert.equal(name,file);
      if(compact)await ctx.toggleMax(true);
      await ready();
      await ctx.reopenSavedOffice(file,canvas);
      await checkSize();
      await capture('reopened',undefined,{output:source(file)});
    },
  });
}
export const validateWide=ctx=>exercise(ctx,false,checkPdfFormValidationDesktop);
export const validateCompact=ctx=>exercise(ctx,true,checkPdfFormValidationDesktop);
export const calculateWide=ctx=>exercise(ctx,false,checkPdfFormCalculationsDesktop);
export const calculateCompact=ctx=>exercise(ctx,true,checkPdfFormCalculationsDesktop);
