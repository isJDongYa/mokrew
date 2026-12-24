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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {fixture,filename,id,styles,values,missing,token} from './docx-ligature-cases.mjs';
export const files=[filename];
const enabledCase='typeLigatures',disabledCase='typeLegacy';
const tags=['liga','clig','hlig','dlig'];
const flags=raw=>tags.map(tag=>{
  const match=new RegExp('"'+tag+'"(?: ([01]))?','u').exec(raw);
  return match?Number(match[1]??1):undefined;
});
export async function checkLigatures(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,enabled=key===enabledCase;
  assert.ok(enabled || key===disabledCase);
  const file=join(c.project,filename),copy=assertTestCopy(c.project,filename);
  assert.ok(copy.hash.startsWith('a49c12be6ebe'));
  const d=localDocxDriver(c);
  await c.resize(1660,1130);
  const face=await c.evaluate(`(()=>{
    const families=['Baskerville','Hoefler Text','Palatino','Didot','Big Caslon','Times New Roman','Georgia'];
    function width(family,active){
      const e=document.createElement('span');
      Object.assign(e.style,{position:'absolute',whiteSpace:'pre',fontFamily:family,fontSize:'17pt',
        fontFeatureSettings:'"liga" '+active+', "clig" 0, "hlig" 0, "dlig" 0'});
      e.textContent=${JSON.stringify(token)}; document.body.append(e);
      try{return e.getBoundingClientRect().width}finally{e.remove()}
    }
    return families.map(family=>({family,on:width(family,1),off:width(family,0)})).find(v=>Math.abs(v.on-v.off)>0.5);
  })()`);
  assert.ok(face);
  writeFileSync(file,fixture(readFileSync(file),{enabled,family:face.family}));
  const evidence={source:copy.hash,face,enabled,steps:[]};
  const paragraph=n=>'.document-body .office-page:not(.word-measure):not([hidden]) p[data-paragraph="'+id(n)+'"]';
  const selector=n=>paragraph(n)+' [data-word-declared-font]';
  const inspect=async(step,changed)=>{
    const expected=[...styles,'standard','futureCombination'];if(changed)expected[0]='all';
    await c.until(async()=>values((await d.word()).blocks[0])[0][1]===expected[0],step+' AST option');
    const ast=(await d.word()).blocks.slice(0,18).map(values);
    const view=await c.until(()=>c.evaluate(`(()=>{
      const items=${JSON.stringify(expected.map((_,i)=>selector(i)))}.map(q=>document.querySelector(q));
      if(items.some(item=>!item))return;
      if(items[0].style.fontFeatureSettings.includes('"liga" 0')===${changed})return;
      return items.map(item=>{
        const css=getComputedStyle(item);
        return {ink:item.textContent,font:item.dataset.wordDeclaredFont,settings:css.fontFeatureSettings,width:item.getBoundingClientRect().width};
      });
    })()`),step+' shaped runs');
    const {root}=await c.call('DOM.getDocument');
    for(const n of [0,1,16]){
      const {nodeId}=await c.call('DOM.querySelector',{nodeId:root.nodeId,selector:selector(n)});
      view[n].faces=(await c.call('CSS.getPlatformFontsForNode',{nodeId})).fonts;
    }
    evidence.steps.push({step,view,ast,cursor:(await d.status()).cursor});
    d.record('ligature',null,evidence);
    for(const [n,item] of view.entries()){
      assert.equal(item.ink,token);assert.equal(ast[n][0][1],expected[n]);assert.equal(ast[n][0][2],enabled);
      const mask=enabled?styles.indexOf(expected[n]):0;
      if(n!==17)assert.deepEqual(flags(item.settings),tags.map((_,index)=>Number(!!(mask&(1<<index)))));
      else assert.equal(item.settings,'normal');
    }
    assert.ok(view[16].faces.length&&view[16].faces.every(f=>f.familyName!==missing&&f.glyphCount>0));
    assert.equal(view[16].font,missing);
    const count=i=>view[i].faces.reduce((n,f)=>n+f.glyphCount,0);
    if(!changed && enabled){
      assert.ok(Math.abs(view[0].width-view[1].width)>0.25);
      assert.ok(count(1)<count(0));
    }
    if(!enabled)assert.equal(count(0),count(1));
    await c.shot('ligature-'+step);
  };
  await d.scenario(filename);
  await c.call('DOM.enable');await c.call('CSS.enable');
  await inspect('initial',false);
  const target=paragraph(0);
  assert.equal(await d.select(target,target,0,token.length),token);
  await c.mouseClick('.document-ribbon:not([hidden]) button[aria-label="字体设置"]:enabled');
  const dialog='dialog.word-settings[open] ';
  await d.observe(dialog+'[role=tab][aria-label="字符间距"]');
  await c.mouseClick(dialog+'[role=tab][aria-label="字符间距"]');
  const field=dialog+'select[name="ligatures"]';
  const option=await c.evaluate('(()=>{const el=document.querySelector('+JSON.stringify(field)+');return [el.disabled,el.value,Array.from(el.options).map(o=>o.value).filter(Boolean)]})()');
  assert.deepEqual(option,[!enabled,'none',styles]);
  if(!enabled){
    await c.shot('ligature-disabled');await d.press('Escape','Escape',27);
    assert.equal((await d.status()).cursor,0);copy.check();c.passed('OpenType compatibility off');return;
  }
  await d.fill('ligatures','all');await c.shot('ligature-all');await d.submit();
  await inspect('edited',true);await d.history('撤销');await inspect('undo',false);await d.history('重做');await inspect('redo',true);
  await c.saveDocument();copyFileSync(file,join(c.savedChecklistSamples,'ligature.docx'));
  await c.reopenSavedOffice(filename,'.office-page');await inspect('reopened',true);
  copy.check();c.passed('MX-031');
}
