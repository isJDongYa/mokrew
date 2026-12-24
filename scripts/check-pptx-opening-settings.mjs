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
import {createHash} from 'node:crypto';
import {mkdirSync, readFileSync, writeFileSync} from 'node:fs';
import {basename,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

export const openingSettingsFixtures=['regressions/xsd-comment-extensions/pptx-vendor-design-revision-owners.pptx'];
const selector={scope:'overview', detail:true};
const sha=data=>createHash('sha256').update(data).digest('hex');
const settings=({lastView,readOnlyRecommended})=>({lastView,readOnlyRecommended});
const command=fields=>({kind:'presentation.setViewProperties', ...fields});
const view='ppt/viewProps.xml', advice='ppt/presProps.xml';
const diff=(before,after)=>Array.from(new Set([...Object.keys(before),...Object.keys(after)]))
  .filter(k=>!before[k]||!after[k]||!Buffer.from(before[k]).equals(after[k])).sort();

async function checkEngine(fixtures,out){
  mkdirSync(out,{recursive:true});
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const inputs={P196:openingSettingsFixtures[0], P213:'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx',
    P217:'regressions/xsd-modify-verifier/pptx-transitional-portable-modify-verifier.pptx'};
  const inspect=doc=>settings(doc.preview({view:'pptx-agent-ast',selector}).pptx.viewProperties);
  const secret='Mokrew 口令🧪 sample';
  const report=[];
  for (const [id,fixture] of Object.entries(inputs)) {
    const input=readFileSync(join(fixtures,fixture)),original=unzipSync(input);
    const file=join(out,basename(fixture));
    writeFileSync(file,input);
    const session=open(file,readFileSync(file));
    const locked=id!=='P196';
    try{
      const before=inspect(session);
      assert.equal(before.readOnlyRecommended,!locked);
      const next={lastView:before.lastView==='notesView'?'sldSorterView':'notesView',readOnlyRecommended:locked};
      if(locked){
        assert.throws(()=>session.apply(command(next)));
        assert.throws(()=>session.assertEditable(secret+'x'));
        session.assertEditable(secret);
      }else session.assertEditable();
      for(const fields of [{lastView:'typo'},{readOnlyRecommended:'true'}]){
        assert.throws(()=>session.apply(command(fields)));
        assert.deepEqual(inspect(session),before);
      }
      const edits=[];
      for(const [key,value] of Object.entries(next)){
        const state=inspect(session),after={...state,[key]:value};
        const op=command({[key]:value});
        session.preflight(op);
        assert.deepEqual(inspect(session),state);
        const changed=session.apply(op);
        assert.ok(changed.changed);
        assert.deepEqual(inspect(session),after);
        assert.ok(session.undo());assert.deepEqual(inspect(session),state);
        assert.ok(session.redo());assert.deepEqual(inspect(session),after);
        assert.ok(changed.changedParts.includes(key==='lastView'?view:advice),JSON.stringify(changed.changedParts));
        assert.ok(!changed.changedParts.includes(key==='lastView'?advice:view),JSON.stringify(changed.changedParts));
        edits.push({key,parts:changed.changedParts});
      }
      for(const archiveMode of ['incremental','full']){
        const path=join(out,id+'-'+archiveMode+'.pptx');
        writeFileSync(path,session.serialize({archiveMode}));
        const saved=readFileSync(path),parts=unzipSync(saved),changes=diff(original,parts);
        assert.ok(changes.includes(view)&&changes.includes(advice));
        assert.ok(changes.every(key=>[view,advice,'[Content_Types].xml','ppt/_rels/presentation.xml.rels'].includes(key)),JSON.stringify(changes));
        assert.match(Buffer.from(parts[view]).toString(),new RegExp('lastView="'+next.lastView+'"'));
        assert.match(Buffer.from(parts[advice]).toString(),new RegExp('readonlyRecommended[^>]+val="'+Number(locked)+'"'));
        assert.deepEqual(parts['ppt/presentation.xml'],original['ppt/presentation.xml']);
        const cold=open(path,saved);
        try{
          assert.deepEqual(inspect(cold),next);
          if(locked){
            assert.throws(()=>cold.apply(command(before)));
            assert.throws(()=>cold.assertEditable(secret+'x'));
            cold.assertEditable(secret);
          }else cold.assertEditable();
          const checks=[];
          for(const part of [view,advice])for(const edition of process.env.MOKREW_OOXML_2026_SCHEMA_DIR?['ecma-2016','iso-2026']:['ecma-2016']){
            const result=await cold.validateSchema({part,edition});
            assert.equal(result.invalidParts,0,JSON.stringify(result.issues.slice(0,2)));
            checks.push({part,edition,invalid:result.invalidParts});
          }
          assert.equal(cold.apply(command(before)).changed,true);
          assert.deepEqual(inspect(cold),before);
          report.push({id,fixture,input:sha(input),archiveMode,output:sha(saved),locked,before,edits,changes,after:next,checks});
        }finally{cold.close()}
      }
      assert.equal(sha(readFileSync(file)),sha(input));
    }finally{session.close()}
  }
  writeFileSync(join(out,'opening.json'),JSON.stringify({build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),report},null,2)+'\n');
  console.log('PPTX opening settings and independent modification gates',report.length);
}
if (pathToFileURL(resolve(process.argv[1])).href===import.meta.url) await checkEngine(...process.argv.slice(2));

export async function checkPptxOpeningSettings(context){
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}=context;
  const g=pptxGuideDesktopDriver(context);
  const name=basename(openingSettingsFixtures[0]),file=join(project,name);
  const input=readFileSync(file),outputs=[];
  const read=async()=>settings((await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',selector})).content.pptx.viewProperties);
  const item=label=>'[role^=menuitem][aria-label="'+label+'"]';
  const flag='建议只读打开';
  const radio='文件默认视图 · 幻灯片浏览';
  const open=async()=>{
    await g.tab('视图');
    await g.tool('文稿打开设置');
    await g.wait(item(flag),'read-only recommendation checkbox visible');
  };
  const check=async(label,value)=>{
    assert.equal(await evaluate(ui(item(label))+'.getAttribute("aria-checked")'),String(value));
  };
  const change=async(label,patch)=>{
    const prior=await read(),next={...prior,...patch};
    await open();
    await check(label,label===flag?prior.readOnlyRecommended:prior.lastView==='sldSorterView');
    await hit('change '+label,item(label));
    for(const [action,value] of [['apply',next],['撤销',prior],['重做',next]]){
      if(action!=='apply')await g.history(action);
      await until(async()=>JSON.stringify(await read())===JSON.stringify(value),action+' '+label);
      await g.painted();
    }
  };
  const reopen=async mode=>{
    const snapshot=await read();
    await saveDocument();
    const data=readFileSync(file);
    const delta=diff(unzipSync(input),unzipSync(data));
    assert.deepEqual(unzipSync(input)['ppt/presentation.xml'],unzipSync(data)['ppt/presentation.xml']);
    const id=await activeDocument();
    const title='.tab button.title[aria-label="'+name+'"]';
    await toggleMax(false);
    await hit('close the saved presentation',title+' ~ .tab-close');
    await until(()=>evaluate('!'+ui(title)),'cold tab removed');
    await host.runtime.dispatch('document.discard',{id});
    await openOffice(name,'.slide-surface');
    assert.notEqual(await activeDocument(),id);
    assert.equal((await g.status()).mode,mode);
    assert.deepEqual(await read(),snapshot);
    await shot('pptx-opening-settings-'+mode);
    await g.edit();
    await open();
    await check(flag,snapshot.readOnlyRecommended);
    await check(radio,true);
    await g.cancel();
    outputs.push({snapshot,mode,delta,sha256:sha(data)});
    writeFileSync(join(savedChecklistSamples,'opening-'+mode+'.pptx'),data);
  };
  await resize(1660,1020);
  await openOffice(name,'.slide-surface');
  assert.equal((await g.status()).mode,'read');
  assert.equal((await read()).readOnlyRecommended,true);
  await g.edit();
  await change(radio,{lastView:'sldSorterView'});
  await change(flag,{readOnlyRecommended:false});
  await reopen('edit');
  await change(flag,{readOnlyRecommended:true});
  await reopen('read');
  assert.equal(await evaluate('Boolean('+ui('.presentation-modify-unlock-dialog')+')'),false);
  writeFileSync(join(savedChecklistSamples,'opening-settings.json'),JSON.stringify({input:sha(input),outputs},null,2)+'\n');
  passed('PPTX-opening-settings-recommendation-independent-of-edit-permissions');
  await toggleMax(false);
}
