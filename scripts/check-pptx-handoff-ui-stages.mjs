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
// Run isolated Mokrew UI sequences or re-audit already captured files.
// Usage: MOKREW_TEST1_DIR=... MOKREW_DOCUMENT_TREE=... node <script> <new-output-dir>
//        node <script> <capture-root> --audit <reference-root>
import assert from 'node:assert/strict';
import {mkdirSync,readdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve,dirname,basename} from 'node:path';
import { tree as build, buildId } from './document-check.mjs';
import {execFileSync} from 'node:child_process';
import {unzipSync} from 'fflate';
import {sha256,changedParts} from './pptx-external-agent-roundtrip.mjs';
import {equivalentHandoff} from './pptx-handoff-equivalence.mjs';
import {pageCases,designCases,importCases} from './pptx-handoff-pages.mjs';
import {mediaCases,linkedCases,linkedPictureFixture,inspectMediaPackage} from './pptx-handoff-media.mjs';
import {smartCases} from './pptx-handoff-smart.mjs';
import {textCases} from './pptx-handoff-text.mjs';
import {referenceCases} from './pptx-handoff-references.mjs';
import {gridCases} from './pptx-handoff-grid.mjs';
import {shapeCases,themeCases} from './pptx-handoff-shapes.mjs';
import {basicCases,inspectBasic} from './pptx-handoff-basic.mjs';

const fixtures=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
const fingerprint=buildId();
const bundle=resolve(build,'../../..');
const target=process.platform==='darwin' && bundle.endsWith('.app') && join(bundle,'Contents/Resources/app')===build ? bundle : build;
const groups={basic:Object.keys(basicCases),primary:['P054','P061','P063','P094','P047'],
  more:['P101','P123','P106','P070','P099','P144','P115'],combo:['P124'],workbook:['P078','P096'],
  diagram:['P111','P065'],strict:['P084'],timing:['P104'],pages:Object.keys(pageCases),design:Object.keys(designCases),
  import:Object.keys(importCases),media:Object.keys(mediaCases),smart:Object.keys(smartCases),linked:Object.keys(linkedCases),
  grid:Object.keys(gridCases).filter(code=>code!=='P079'),references:Object.keys(referenceCases),
  words:Object.keys(textCases),objects:Object.keys(shapeCases),theme:Object.keys(themeCases)};
const set=process.env.MOKREW_HANDOFF_UI_SET??'primary';
const textForms=['P067','P068','P119','P121'];
const content=['P051','P071','P072','P073','P081','P082','P113','P114','P118','P125'];
const group=Object.keys(groups).find(key => groups[key].includes(set));
const cases=set==='connections'?['P130','P131']:set==='all'?Object.values(groups).flat():set==='textForms'?textForms
  :set==='content'?content:set==='images'?content.filter(code=>!['P073','P113'].includes(code))
  :set==='iconsAndInk'?['P073','P113']:set==='shapes'?groups.objects.filter(code=>!content.includes(code))
  :set==='nativeText'?groups.words.filter(code=>!textForms.includes(code)):groups[set] ?? (group ? [set] : undefined);
assert.ok(cases,'unknown handoff group '+set);
const modes=['inplace','saveAs'];
const root=resolve(process.argv[2]);
const audit=process.argv[3]==='--audit';
const reference=audit?resolve(process.argv[4]):join(root,'reference');
const read=path=>JSON.parse(readFileSync(path,'utf8'));
// Optional cold-open copies from the External no-edit controls. Keep the original
// test1 workspace for the desktop. Only replace the isolated project copy.
const controls=process.env.MOKREW_HANDOFF_CONNECTION_CONTROLS;
const inputs=controls?join(root,'controls'):fixtures;
if(controls){
  assert.equal(set,'connections');
  if(!audit)mkdirSync(root);
  if(!audit)mkdirSync(inputs);
  for(const code of cases){
    const directory=join(resolve(controls),code),record=read(join(directory,'done.json'));
    const original=readFileSync(join(fixtures,shapeCases[code]));
    assert.equal(sha256(original),record.input);
    assert.equal(basename(record.verify.file),record.verify.file);
    const copy=readFileSync(join(directory,record.verify.file));
    assert.equal(sha256(copy),record.output);
    assert(record.close.end<=record.save.birth && record.save.end<=record.verify.birth && record.verify.quit);
    const target=join(inputs,shapeCases[code]);
    if(!audit)writeFileSync(target,copy,{flag:'wx'});
    assert.deepEqual(readFileSync(target),copy);
  }
}
if(!audit){
  if(!controls)mkdirSync(root);
  assert.ok(cases.every(code => /^P[0-9]+[a-zA-Z0-9]*$/u.test(code)));
  const filter=['--test-name-pattern=^('+cases.join('|')+') '];
  execFileSync(process.execPath,[...filter,'scripts/check-pptx-handoff-stages.mjs',inputs,reference],{stdio:'inherit',
    env:{...process.env,MOKREW_HANDOFF_UI_SET:cases.every(code=>shapeCases[code]||themeCases[code])?'objects':group ?? set,
      ...(cases.some(code=>content.includes(code))?{MOKREW_HANDOFF_CANVAS:root}:{})}});
  for(const code of cases)for(const mode of modes){
    const area=join(root,'runs',code,mode);
    mkdirSync(area,{recursive:true});
    execFileSync(process.execPath,['scripts/check-desktop.mjs',target],{stdio:'inherit',timeout:480000,
      env:{...process.env,MOKREW_DOCUMENT_TREE:build,
        MOKREW_CHECKLIST_SAVED:area,MOKREW_TEST_DESKTOP_TEMP_DIR:area,MOKREW_TEST_SCREENSHOTS:area,MOKREW_PPTX_SCENARIO_ONLY:'1',
        MOKREW_PPTX_SCENARIO:'handoffUiStages',MOKREW_HANDOFF_UI_REFERENCE:reference,
        ...(controls?{MOKREW_HANDOFF_EXTERNAL_SOURCE:join(inputs,shapeCases[code])}:{}),
        MOKREW_HANDOFF_UI_CASE:code,MOKREW_HANDOFF_UI_MODE:mode}});
  }
}

const records=[],pilots=[];
const files=readdirSync(root,{recursive:true}).filter(f=>f.endsWith('/desktop.json')).sort();
for(const path of files){
  const report=read(join(root,path));
  const {code,mode,fixture,source,stages}=report;
  if(!cases.includes(code)||!modes.includes(mode))continue;
  assert.equal(report.tree,fingerprint);
  if(report.error){
    if(!audit)assert.fail(report.error);
    pilots.push({code,mode,error:report.error,steps:stages.filter(v=>v.reopened).map(v=>v.step)});
    continue;
  }
  assert.deepEqual(stages.map(s=>s.step),['A','B','C']);
  const control=join(reference,code),dir=dirname(join(root,path));
  const manifest=read(join(control,'report.json'));
  assert.equal(manifest.tree,fingerprint);assert.equal(manifest.fixture,fixture);
  let bytes=readFileSync(join(inputs,fixture));
  if(controls){
    assert.equal(fixture,shapeCases[code]);
    const record=read(join(resolve(controls),code,'done.json'));
    assert.equal(sha256(readFileSync(join(fixtures,fixture))),record.input);
    assert.equal(sha256(bytes),record.output);
    report.externalNoEdit={input:record.input,output:record.output};
  }
  if((shapeCases[code]||referenceCases[code])&&manifest.preparation){
    assert.equal(sha256(bytes),manifest.original);assert.notEqual(manifest.source,manifest.original);
    const derived=readFileSync(join(control,'input.pptx'));
    assert.deepEqual(changedParts(bytes,derived),manifest.preparation.changed);
    report.original=manifest.original;report.preparation=manifest.preparation;
    bytes=derived;
  }
  if(linkedCases[code]){
    assert.equal(sha256(bytes),manifest.original);assert.equal(report.original,manifest.original);
    bytes=linkedPictureFixture(bytes);
  }
  assert.equal(sha256(bytes),source);assert.equal(source,manifest.source);
  assert.equal(sha256(readFileSync(join(control,'input.pptx'))),source);
  if(importCases[code]){
    assert.deepEqual(report.import,read(join(control,'donor.json')));
    assert.equal(sha256(readFileSync(join(control,'donor.pptx'))),report.import.copied);
    assert.equal(sha256(readFileSync(join(fixtures,report.import.donor))),report.import.original);
    assert.equal(report.import.copied!==report.import.original,code==='P062Link');
  }
  const handles=new Set(),original=bytes;
  const thread=code==='P099'||code==='P144';
  for(const [i,s] of stages.entries()){
    const expected=manifest.stages[i];
    assert.equal(s.kind,expected.kind);
    const observed=structuredClone(expected.observed);
    if(thread){
      const earlier=i?stages[i-1].observed.replies:manifest.baseline.replies;
      for(const [index,reply] of earlier.entries()){
        assert.equal(observed.replies[index][2],reply[2]);
        observed.replies[index]=reply;
      }
      if(i!==1){
        const [author,time,text]=s.observed.replies.at(-1);
        assert.equal(author,'mokrew');assert.equal(text,observed.replies.at(-1)[2]);
        assert.ok(s.replyWindow[0]<=Date.parse(time)&&Date.parse(time)<=s.replyWindow[1]);
        observed.replies[observed.replies.length-1]=[author,time,text];
      }
    }
    assert.deepEqual(s.observed,observed);
    if(code==='P115')for(const k of ['liveLabel','preSaveLabel','coldLabel'])assert.equal(s[k],observed.flow.labels[1]);
    assert.equal(s.prior,sha256(bytes));assert.equal(s.start.version,s.prior);
    if(i)assert.equal(s.start.id,stages[i-1].reopened.id);
    const two=code==='P101'&&i!==1;
    // Outline width and colour are two distinct ribbon edits. Check both
    // history steps, including the intermediate state reached on undo/redo.
    const intermediates={P104A:4,P057A:1,P068A:1,P087B:1,P053B:1,P109B:1,P135B:1,P134C:1}[code+s.step]??0;
    assert.equal(s.checkpoints?.length??0,intermediates,code+' '+s.step);
    const sequence=intermediates!==0;
    const lifecycle=sequence?[s.start,...s.checkpoints.map(p=>p.state),s.live,...s.checkpoints.map(p=>p.undo).reverse(),s.undo,
      ...s.checkpoints.map(p=>p.redo),s.redo,s.saved]:two?[s.start,s.widthOnly,s.live,s.undoHeight,s.undo,s.redoWidth,s.redo,s.saved]:[s.start,s.live,s.undo,s.redo,s.saved];
    assert.ok(lifecycle.every((v,i)=>v.id===s.start.id&&(!i||v.revision>lifecycle[i-1].revision)));
    const edits=two?2:intermediates+1;
    const forward=Array.from({length:edits+1},(_,index)=>index);
    const cursors=[...forward,...forward.slice(0,-1).reverse(),...forward.slice(1),edits];
    assert.deepEqual(lifecycle.map(v=>v.dirty),cursors.map((n,j)=>Boolean(n)&&j!==cursors.length-1));
    assert.deepEqual(lifecycle.map(v=>v.cursor),cursors);
    assert.deepEqual(lifecycle.map(v=>v.astRevision),cursors.map((_,j)=>Math.min(j,cursors.length-2)));
    assert.equal(s.saved.name,mode==='inplace'?basename(fixture):'handoff-'+code+'-'+s.step+'.pptx');
    assert.equal(s.saved.cleanCursor,s.saved.cursor);
    assert.equal(s.reopened.name,s.saved.name);
    assert.equal(s.reopened.cursor,0);assert.equal(s.reopened.astRevision,0);
    assert.equal(s.reopened.dirty,false);
    handles.add(s.start.id);assert.ok(!handles.has(s.reopened.id));
    const persisted=readFileSync(join(dir,s.step+'.pptx'));
    const native=readFileSync(join(control,s.step+'.pptx'));
    assert.equal(sha256(native),expected.to);
    assert.equal(sha256(persisted),s.output);
    if(referenceCases[code]||gridCases[code]){
      assert.equal(s.output,expected.to,'the desktop and the native command must produce identical documents');
      if(code.startsWith('P091'))for(const [phase,index] of [['live',i+1],['undo',i],['redo',i+1],['reopened',i+1]]){
        const colors=code==='P091Reset'?['#256A91','#932582','#256A91','#236F78']:['#256A91','#256A91','#256A91','#932582'];
        assert.equal(s.edge[phase].color,colors[index]);
        assert.ok(s.edge[phase].height>0&&parseFloat(s.edge[phase].width)>0);
      }
    }
    if(themeCases[code])assert.equal(s.output,expected.to,'theme inheritance after reopen');
    if(basicCases[code]){
      assert.equal(s.output,expected.to);
      s.physical=inspectBasic(code,i,observed,s.parts,persisted,sha256);
      if(i===2){
        if(code==='P050')assert.deepEqual(s.check,{plans:[observed.shown,observed.shows[0][1]],note:observed.notes[2]});
        else assert.deepEqual(s.check.values,observed.charts.map(c=>c.series.map(s=>s.values.map(String))));
      }
    }
    if(content.includes(code)){
      assert.equal(s.output,expected.to,'entire archive including raster bytes must match the independent control');
      if(['P072','P073','P113'].includes(code)){
        const source=unzipSync(original),current=unzipSync(persisted);
        const unchanged=Object.keys(source).filter(name=>/^ppt\/(ink|media)\//u.test(name));
        assert.ok(unchanged.length>1);
        s.sourceAssets=Object.fromEntries(unchanged.map(name=>{
          assert.deepEqual(current[name],source[name]);return [name,sha256(source[name])];
        }));
        if(code==='P073'){
          assert.match(Buffer.from(current['ppt/media/image1.svg']).toString('utf8'),/fill:#224466 !important;/u);
          if(i>0)assert.deepEqual(current['ppt/media/image2.svg'],source['ppt/media/stroke-only-icon.svg']);
        }
        if(code==='P113'){
          for(const id of i===2?['71','72']:['71']){
            const trace=Buffer.from(current['ppt/ink/mokrew-ink-256-'+id+'.xml']).toString('utf8');
            assert.match(trace,/85 680 27,2201 2466 89,4318 85 40<\/trace>/u);
            assert.ok(trace.includes('value="#D54D28"')&&trace.includes('value="0.105833" units="cm"'));
          }
        }
      }
    }
    assert.equal(s.saved.version,s.output);assert.equal(s.reopened.version,s.output);
    assert.deepEqual(changedParts(bytes,persisted),expected.parts);
    assert.deepEqual(s.parts,expected.parts);
    const comparison=equivalentHandoff(code,s.step,original,persisted,native,s.observed);
    assert.deepEqual(s.referenceDelta,comparison.delta);
    if(comparison.delta.length)assert.deepEqual(s.comparison,comparison);
    if(code==='P106'&&i===2)assert.deepEqual(s.comparison,stages[1].comparison);
    if(code==='P117'&&i)assert.deepEqual(s.comparison,stages[0].comparison);
    const all=Object.entries(unzipSync(persisted)).filter(([p])=>!p.endsWith('/'))
      .sort(([a],[b])=>a<b?-1:a>b?1:0);
    const same=all.filter(([p])=>!s.parts.includes(p));
    assert.equal(same.length,s.unchanged);
    const digest=parts=>sha256(JSON.stringify(parts.map(([p,data])=>[p,sha256(data)])));
    s.allPartsDigest=digest(all);s.unchangedDigest=digest(same);
    s.changedHashes=Object.fromEntries(all.filter(([p])=>s.parts.includes(p)).map(([p,v])=>[p,sha256(v)]));
    s.reference=expected.to;
    if(mediaCases[code]||linkedCases[code])s.media=inspectMediaPackage(code,s.step,original,persisted,sha256,s.parts);
    bytes=persisted;
  }
  records.push(report);
}
assert.equal(records.length,cases.length*modes.length);
for(const code of cases){
  const pair=modes.map(mode=>records.find(r=>r.code===code&&r.mode===mode));
  assert.ok(pair.every(Boolean));
  const content=r=>r.stages.map(v=>v.comparison?v.reference:v.allPartsDigest);
  assert.deepEqual(content(pair[0]),content(pair[1]));
}
writeFileSync(join(root,'handoff-ui-stages.json'),JSON.stringify({tree:fingerprint,records,pilots},null,2)+'\n');
console.log('Mokrew handoff UI verified: '+records.length+' sequences, '+records.length*3+' independent physical files, '+pilots.length+' failed pilot sequences kept separately');
