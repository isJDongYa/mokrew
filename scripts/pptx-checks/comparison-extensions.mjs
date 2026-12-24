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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterEach, test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { installed } from '../document-check.mjs';
import { readToolResult, withAgentWorkspace } from '../document-agent-fixture.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { archiveModes, writeCopy } from './support/native-edits.mjs';

const { read: sample, output, build } = decks('comparison-extensions');
const { createPptxDocumentSession: open } = await runtime();
const { compareVersions } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/comparison.js');
const file = sample('pptx-42-notes-and-handout-masters.pptx');
const groupName = 'pptx-02-shapes-groups-and-layering.pptx';
const group = sample(groupName);

const copies = new Set();
function openCopy(data = file) {
  const doc = open('compare.pptx', data, { agentAccess:{comments:false} });
  copies.add(doc);
  return doc;
}
afterEach(() => {
  for (const doc of copies) doc.close();
  copies.clear();
});

const pair=(before,after,selector={})=>after.compare({scope:'comparison',against:{id:'reference'},limit:100,...selector},
  false,before).pptx;
const hosts={
  presentation:'ppt/presentation.xml', presentationProperties:'ppt/presProps.xml',
  viewProperties:'ppt/viewProps.xml', master:'ppt/slideMasters/slideMaster1.xml',
  layout:'ppt/slideLayouts/slideLayout1.xml', notesMaster:'ppt/notesMasters/notesMaster1.xml',
  handoutMaster:'ppt/handoutMasters/handoutMaster1.xml', notes:'ppt/notesSlides/notesSlide1.xml',
  theme:'ppt/theme/theme1.xml',
};

function withExtensions(key,value,prefix='qa',count=1) {
  const archive=unzipSync(file);
  for (const [kind,path] of Object.entries(hosts)) {
    const tag=kind==='theme'?'a':'p';
    const xml=strFromU8(archive[path]);
    const end=xml.match(/<\/[ap]:\w+>\s*$/u)?.[0];
    assert(end,path);
    const close='</'+tag+':extLst>';
    const child='<'+tag+':ext uri="urn:private-slot-'+key+'"><'+prefix+':probe xmlns:'+prefix+
      '="urn:private-namespace" attr="'+value+'"><'+prefix+':sub>'+value+'</'+prefix+':sub></'+prefix+':probe></'+tag+':ext>';
    const body=xml.slice(0,-end.length);
    const result=body.endsWith(close) ? body.slice(0,-close.length)+child.repeat(count)+close :
      body+'<'+tag+':extLst>'+child.repeat(count)+close;
    archive[path]=strToU8(result+end);
  }
  return zipSync(archive);
}

test('nine non-slide AST hosts, nested opaque content, scope and namespace alias',()=>{
  const original=openCopy();
  const next=openCopy(withExtensions('locked','PRIVATE_VALUE_1'));
  const result=pair(original,next);
  assert.deepEqual(result.counts,{extension:9});
  assert.deepEqual(result.differences.items.map(x=>x.hostKind).sort(),Object.keys(hosts).sort());
  for (const row of result.differences.items) {
    assert.equal(row.partPath,hosts[row.hostKind]);
    assert.equal(row.before,null);
    assert.match(row.after,/^[a-f0-9]{64}$/u);
    assert(!row.slideId && !row.shapeId && !row.restore);
    assert.equal(row.name,'qa:probe');
  }
  assert.doesNotMatch(JSON.stringify(result),/private-slot|private-namespace|PRIVATE_VALUE|<qa:|lexical/u);
  assert.equal(pair(original,next,{page:1}).differences.total,0);
  assert.equal(pair(original,next,{slideId:'256'}).differences.total,0);
  assert.throws(()=>pair(original,next,{shapeId:'2'}),/多个幻灯片.*页码/u);
  const alias=openCopy(withExtensions('locked','PRIVATE_VALUE_1','different'));
  assert.equal(pair(next,alias).differences.total,0);
  const update=openCopy(withExtensions('locked','PRIVATE_VALUE_2'));
  const fields=pair(next,update,{ignoreStyles:true}).differences.items;
  assert.equal(fields.length,9);
  assert(fields.every(x=>x.before && x.after && x.before!==x.after));
  const second=openCopy(withExtensions('other','PRIVATE_VALUE_2'));
  assert.equal(pair(update,second).differences.total,18,'a different extension URI is not the same slot');
  const duplicate=openCopy(withExtensions('locked','PRIVATE_VALUE_1','qa',2));
  assert.equal(pair(next,duplicate).differences.total,9,'duplicate siblings must not collapse');
});

test('compare native settings directly, fields survive disabled styles and never leak through shape scope',()=>{
  const archive=unzipSync(group), key='ppt/presProps.xml';
  archive[key]=strToU8(strFromU8(archive[key]).replace('val="32767"','val="220"')
    .replace(/<p:ext [^>]*><p15:chartTrackingRefBased [^>]*\/><\/p:ext>/u,'')
    .replace('discardImageEditData val="0"','discardImageEditData val="1"'));
  const a=openCopy(group), b=openCopy(zipSync(archive));
  const rows=pair(a,b,{ignoreStyles:true}).differences.items;
  assert.deepEqual(rows.map(t=>[t.kind,t.field,t.before,t.after]),[
    ['presentation','defaultImageDpi',32767,220],
    ['presentation','discardImageEditData',false,true],
    ['presentation','chartTrackingRefBased',true,null],
  ]);
  assert(rows.every(t=>t.hostKind==='presentationProperties' && t.partPath===key));
  assert.equal(pair(a,b,{page:3}).differences.total,0);
  assert.equal(pair(a,b,{slideId:'258',shapeId:'5'}).differences.total,0);
});

test('unrelated document properties, protected parts and unreferenced themes are excluded',()=>{
  const archive=unzipSync(file), theme=hosts.theme, extra='ppt/theme/theme999.xml';
  const original=strFromU8(archive[theme]);
  const payload='<a:extLst><a:ext uri="urn:unrelated"><qa:secret xmlns:qa="urn:unrelated" value="PRIVATE_TOKEN"/></a:ext></a:extLst>';
  archive[extra]=strToU8(original.replace('</a:theme>',payload+'</a:theme>'));
  const content='[Content_Types].xml';
  archive[content]=strToU8(strFromU8(archive[content]).replace('</Types>',
    '<Override PartName="/'+extra+'" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>'));
  const a=openCopy(file), b=openCopy(zipSync(archive));
  assert(b.ast().presentation.themes.some(t=>t.partPath===extra));
  assert.equal(pair(a,b).differences.total,0);
  const before={ast:a.ast(),snapshot:'s0',entries:new Map(),origin:'synthetic'};
  const after={ast:{...a.ast(),source:{...a.ast().source,comparisonExtensions:[
    ...a.ast().source.comparisonExtensions,
    ...['docProps/custom.xml','ppt/comments/comment1.xml','_xmlsignatures/sig1.xml','ppt/embeddings/private.xml']
      .map(partPath=>({partPath,hostKind:'theme',name:'private',key:'private',position:0,fingerprint:'private'})),
  ]}},snapshot:'s1',entries:new Map(),origin:'synthetic'};
  assert.equal(compareVersions(after,before,{},true).differences.total,0);
});

test('internal UI review filters before pagination and never invokes supplied selector callbacks',()=>{
  const a=openCopy(file), b=openCopy(withExtensions('ui','PRIVATE_TOKEN'));
  const before={ast:a.ast(),snapshot:'base',origin:'synthetic',entries:a.entries()};
  const after={ast:b.ast(),snapshot:'live',origin:'synthetic',entries:b.entries()};
  const selector={snapshot:'live',baselineSnapshot:'base',limit:2,review:()=>assert.fail('executable selector')};
  const query=(offset,kind)=>compareVersions(after,before,{...selector,offset},false,undefined,k=>k===kind);
  assert.equal(query(0,'presentation').differences.total,0);
  let offset=0;
  const rows=[];
  while (offset!==undefined) {
    const page=query(offset,'extension');
    assert.equal(page.differences.total,9);
    rows.push(...page.differences.items);
    offset=page.differences.nextOffset;
  }
  assert.deepEqual(rows,pair(a,b).differences.items);
  const controller=new AbortController();
  controller.abort();
  assert.throws(()=>compareVersions(after,before,{},false,controller.signal),{name:'AbortError'});
});

const shape=(id,text)=>({type:'shape',id,text});
const slide=(id,...elements)=>({id,elements});
function compareSlides(previous,current,selector) {
  const version=(slides,snapshot)=>({
    ast:{presentation:{slides,customShows:[{name:'PRIVATE_SHOW_'+snapshot}]}},
    snapshot,entries:new Map(),origin:'synthetic',
  });
  return compareVersions(version(current,'live'),version(previous,'old'),selector,false);
}
test('shape selection identifies a unique owning page, catches deletions, rejects stale or ambiguous IDs',()=>{
  const nested={type:'group',id:'9',name:'Station channels',children:[shape('5','child')]};
  const previous=[slide('256',shape('2','PRIVATE_OLD')),slide('257',nested)];
  const current=[slide('256',shape('2','PRIVATE_NEW')),slide('257',{...nested,children:[]})];
  const selection={shapeId:'5'};
  const result=compareSlides(previous,current,selection);
  assert.equal(result.slideId,'257');
  assert.deepEqual(result.counts,{'shape-deleted':1});
  const [only]=result.differences.items;
  assert.equal(only.slideId,'257');
  assert.equal(only.shapeId,'5');
  assert.deepEqual(only.groupPath,['9']);
  assert(!only.restore);
  assert.doesNotMatch(JSON.stringify(result),/PRIVATE_/u);
  assert.deepEqual(compareSlides(current,previous,selection).counts,{'shape-added':1});
  assert.throws(()=>compareSlides(previous,current.slice(0,1),selection),/幻灯片已删除/u);
  assert.throws(()=>compareSlides(previous,current,{shapeId:'123'}),/未找到/u);
  const collision=[slide('256',shape('5','PRIVATE_OTHER')),current[1]];
  assert.throws(()=>compareSlides(previous,collision,selection),/多个幻灯片.*页码/u);
  assert.deepEqual(compareSlides(previous,collision,{page:2,...selection}).counts,{'shape-deleted':1});
});

test('page and shape ambiguity require confirmation without exposing unselected candidates',()=>{
  const deck=[slide('256',shape('5','PRIVATE_TWIN')),slide('257',shape('6','PRIVATE_TWIN')),
    slide('258',shape('7','PRIVATE_CHANGED'))];
  const changed=[deck[0],deck[1],{...deck[2],hidden:true}];
  assert.deepEqual(compareSlides(deck,changed,{page:3}).counts,{slide:1});
  for (const selector of [{page:1},{shapeId:'5'},{slideId:'256',shapeId:'5'}]) {
    const selected=compareSlides(deck,changed,selector);
    assert.deepEqual(selected.counts,{'slide-ambiguous':1});
    const [row]=selected.differences.items;
    assert(row.requiresConfirmation && !row.restore);
    assert.equal(row.slideId,'256');
    assert.deepEqual(row.before,['256']);
    assert.deepEqual(row.after,['256']);
    assert.doesNotMatch(JSON.stringify(selected),/PRIVATE_|257|258/u);
  }
  const twins=[slide('256',shape('5','A'),shape('6','A'))];
  const identical=[structuredClone(twins[0])];
  const selected=compareSlides(twins,identical,{page:1,shapeId:'5'});
  assert.deepEqual(selected.counts,{'shape-ambiguous':1});
  const [row]=selected.differences.items;
  assert(row.requiresConfirmation && !row.restore);
  assert.equal(row.shapeId,'5');
  assert.deepEqual(row.before,['5']);
  assert.deepEqual(row.after,['5']);
});


test('unpaired or reassigned parent groups never imply a safe deletion',()=>{
  const child=shape('5','selected');
  const group=(id,name,...children)=>({id,name,type:'group',children});
  const owner=group('9',undefined,child);
  const anon=[slide('256',owner)];
  const emptied=[slide('256',{...owner,children:[]})];
  const fixed=shape('6','PRIVATE_OTHER_A'), other=shape('7','PRIVATE_OTHER_B');
  const before=[slide('256',group('8','Group one',fixed,child),group('9','Group two',other))];
  const after=[slide('256',group('8','Group one',fixed),group('9','Group two',other,child))];
  const doubled=[slide('256',group('8','Group one',fixed,child),group('9','Group two',other,child))];
  for (const [i,[base,next]] of [[anon,emptied],[emptied,anon],[before,after],[after,before],[doubled,before]].entries()) {
    const result=compareSlides(base,next,{shapeId:'5'});
    assert.deepEqual(result.counts,{'shape-ambiguous':1},'case '+i);
    const [row]=result.differences.items;
    assert.equal(row.shapeId,'5');
    assert.equal(row.slideId,'256');
    assert.equal(row.basis,'unmatched-parent');
    assert(row.requiresConfirmation && !row.restore);
    assert(row.before.concat(row.after).every(id=>id==='5'));
    assert.doesNotMatch(JSON.stringify(result),/PRIVATE_|Group one|Group two/u);
  }
});

// The agent must return the same differences as the reopened sessions,
// including ordering, identity and scope across snapshot-pinned pages.
async function checkAgent(data, selected, expectations, archiveMode) {
  await withAgentWorkspace(output, async (root, engine) => {
    const {id:workspace} = await engine.dispatch('workspace.add', {path:root});
    const read = (id,pptx) => readToolResult(engine,workspace,'document_read',{id,pptx});
    const unchanged = ({mode,dirty,revision,readSource}) =>
      assert.deepEqual({mode,dirty,revision,readSource},{mode:'read',dirty:false,revision:0,readSource:'live'});
    async function copy(name,bytes) {
      const path=join(root,name+'.pptx');
      writeFileSync(path,bytes);
      const {id}=await engine.dispatch('document.open',{workspace,path});
      const {content,document}=await read(id,{scope:'slides'});
      unchanged(document);
      assert.equal(content.pptx.slides.total,3);
      return {id,path,bytes,snapshot:content.snapshot};
    }
    const before=await copy('original',group), after=await copy('edited',data);
    const results=[];
    for (const [from,to,expected] of [[before,after,expectations[0]],[after,before,expectations[1]]]) {
      const query = selector => read(to.id,{scope:'comparison',against:{id:from.id},
        snapshot:to.snapshot,baselineSnapshot:from.snapshot,...selected,...selector});
      const rows=[];
      for (let offset=0; offset<2; offset++) {
        const {document,baseline,content}=await query({offset,limit:1});
        unchanged(document);
        unchanged(baseline);
        assert.equal(content.snapshot,to.snapshot);
        const {counts,differences,current,baseline:base}=content.pptx;
        assert.equal(base.snapshot,from.snapshot);
        assert.equal(current.snapshot,to.snapshot);
        assert.deepEqual(counts,expected.counts);
        assert.equal(differences.total,2);
        assert.equal(differences.items.length,1);
        assert.equal(differences.offset,offset);
        assert.equal(differences.nextOffset,offset===0?1:undefined);
        rows.push(...differences.items);
      }
      assert.deepEqual(rows,JSON.parse(JSON.stringify(expected.differences.items)));
      for (const field of ['snapshot','baselineSnapshot']) {
        await assert.rejects(query({[field]:'stale'}),/快照/u);
      }
      assert.equal((await query({shapeId:'6'})).content.pptx.differences.total,0);
      results.push({from:sha(from.bytes),to:sha(to.bytes),rows});
    }
    for (const {id,snapshot,path,bytes} of [before,after]) {
      const {document,content}=await read(id,{scope:'slides',snapshot});
      unchanged(document);
      assert.equal(content.snapshot,snapshot);
      assert.deepEqual(readFileSync(path),bytes);
    }
    writeFileSync(join(output,archiveMode+'.json'),JSON.stringify({build,results},null,2));
  });
}

test('nested child deletion, undo, redo, reopen and paged agent comparisons',async ()=>{
  const selected={slideId:'258',shapeId:'5'};
  const op={kind:'presentation.deleteShape',...selected};
  const original=openCopy(group);
  for (const archiveMode of archiveModes) {
    const edited=openCopy(group);
    const plan=edited.preflight(op);
    assert.deepEqual(plan.changedParts,['ppt/slides/slide3.xml']);
    assert.equal(pair(original,edited,selected).differences.total,0);
    assert.deepEqual(edited.apply(op).changedParts,plan.changedParts);
    const result=pair(original,edited,selected);
    assert.deepEqual(result.counts,{'shape-deleted':1});
    assert.deepEqual(result.differences.items[0].groupPath,['8']);
    edited.undo();
    assert.equal(pair(original,edited,selected).differences.total,0);
    edited.redo();
    assert.deepEqual(pair(original,edited,selected).differences.items,result.differences.items);
    const data=writeCopy(edited,join(output,archiveMode+'.pptx'),archiveMode,plan.changedParts[0]);
    const reopened=openCopy(data);
    const expectations=[];
    for (const [left,right,kind] of [[original,reopened,'shape-deleted'],[reopened,original,'shape-added']]) {
      const output=pair(left,right,selected);
      expectations.push(output);
      assert.deepEqual(output.counts,{[kind]:1,extension:1});
      assert(output.differences.items.every(row=>row.slideId==='258' && row.shapeId==='5' && !row.restore));
      assert.deepEqual(output.differences.items.find(row=>row.kind===kind).groupPath,['8']);
      assert.equal(output.differences.items.find(row=>row.kind==='extension').name,'a16:creationId');
      assert.equal(pair(left,right,{...selected,shapeId:'6'}).differences.total,0);
    }
    await checkAgent(data,selected,expectations,archiveMode);
  }
  assert.deepEqual(sample(groupName),group);
});
