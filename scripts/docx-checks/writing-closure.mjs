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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'writing-closure');
// Invoke editor and Agent on independent copies through the same built tree.
// The test never edits an input under test1 or submits handwritten XML.
import assert from 'node:assert/strict';
import {test,before,after} from 'node:test';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdtempSync,mkdirSync,rmSync,realpathSync} from 'node:fs';
import {tmpdir} from 'node:os';
import { join } from 'node:path';
import {unzipSync,strFromU8,zipSync,strToU8} from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtures={
  D011:['docx-04-multilingual-formatting.docx','629a721c6698'],
  D015:['docx-08-long-document-breaks.docx','5a423ac5b47f'],
  D017:['docx-10-section-columns-and-breaks.docx','0442cf3878e6'],
  D028:['docx-17-paragraph-surfaces-and-tabs.docx','b2d67feba834'],
  D030:['docx-19-operating-procedures-numbering.docx','0b1dc1172e55'],
  D048:['docx-35-intake-operation-ledger.docx','7b0c144c9690'],
  D049:['docx-36-north-weir-package-ledger.docx','de00a6ecb519'],
  D050:['docx-37-canal-service-notice-strict.docx','ba21a2ff9e70'],
  D067:['docx-43-east-canal-shift-register.docx','9d0919499897'],
  D068:['docx-44-gate-station-change-register.docx','393f1ff85150'],
  D114:['docx-73-south-reach-theme-schemes.docx','3f61bde2b971'],
  D128:['docx-83-native-cover-gallery.docx','493b109eebf1'],
  D148:['docx-99-strict-annex-f-art-borders.docx','11bf27de1764'],
};
const source=checkFiles.fixtures;
const out=checkFiles.output;
const sha=data=>createHash('sha256').update(data).digest('hex');
const digest=x=>sha(JSON.stringify(x));
const clean=x=>JSON.parse(JSON.stringify(x));
const canonical=x=>JSON.stringify(x,(_,v)=>v&&typeof v==='object'&&!Array.isArray(v)
  ?Object.fromEntries(Object.keys(v).sort().map(k=>[k,v[k]])):v);
const report={build:buildId(),sources:{},edits:[],refused:[]};
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
const dir=realpathSync(mkdtempSync(join(tmpdir(),'docx-writing-'))),project=join(dir,'project');
const file=id=>join(source,fixtures[id][0]);
const selected=new Set((process.env.WORD_CASES??'').split(',').filter(Boolean));
let runtime,workspace;
before(async()=>{
  mkdirSync(out,{recursive:true});mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(dir,'workspace');
  for(const [id,[name,prefix]] of Object.entries(fixtures)){
    const hash=sha(readFileSync(file(id)));assert.ok(hash.startsWith(prefix),name);
    report.sources[id]={name,hash};
  }
  runtime=new RunningTree(join(dir,'runtime'));
  workspace=(await runtime.dispatch('workspace.add',{path:project,name:'DOCX writing'})).id;
});
after(async()=>{
  try{
    report.end=buildId();assert.equal(report.end,report.build);
    for(const [id,{hash}] of Object.entries(report.sources))assert.equal(sha(readFileSync(file(id))),hash);
    writeFileSync(join(out,'writing.json'),JSON.stringify(report,null,2)+'\n');
  }finally{
    await runtime?.close();rmSync(dir,{recursive:true,force:true});
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
  }
});
function changes(a,b){
  const left=unzipSync(a),right=unzipSync(b);
  return [...new Set([...Object.keys(left),...Object.keys(right)])]
    .filter(k=>!left[k]||!right[k]||sha(left[k])!==sha(right[k])).sort();
}
const section=(w,n=0)=>w.sections[n].pageLayout;
const body=w=>w.blocks.map(b=>[b.type,b.id,b.text,b.styleId,b.numberingId,b.numberingLevel,b.listMarker?.text]);
const get=(w,pid)=>w.blocks.find(b=>b.id===pid);
const setup=(s,command)=>{assert.ok(s.apply(command).changed)};
const set=(p,text)=>({kind:'word.setParagraph',paragraphId:p.id,runs:[{text}]});
const xmlPart=(bytes,part)=>strFromU8(unzipSync(bytes)[part]);
const stale=/版本|revision|过期/iu;

function check(key,doc,label,prepare){
  if(selected.size&&!selected.has(key))return;
  test(key+' '+doc+' '+label,async()=>{
    const resource=report.sources[doc],seed=open(resource.name,readFileSync(file(doc)));
    let bytes,plan;
    try{
      plan=prepare(seed,seed.ast().word);bytes=Buffer.from(seed.serialize());
      if(plan.arrange)bytes=plan.arrange(bytes);
    }finally{seed.close()}
    const {command,verify,invalid,parts=[plan.part??'word/document.xml']}=plan;
    const results=[];
    for(const actor of ['editor','agent']){
      const path=join(project,key+'-'+label+'-'+actor+'.docx');
      const call=(action,args)=>runtime.dispatch('document.'+action,{workspace,...args});
      writeFileSync(path,bytes);
      let id;
      const attach=async()=>{
        ({id}=await call('open',{path,editor:true}));
        await call('mode',{id,edit:true});
      };
      const native=()=>runtime.tree.startById('mokrew.document.docx').get(id).native;
      const status=()=>call('status',{id});
      const invoke=async(name,args)=>{
        let reply=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...args}});
        if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
        if(!reply.ok)throw new Error(reply.text);
        return JSON.parse(reply.text);
      };
      const query=async(scope,request={})=>{
        const result=await invoke('document_read',{word:{scope,...(scope==='paragraph'?{}:{limit:100}),...request}});
        assert.deepEqual(result.source,{kind:'session',id,revision:(await status()).revision});
        return result.content.word;
      };
      const edit=(op,revision)=>actor==='agent'?invoke('document_edit',{command:op,revision}):call('command',{id,command:op,revision});
      const reject=async(op,pattern,revision)=>{
        const before=await status(),ast=native().ast(),disk=sha(readFileSync(path));
        let message;
        await assert.rejects(edit(op,revision??before.revision),err=>{
          message=err.message;assert.ok(message);if(pattern)assert.match(message,pattern);
          return true;
        });
        assert.strictEqual(native().ast(),ast);
        assert.deepEqual(await status(),before);
        assert.equal(sha(readFileSync(path)),disk);
        report.refused.push({key,doc,label,actor,command:op,message,revision:before.revision,stale:revision!==undefined,unchanged:disk});
      };
      const states=[];
      async function inspect(step){
        const ast=native().ast(),w=ast.word,state=await status();
        const view=await call('preview',{id});
        const editor=view.content.word;
        assert.equal(view.document.revision,state.revision);
        assert.deepEqual(clean(body(editor)),clean(body(w)));
        const overview=await query('overview');
        assert.equal(overview.blockCount,w.blocks.length);
        assert.equal(overview.total,w.sections.length);
        const blocks=[];
        do{
          const page=await query('body',{offset:blocks.length});blocks.push(...page.items);
          if(!page.nextOffset)break;
        }while(true);
        assert.deepEqual(blocks.map(b=>b.id),w.blocks.map(b=>b.id??b.drawingId));
        for(const [i,b] of blocks.entries())if(b.type==='paragraph'){
          assert.equal(b.length,w.blocks[i].text.length);assert.ok(w.blocks[i].text.startsWith(b.preview.replace(/…$/u,'')));
        }
        const targets=plan.targets?.(w)??[];
        const paragraphs=[];
        for(const p of targets){
          const value=await query('paragraph',{id:p.id});
          assert.equal(value.text,p.text);assert.equal(value.id,p.id);
          paragraphs.push(value);
        }
        const active={w,editor,overview,blocks,paragraphs,query};
        const detail=await plan.read?.(active);
        const snapshot=clean({blocks,sections:overview.items,theme:overview.themePalette,background:overview.pageBackground,
          paragraphs:paragraphs.map(({nodeRef,...p})=>p),detail});
        const fingerprint=sha(canonical(snapshot));
        assert.equal(native().ast(),ast);
        states.push({step,revision:state.revision,cursor:state.cursor,dirty:state.dirty,projection:fingerprint,
          blocks:blocks.length,targets:targets.map(p=>p.id),previewBytes:Buffer.byteLength(JSON.stringify(overview)),
          maxParagraphBytes:Math.max(0,...paragraphs.map(p=>Buffer.byteLength(JSON.stringify(p))))});
        return {...active,detail,fingerprint,snapshot};
      }
      await attach();
      try{
        const before=native().ast(),initial=await status(),prior=await inspect('initial');
        assert.equal(initial.dirty,false);
        for(const op of invalid??[])await reject(op);
        const receipt=await edit(command,initial.revision);
        assert.equal(receipt.change.origin,actor);assert.equal(receipt.change.baseRevision,initial.revision);
        const live=await status(),changed=native().ast();
        assert.notEqual(changed,before);assert.equal(live.dirty,true);
        assert.equal(live.cursor,initial.cursor+1);assert.equal(live.revision,initial.revision+1);
        const current=await inspect('edited');
        assert.notEqual(current.fingerprint,prior.fingerprint,'Agent must observe the live change');
        const detail=clean(await verify(prior,current));
        assert.equal(sha(readFileSync(path)),sha(bytes));assert.equal(sha(readFileSync(file(doc))),resource.hash);
        await reject(command,stale,initial.revision);
        const undo=await call('command',{id,direction:'undo',revision:live.revision});
        assert.strictEqual(native().ast(),before);assert.equal(undo.dirty,false);
        assert.equal(sha(native().serialize()),sha(bytes));
        assert.equal((await inspect('undo')).fingerprint,prior.fingerprint);
        const redo=await call('command',{id,direction:'redo',revision:undo.revision});
        assert.strictEqual(native().ast(),changed);
        assert.equal((await inspect('redo')).fingerprint,current.fingerprint);
        assert.equal(sha(readFileSync(path)),sha(bytes));
        const saved=await call('save',{id,revision:redo.revision}),disk=readFileSync(path);
        assert.equal(saved.version,sha(disk));assert.equal(saved.dirty,false);
        const modified=changes(bytes,disk);
        assert.deepEqual([...receipt.change.changedParts].sort(),modified);
        assert.deepEqual(modified,[...parts].sort());
        const proof=plan.inspect?.(disk,bytes);
        await call('discard',{id});id=undefined;
        await attach();assert.notEqual(native().ast(),changed);
        const reopened=await inspect('cold');
        assert.equal(states.at(-1).dirty,false);
        assert.deepEqual(clean(await verify(prior,reopened)),detail);
        if(current.fingerprint!==reopened.fingerprint)assert.deepEqual(reopened.snapshot,current.snapshot,'cold and live views');
        assert.equal(sha(native().serialize()),sha(disk));
        const record={key,doc,label,actor,command,initial:sha(bytes),saved:sha(disk),parts:modified,states,detail,proof};
        report.edits.push(record);results.push(detail);
      }finally{if(id)await call('discard',{id})}
    }
    assert.deepEqual(results[0],results[1]);
  });
}

const missing='word:para:EEEEEEEA';
const broken=op=>[{...op,paragraphId:missing}];
const sectionFailure=op=>[{...op,sectionId:'word:section:4096'}];
const byIndex=(...indices)=>w=>indices.map(i=>w.blocks[i]);
function equivalentBody(a,b){
  assert.deepEqual(body(a.w),body(b.w));
}
function layout(a,b,index){
  equivalentBody(a,b);
  const prev=a.w.sections,all=b.w.sections;
  assert.equal(prev.length,all.length);
  for(const [i,s] of all.entries())if(i!==index)assert.deepEqual(clean(s.pageLayout),clean(prev[i].pageLayout));
  return [section(b.w,index),b.overview.items[index].pageLayout];
}
check('WC-003','D148','second-before-section',(s,w)=>{
  const target=w.blocks[1],command=set(target,'Reading station P');
  return {command,invalid:broken(command),targets:byIndex(0,1,2),
    verify(a,b){
      assert.equal(b.paragraphs[1].text,command.runs[0].text);assert.equal(b.editor.blocks[1].text,b.paragraphs[1].text);
      assert.deepEqual(body(a.w).filter((_,i)=>i!==1),body(b.w).filter((_,i)=>i!==1));
      assert.deepEqual(a.overview.items,b.overview.items);
      return {id:target.id,first:b.paragraphs[0].text,value:b.paragraphs[1].text,sections:b.overview.items.map(t=>t.endBlockIndex)};
    },inspect(disk,prior){
      const section=bytes=>xmlPart(bytes,w.documentPart).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu);
      assert.deepEqual(section(disk),section(prior));assert.ok(section(disk).length===3);
      return {sectionCount:3,rawHash:digest(section(disk))};
    }};
});
for(const [index,tag] of [[0,'first'],[2,'after-table']]){
  check('WC-005','D049',tag,(s,w)=>{
    if(index)setup(s,{kind:'word.pasteTable',text:'A\tB\nC\tD',afterParagraphId:w.blocks[0].id});
    const blocks=s.ast().word.blocks;
    if(index)assert.equal(blocks[index-1].type,'table');
    const command={kind:'word.insertParagraph',afterParagraphId:blocks[index].id,position:'before',text:'Checkpoint '+tag,
      ...(blocks[index].styleId?{styleId:blocks[index].styleId}:{})};
    return {command,part:w.documentPart,invalid:[{...command,position:'over'},{...command,afterParagraphId:missing}],
      targets:w=>[w.blocks[index]],verify(a,b){
        const p=b.paragraphs[0];
        assert.equal(p.text,command.text);assert.equal(p.styleId,command.styleId);
        const inherited={size:p.runs[0].fontSize,after:p.paragraphFormat.spaceAfter,color:p.runs[0].color};
        assert.deepEqual(inherited,index?{size:11.5,after:7,color:undefined}:{size:24,after:15,color:'#145361'});
        assert.equal(b.w.blocks[index].runs[0].directFormat?.fontSize,undefined);
        assert.ok(!a.blocks.some(old=>old.id===p.id));assert.equal(b.blocks[index+1].id,blocks[index].id);
        assert.deepEqual(body(b.w).filter((_,i)=>i!==index),body(a.w));
        assert.equal(b.overview.items.at(-1).endBlockIndex,b.blocks.length);
        assert.equal(b.overview.items.length,a.overview.items.length);
        return {text:p.text,style:p.styleId,inherited,marker:p.id,prior:b.blocks[index-1]?.type,next:b.blocks[index+1].id,section:b.overview.items.at(-1).endBlockIndex};
      }};
  });
}

// Only vary how two identical adjacent symbols are grouped in the source
// copy. Both nodes and their formatting are produced by the native writer.
function combineSymbolRuns(seed){
  const files=unzipSync(seed),file='word/document.xml',before=strFromU8(files[file]);
  const combined=before.replace(/(<w:sym w:font="Cambria Math" w:char="2192"\/>)<\/w:r><w:r><w:rPr><w:rFonts [^>]*\/><\/w:rPr>\1/u,'$1$1');
  assert.notEqual(combined,before);
  files[file]=strToU8(combined);return Buffer.from(zipSync(files));
}
for(const [op,key,point=0x1d6c2,replacement=0x1d11e,label=op] of [
  ['insertSymbol','WC-018'],['updateSymbol','WC-019'],['deleteSymbol','ED-10'],
  ['updateSymbol','WC-019',0x1d6c2,0x266b,'to-bmp'],['updateSymbol','WC-019',0x2192,0x1d11e,'from-bmp'],
  ['updateSymbol','WC-019',0x2192,0x1d11e,'same-run'],
]){
  check(key,'D011',label,(s,w)=>{
    const p=w.blocks[1],font='Cambria Math';
    const symbol={kind:'word.insertSymbol',paragraphId:p.id,offset:1,codePoint:point,fontFamily:font};
    if(op!=='insertSymbol')for(let i=0;i<2;i++)setup(s,symbol);
    const command=op==='deleteSymbol'?{kind:'word.deleteSymbol',paragraphId:p.id,offset:1}:
      op==='insertSymbol'?symbol:{...symbol,kind:'word.updateSymbol',codePoint:replacement,fontFamily:'Noto Music'};
    return {command,arrange:label==='same-run'?combineSymbolRuns:undefined,
      targets:byIndex(1,2),invalid:[{...command,offset:999},
      ...(point>0xffff&&op!=='insertSymbol'?[{...command,offset:2},{...symbol,offset:2}]:[]),...(op==='deleteSymbol'?[]:
      [{...command,codePoint:0xd800},{...command,codePoint:0x110000}])],
      verify(a,b){
        const v=b.paragraphs[0],updated=b.w.blocks[1];
        const chars=(op==='updateSymbol'?String.fromCodePoint(replacement):'')+String.fromCodePoint(point);
        assert.equal(v.text,p.text[0]+chars+p.text.slice(1));
        assert.equal(a.paragraphs[1].text,b.paragraphs[1].text);
        const actual=v.runs.filter(r=>r.symbol);
        assert.equal(actual.length,op==='updateSymbol'?2:1);
        for(const [i,r] of actual.entries()){
          const family=op==='updateSymbol'&&!i?'Noto Music':font;
          for(const k of ['asciiFont','highAnsiFont','eastAsiaFont','complexScriptFont'])assert.equal(r[k],family);
          assert.equal(r.symbol.character,r.text);assert.equal(r.symbol.codePoint,r.text.codePointAt(0));
          assert.equal(r.startOffset,i?actual[0].endOffset:1);assert.equal(r.endOffset,r.startOffset+r.text.length);
        }
        assert.deepEqual(updated.runs.filter(r=>r.symbol).map(r=>r.symbol),actual.map(r=>r.symbol));
        for(const i of [0,-1])assert.deepEqual(clean(updated.runs.at(i).directFormat??{}),clean(p.runs.at(i).directFormat??{}));
        return {id:p.id,text:v.text,symbols:actual.map(r=>[r.symbol,r.startOffset,r.endOffset,r.asciiFont,r.eastAsiaFont,r.complexScriptFont])};
      },inspect(disk){
        const xml=xmlPart(disk,'word/document.xml');
        assert.ok(xml.includes(String.fromCodePoint(point>0xffff?point:replacement)));
        if(replacement===0x266b)assert.match(xml,/w:char="266B"/u);
        assert.doesNotMatch(xml,/w:char="[0-9A-F]{5,}"/iu);
        return {supplementaryText:true};
      }};
  });
}

check('WC-035','D028','second-column',(s,w)=>{
  setup(s,{kind:'word.setSectionLayout',sectionId:w.sections[0].id,columns:{count:2,spacing:34,separator:false}});
  const command={kind:'word.setParagraphColumnBreak',paragraphId:w.blocks[1].id,edge:'before',enabled:true};
  return {command,invalid:broken(command),targets:byIndex(0,1,2),verify(a,b){
    const selected=b.paragraphs[1];assert.equal(selected.runs[0].break.kind,'column');
    assert.equal(selected.text,'\n'+a.paragraphs[1].text);
    assert.deepEqual(a.overview.items,b.overview.items);
    assert.equal(b.overview.items[0].pageLayout.columns.count,2);
    assert.deepEqual(body(a.w).filter((_,i)=>i!==1),body(b.w).filter((_,i)=>i!==1));
    return {target:selected.id,text:selected.text,columns:b.overview.items[0].pageLayout.columns,break:selected.runs[0].break};
  }};
});
check('WC-036','D017','continuous-odd',(s,w)=>{
  const command={kind:'word.insertSectionBreak',afterParagraphId:w.blocks[5].id,sectionStart:'oddPage'};
  return {command,invalid:[{...command,afterParagraphId:missing}],targets:byIndex(5,6,7),verify(a,b){
    equivalentBody(a,b);
    assert.equal(a.overview.items[1].pageLayout.sectionStart,'continuous');
    const items=b.overview.items;
    assert.equal(items.length,a.overview.items.length+1);
    assert.deepEqual(items.map(i=>i.startBlockIndex),[0,4,6,10,14,18]);
    assert.equal(items[2].pageLayout.sectionStart,'oddPage');assert.equal(items[1].pageLayout.sectionStart,'continuous');
    assert.ok(items[2].headers.length===3&&items[2].headers.every(h=>h.inherited));
    assert.deepEqual(items[2].headers,items[1].headers);
    return {breaks:items.map(s=>[s.startBlockIndex,s.pageLayout.sectionStart]),newHeaders:items[2].headers};
  }};
});
check('WC-038','D068','one-section',(s,w)=>{
  setup(s,{kind:'word.insertSectionBreak',afterParagraphId:w.blocks[1].id,sectionStart:'nextPage'});
  const command={kind:'word.setSectionLayout',sectionId:'word:section:1',orientation:'landscape',
    pageWidth:842,pageHeight:595,margins:{left:39,right:40,top:49,bottom:50}};
  return {command,invalid:sectionFailure(command),targets:byIndex(1,2),verify(a,b){
    const [native,agent]=layout(a,b,1);
    for(const page of [native,agent,b.editor.sections[1].pageLayout]){
      assert.equal(page.orientation,'landscape');assert.deepEqual(page.margins,command.margins);
      assert.deepEqual([page.width,page.height],[842,595]);
    }
    return {retained:b.overview.items[0].pageLayout,changed:agent};
  }};
});
for(const restart of ['newPage','newSection','continuous','disabled']){
  check('WC-039','D048',restart,(s,w)=>{
    const command={kind:'word.setSectionLineNumbers',sectionId:w.sections[1].id,numbering:{start:9,countBy:2,distance:12,restart}};
    if(restart==='disabled'){
      setup(s,{...command,numbering:{...command.numbering,restart:'newPage'}});
      command.numbering=null;
    }
    return {command,invalid:[...sectionFailure(command),{...command,numbering:{start:0,countBy:0,restart:'automatic'}}],verify(a,b){
      const [native,agent]=layout(a,b,1);
      const expected=command.numbering?{...command.numbering,start:8}:undefined;
      for(const page of [native,agent,b.editor.sections[1].pageLayout])assert.deepEqual(page.lineNumbering,expected);
      return {before:section(a.w,1).lineNumbering??null,numbering:agent.lineNumbering??null};
    }};
  });
}
for(const [offsetFrom,display] of [['page','firstPage'],['text','notFirstPage']]){
  check('WC-040','D048',offsetFrom+'-'+display,(s,w)=>{
    const edges=Object.fromEntries(['left','right','top','bottom'].map((k,i)=>[k,{style:'single',size:1,space:8+i,color:'#336699'}]));
    const command={kind:'word.setSectionPageBorders',sectionId:w.sections[0].id,borders:{display,offsetFrom,zOrder:'front',edges}};
    return {command,invalid:sectionFailure(command),verify(a,b){
      const [native,agent]=layout(a,b,0);
      assert.deepEqual(native.pageBorders,agent.pageBorders);
      const borders=agent.pageBorders;assert.equal(borders.display,display);assert.equal(borders.offsetFrom,offsetFrom);
      for(const [side,e] of Object.entries(edges)){
        const edge=borders.edges[side];assert.equal(edge.space,e.space);assert.equal(edge.color,'336699');assert.equal(edge.sizeValue,8);
      }
      return {borders};
    }};
  });
}
for(const [label,color,themeColor] of [['rgb','#3979BA'],['theme','#003355','accent1'],['clear',null]]){
  check('WC-041','D048',label,(s,w)=>{
    const command={kind:'word.setPageBackground',color,...(themeColor?{themeColor}:{})};
    return {command,invalid:[{...command,color:'bad-rgb'}],verify(a,b){
      equivalentBody(a,b);assert.deepEqual(a.overview.items,b.overview.items);
      const expected=color===null?undefined:themeColor?b.overview.themePalette.palette[themeColor]:color.slice(1);
      for(const value of [b.overview,b.w,b.editor]){
        assert.equal(value.pageBackground,expected);assert.equal(value.pageBackgroundTheme,themeColor);
      }
      return {before:a.w.pageBackground,background:b.w.pageBackground??null,theme:themeColor};
    },inspect(disk){
      const raw=xmlPart(disk,w.documentPart).match(/<w:background[^>]*>/u)?.[0];
      if(!color)assert.equal(raw,undefined);else assert.ok(raw?.includes(color.slice(1)));
      if(themeColor)assert.ok(raw.includes(themeColor));return {raw:raw??null};
    }};
  });
}
check('WC-042','D011','old-hints',(s,w)=>{
  const p=w.blocks[1],command={kind:'word.setLastRenderedPageBreaks',breaks:[{paragraphId:p.id,offset:3}]};
  return {command,invalid:[{...command,breaks:[...command.breaks,...command.breaks]}],targets:byIndex(1,2),verify(a,b){
    equivalentBody(a,b);const para=b.paragraphs[0];
    const hints=para.objects.filter(x=>x.kind==='lastRenderedPageBreak').map(o=>o.offset);
    assert.deepEqual(hints,[3]);assert.ok(!para.runs.some(r=>r.break));
    return {hints,text:para.text};
  },inspect(disk,prior){
    const xml=xmlPart(disk,w.documentPart);assert.match(xml,/<w:lastRenderedPageBreak\b/u);
    const hard=x=>x.match(/<w:br [^>]*w:type="page"[^>]*\/>/gu)??[];
    assert.deepEqual(hard(xml),hard(xmlPart(prior,w.documentPart)));
    return {hint:true,existingHardBreaks:hard(xml).length,addedHardBreaks:0};
  }};
});
check('WC-043','D128','cover',(s,w)=>{
  setup(s,{kind:'word.setSectionLayout',sectionId:w.sections[0].id,pageNumberStart:17});
  const command={kind:'word.insertCoverPage',entryId:w.glossary[0].id};
  return {command,invalid:[{...command,entryId:w.glossary[2].id}],parts:['word/document.xml','word/_rels/document.xml.rels'],
    targets:w=>[w.blocks[0],w.blocks.at(-3)],
    verify(a,b){
      assert.equal(a.overview.items.length,b.overview.items.length);
      assert.deepEqual(b.overview.items[0].pageLayout,a.overview.items[0].pageLayout);
      assert.equal(b.overview.items[0].pageLayout.pageNumberStart,17);
      assert.equal(b.paragraphs[0].text,'OPERATIONS HANDBOOK');
      assert.equal(b.paragraphs[1].text,w.blocks[0].text);
      assert.deepEqual(b.w.blocks.slice(-3).map(p=>p.text),a.w.blocks.map(p=>p.text));
      const control=b.w.contentControls.find(c=>c.buildingBlock?.gallery==='Cover Pages');
      assert.ok(control);
      return {title:b.paragraphs[0].text,body:b.paragraphs[1].text,start:17,blocks:b.blocks.length,part:w.glossary[0].partPath};
    },inspect(disk,prior){
      const path=w.glossary[0].partPath;assert.equal(xmlPart(disk,path),xmlPart(prior,path));
      assert.match(xmlPart(disk,'word/_rels/document.xml.rels'),/cover-mark\.png/u);return {source:sha(unzipSync(disk)[path])};
    }};
});

check('WC-010','D015','mixed-lists',(s,w)=>{
  const list=(a,b,listType)=>({kind:'word.editList',startParagraphId:w.blocks[a].id,endParagraphId:w.blocks[b].id,action:'set',listType});
  setup(s,list(3,5,'number'));setup(s,list(4,4,'bullet'));
  const command={kind:'word.joinParagraphs',paragraphId:w.blocks[3].id,nextParagraphId:w.blocks[4].id};
  return {command,invalid:[{...command,nextParagraphId:w.blocks[5].id}],targets:byIndex(3,4,5),verify(a,b){
    const one=a.w.blocks[3],other=a.w.blocks[4],next=a.w.blocks[5],joined=b.w.blocks[3];
    assert.notEqual(one.numberingId,other.numberingId);assert.equal(other.listType,'bullet');
    assert.equal(joined.text,one.text+other.text);assert.equal(joined.numberingId,one.numberingId);
    assert.equal(joined.paragraphFormat.leftIndent,one.paragraphFormat.leftIndent);
    assert.equal(joined.paragraphFormat.hangingIndent,one.paragraphFormat.hangingIndent);
    assert.equal(b.w.blocks[4].id,next.id);assert.deepEqual(body(a.w).slice(5),body(b.w).slice(4));
    assert.deepEqual(b.paragraphs.slice(0,2).map(p=>p.listMarker.text),['1.','2.']);
    return {prior:a.paragraphs.map(p=>[p.numberingId,p.listMarker?.text]),
      joined:b.paragraphs.slice(0,2).map(p=>[p.id,p.numberingId,p.listMarker.text]),indent:[joined.paragraphFormat.leftIndent,joined.paragraphFormat.hangingIndent]};
  }};
});
check('WC-014','D067','stable-bookmark',(s,w)=>{
  setup(s,set(w.blocks[3],'B\tRecord 1'));setup(s,set(w.blocks[4],'A\tRecord 2'));
  setup(s,set(w.blocks[5],'B\tRecord 3'));setup(s,set(w.blocks[6],''));
  const mark={kind:'word.insertBookmark',name:'SortMark',startParagraphId:w.blocks[3].id,endParagraphId:w.blocks[3].id,startOffset:0,endOffset:1};
  setup(s,mark);
  const command={kind:'word.sortParagraphs',startParagraphId:w.blocks[3].id,endParagraphId:w.blocks[6].id,
    keys:[{column:1,order:'ascending',dataType:'text'}],separator:'tab'};
  return {command,invalid:[{...command,startParagraphId:w.blocks[1].id}],targets:byIndex(3,4,5,6),
    read:async({query})=>(await query('bookmarks')).items.map(m=>[m.name,m.startParagraphId,m.endParagraphId,m.startOffset,m.endOffset]),
    verify(a,b){
      const ids=a.blocks.map(p=>p.id);
      assert.deepEqual(b.blocks.slice(3,7).map(p=>p.id),[ids[4],ids[3],ids[5],ids[6]]);
      assert.deepEqual(b.paragraphs.map(p=>p.text),['A\tRecord 2','B\tRecord 1','B\tRecord 3','']);
      assert.equal(b.w.bookmarks[0].startParagraphId,ids[3]);assert.equal(b.w.bookmarks[0].startOffset,0);
      assert.deepEqual(b.detail,a.detail);assert.equal(b.detail[0][0],'SortMark');
      assert.deepEqual(body(a.w).slice(7),body(b.w).slice(7));
      return {before:a.paragraphs.map(p=>p.id),after:b.paragraphs.map(p=>[p.id,p.text]),mark:b.detail[0]};
    }};
});
check('WC-017','D011','length-change',(s,w)=>{
  const p=w.blocks[1],expected='Straße A1! 题注';setup(s,set(p,expected));
  setup(s,{kind:'word.addComment',startParagraphId:p.id,endParagraphId:p.id,startOffset:11,endOffset:13,text:'review',author:'A',date:'2026-12-13T09:00:00Z'});
  const command={kind:'word.transformText',paragraphId:p.id,expected,action:'upper',startOffset:0,endOffset:6};
  return {command,invalid:[{...command,expected:'old'}],targets:byIndex(1,2),
    read:async({query})=>(await query('comments')).items.map(c=>[c.startOffset,c.endOffset]),
    verify(a,b){
      const text=b.paragraphs[0].text;
      assert.deepEqual(a.detail,[[11,13]]);assert.deepEqual(b.detail,[[12,14]]);
      assert.equal(text,'STRASSE A1! 题注');assert.equal(text.slice(...b.detail[0]),'题注');
      assert.deepEqual(b.w.comments.map(c=>[c.startOffset,c.endOffset]),b.detail);
      assert.equal(a.paragraphs[1].text,b.paragraphs[1].text);
      return {before:a.detail,after:b.detail,text};
    }};
});
check('WC-021','D050','shared-strict-link',(s,w)=>{
  const p=w.blocks[3],old=p.runs.find(r=>r.href).href,href='https://example.org/retargeted';
  setup(s,{kind:'word.setParagraph',paragraphId:w.blocks[1].id,runs:[{text:'Second use',href:old}]});
  const command={kind:'word.setHyperlinkTarget',paragraphId:p.id,offset:p.text.indexOf('Canal operations'),expectedHref:old,href};
  return {command,invalid:[{...command,expectedHref:'https://example.org/stale'}],targets:byIndex(1,3),parts:['brief.xml','_rels/brief.xml.rels'],
    verify(a,b){
      equivalentBody(a,b);const urls=v=>v.paragraphs.map(p=>p.runs.find(r=>r.href).href);
      assert.deepEqual(urls(a),[old,old]);assert.deepEqual(urls(b),[old,href]);
      assert.equal(b.w.blocks[1].runs[0].href,old);return {before:urls(a),after:urls(b)};
    },inspect(disk,prior){
      const targets=data=>[...xmlPart(data,'_rels/brief.xml.rels').matchAll(/Target="(https?:[^"]+)"/gu)].map(m=>m[1]);
      const uses=data=>[...xmlPart(data,'brief.xml').matchAll(/<w:hyperlink\b[^>]*?\b(?:\w+):id="([^"]+)"/gu)].map(m=>m[1]);
      assert.equal(targets(prior).filter(h=>h===old).length,1);
      assert.ok(targets(disk).includes(old)&&targets(disk).includes(href));
      assert.equal(new Set(uses(prior)).size,1);assert.equal(new Set(uses(disk)).size,2);
      return {before:uses(prior),after:uses(disk),hrefs:targets(disk)};
    }};
});
check('WC-027','D114','only-accent',(s,w)=>{
  const command={kind:'word.setDocumentTheme',colors:{accent1:'#266847'}};
  return {command,invalid:[{...command,colors:{accent1:'bad-color'}}],targets:byIndex(0,5,6),parts:['word/theme/theme1.xml'],
    verify(a,b){
      equivalentBody(a,b);
      assert.deepEqual(b.overview.themePalette.palette,{...a.overview.themePalette.palette,accent1:'266847'});
      const colors=z=>z.paragraphs.map(p=>p.runs[0].color);
      const [direct,tint,constant]=colors(b);
      assert.equal(direct,'#266847');assert.notEqual(tint,colors(a)[1]);assert.equal(constant,'#2B6938');
      assert.deepEqual([0,5,6].map(i=>b.editor.blocks[i].runs[0].color),colors(b));
      return {before:colors(a),after:colors(b),references:b.paragraphs.map(p=>p.runs[0].themeColor)};
    }};
});
const guide=(block,text,alignment)=>({kind:'word.setPhoneticGuide',paragraphId:block.id,
  startOffset:0,endOffset:2,guide:text,language:'zh-CN',baseFontSize:11,fontSize:6,alignment});
for(const [tag,text,alignment] of [['short','duì','left'],['long','duì zhào','distributeSpace']]){
  check('WC-028','D011',tag,(s,w)=>{
    const p=w.blocks[1],command=guide(p,text,alignment);
    return {command,invalid:[{...command,guide:''}],targets:byIndex(1,2),verify(a,b){
      equivalentBody(a,b);
      const agent=b.paragraphs[0].runs[0],ruby=b.w.blocks[1].runs[0].ruby;
      assert.equal(agent.text,'对照');assert.equal(agent.ruby.annotation,text);
      assert.equal(ruby.baseRuns.map(r=>r.text).join(''),'对照');
      assert.equal(agent.ruby.alignment,alignment);assert.equal(ruby.annotationRuns[0].text,text);
      assert.deepEqual(a.w.blocks[2].runs,b.w.blocks[2].runs);
      return {base:agent.text,...agent.ruby};
    }};
  });
  check('WC-028','D011',tag+'-split',(s,w)=>{
    const p=w.blocks[1];setup(s,guide(p,text,alignment));
    const command={kind:'word.splitAtSelection',paragraphId:p.id,startOffset:2,endOffset:2,newParagraphId:'word:para:F00000AC'};
    return {command,invalid:[{...command,startOffset:1,endOffset:1}],targets:byIndex(1,2),verify(a,b){
      assert.equal(b.paragraphs.map(p=>p.text).join(''),a.paragraphs[0].text);
      assert.equal(b.paragraphs[0].text,'对照');assert.deepEqual(a.paragraphs[0].runs[0].ruby,b.paragraphs[0].runs[0].ruby);
      assert.equal(b.paragraphs[0].runs[0].ruby.annotation,text);
      assert.ok(!b.paragraphs[1].runs.some(r=>r.ruby));
      return {first:b.paragraphs[0].text,after:b.paragraphs[1].text,ruby:b.paragraphs[0].runs[0].ruby};
    }};
  });
}
check('WC-029','D011','composed',(s,w)=>{
  const p=w.blocks[1];setup(s,set(p,'E\u0301tude begins with a composed initial'));
  const command={kind:'word.addDropCap',paragraphId:p.id,variant:'drop',lines:3,spacing:6};
  return {command,invalid:[{...command,lines:1}],targets:byIndex(1,2),verify(a,b){
    const cap=b.paragraphs[0],following=b.paragraphs[1];
    assert.equal(cap.text,'E\u0301');assert.equal(cap.text+following.text,a.paragraphs[0].text);
    assert.equal(following.id,p.id);assert.deepEqual(cap.paragraphFormat.dropCap,{variant:'drop',lines:3,spacing:6});
    assert.equal(following.paragraphFormat.dropCap,undefined);
    assert.deepEqual(body(a.w).slice(2),body(b.w).slice(3));
    return {cap:cap.text,following:following.text,...cap.paragraphFormat.dropCap};
  }};
});
for(const mode of ['restart','continue']){
  check('WC-030','D030',mode,(s,w)=>{
    const first=mode==='restart'?4:9;
    const command={kind:'word.editList',startParagraphId:w.blocks[first].id,endParagraphId:w.blocks[11].id,action:mode,...(mode==='restart'?{start:11}:{})};
    if(mode==='continue')setup(s,{...command,action:'restart',start:11});
    return {command,invalid:[{...command,startParagraphId:missing}],targets:byIndex(4,5,6,7,8,9,10,11,13),
      parts:mode==='restart'?['word/document.xml','word/numbering.xml']:['word/document.xml'],verify(a,b){
        const labels=v=>v.paragraphs.map(p=>p.listMarker?.text);
        assert.deepEqual(labels(b),mode==='restart'?['11.','11.A)','i.','ii.','11.B)','12.','12.A)','iii.','3.']:
          ['1.','1.A)','i.','ii.','1.B)','2.','2.A)','iii.','3.']);
        assert.deepEqual(b.paragraphs.map(p=>p.numberingLevel),[0,1,2,2,1,0,1,2,0]);
        assert.deepEqual(b.w.blocks.map(p=>p.text),a.w.blocks.map(p=>p.text));
        return {before:labels(a),after:labels(b),levels:b.paragraphs.map(p=>p.numberingLevel)};
      }};
  });
}
check('ED-10','D011','vertical-text',(s,w)=>{
  const command={kind:'word.setSectionLayout',sectionId:w.sections[0].id,textDirection:'tbRl'};
  return {command,invalid:[{...command,textDirection:'unknown'}],targets:byIndex(3,4),verify(a,b){
    const [native,agent]=layout(a,b,0);
    assert.equal(agent.textDirection,'tbRl');assert.equal(native.textDirection,agent.textDirection);
    assert.deepEqual(a.paragraphs.map(p=>p.runs),b.paragraphs.map(p=>p.runs));
    return {direction:agent.textDirection,preserved:digest(b.paragraphs.map(p=>p.runs))};
  }};
});

for(const [name,index,format,units] of [
  ['relative',1,{lineRule:'auto',lineSpacing:1.5,spaceBeforeLines:1.25,spaceAfterLines:.75,
    startChars:2.5,endChars:1.5,firstLineChars:2},{line:360,beforeLines:125,afterLines:75,startChars:250,endChars:150,firstLineChars:200}],
  ['points',1,{lineRule:'exact',lineSpacing:19.5,contextualSpacing:true,spaceBefore:5.25,spaceAfter:14,
    leftIndent:23,rightIndent:17.25,firstLineIndent:11},{line:390,before:105,after:280,left:460,right:345,firstLine:220}],
  ['minimum',2,{lineRule:'atLeast',lineSpacing:16.75,startIndent:18,endIndent:12,hangingIndent:6.5},
    {line:335,start:360,end:240,hanging:130}],
  ['tabs',4,{tabStops:[{position:80.25,alignment:'center',leader:'hyphen'},{position:164,alignment:'decimal',leader:'dot'},
    {position:244,alignment:'right',leader:'underscore'}]},{pos:[1605,3280,4880]}],
]){
  check('ED-13','D028',name,(s,w)=>{
    const p=w.blocks[index];
    const command={kind:'word.setParagraphFormat',paragraphId:p.id,paragraphFormat:format};
    return {command,targets:byIndex(index,index+1),invalid:[...broken(command),{...command,paragraphFormat:name==='tabs'?
      {tabStops:[format.tabStops[0],format.tabStops[0]]}:{spaceBeforeLines:-1}}],
    verify(a,b){
      const [target,next]=b.paragraphs;
      assert.equal(target.text,p.text);assert.equal(next.text,a.paragraphs[1].text);
      assert.deepEqual(next.directParagraphFormat,a.paragraphs[1].directParagraphFormat);
      for(const [key,value]of Object.entries(format)){
        assert.deepEqual(target.directParagraphFormat[key],value,key);
        assert.deepEqual(target.paragraphFormat[key],value,key);
        assert.deepEqual(b.editor.blocks[index].directParagraphFormat[key],value,key);
      }
      return {direct:target.directParagraphFormat,measures:format};
    },inspect(data){
      const para=xmlPart(data,'word/document.xml').match(/<w:p(?:\s[^>]*)?>.*?<\/w:p>/gsu)[index];
      assert.ok(para.includes(p.text.split('\t')[0]));
      for(const [key,value]of Object.entries(units)){
        for(const expected of [value].flat())assert.ok(para.includes('w:'+key+'="'+expected+'"'),para);
      }
      return {units};
    }};
  });
}
