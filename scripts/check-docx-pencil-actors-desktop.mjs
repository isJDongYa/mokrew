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
import { buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { paperTextDrag } from './docx-paper-drag.mjs';

export const pencilActorFixtures = ['docx-04-multilingual-formatting.docx', 'docx-16-character-formatting.docx'];
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const fileHash = path => sha(readFileSync(path));
const archive = path => Object.fromEntries(Object.entries(unzipSync(readFileSync(path))).map(([k,v])=>[k,sha(v)]));
const recovery = '.word-input-recovery:not([hidden]) button[aria-label="复制未提交文字"]';
const editor = '.document-body .office-page p[data-paragraph=';
const styles = runs => runs.flatMap(run=>[...run.text].map(()=>[!!run.bold,!!run.italic,run.fontSize,run.color,run.underline]));
const replace = (line,from,to,value) => line.slice(0,from)+value+line.slice(to);
const replaceStyle = (runs,from,to,value) => {
  const before = styles(runs);
  return [...before.slice(0,from), ...[...value].map(()=>before[from]), ...before.slice(to)];
};

export async function checkPencilActors(context) {
  const { resize,evaluate,call,host,workspace,until,activeDocument,mediaFixture,project,shot,
    saveDocument,reopenSavedOffice,toggleMax,mouseClick,passed } = context;
  const { scenario,expect,observe,typing,history,status,record } = localDocxDriver(context);
  const clipboard = await installMemoryClipboard(context);
  const drag = paperTextDrag(call,evaluate);
  const frames = ()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const invoke = async (name,input)=>{
    let reply=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if(reply.detailResource) reply=JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok,true,reply.text);
    return JSON.parse(reply.text);
  };
  const read = async (id,paragraphId)=>{
    const result=await invoke('document_read',{id,word:{scope:'paragraph',id:paragraphId}});
    const {source,document,content}=result;
    assert.equal(content.kind,'docx.ast-selection');
    assert.equal(source.kind,'session');
    assert.equal(source.id,id);
    assert.equal(source.revision,document.revision);
    const {nodeRef,...paragraph}=content.word;
    assert.match(nodeRef,/^[a-f0-9]{64}$/u);
    assert.equal(paragraph.id,paragraphId);
    assert.equal(paragraph.offsetUnit,'utf-16');
    assert.equal(paragraph.startOffset,0);
    assert.equal(paragraph.endOffset,paragraph.length);
    assert.equal(paragraph.runs.map(r=>r.text).join(''),paragraph.text);
    return {id,revision:source.revision,cursor:document.cursor,nodeRef,paragraph};
  };
  const view = selector=>evaluate(`(()=>{
    const p=document.querySelector(${JSON.stringify(selector)});
    const selection=getSelection(), root=p?.closest('.document-body');
    const offset=(node,n)=>{
      if(!node||!p?.contains(node)) return;
      const r=new Range();
      r.selectNodeContents(p);
      r.setEnd(node,n);
      return r.toString().length;
    };
    return {text:p?.textContent,focused:!!root?.contains(document.activeElement),
      selected:selection.toString(),anchor:offset(selection.anchorNode,selection.anchorOffset),
      focus:offset(selection.focusNode,selection.focusOffset),
      runs:[...(p?.querySelectorAll('.word-run')??[])].map(r=>{
        const css=getComputedStyle(r);
        return {text:r.textContent,bold:Number(css.fontWeight)>=600,italic:css.fontStyle==='italic',
          color:css.color,fontSize:css.fontSize};
      }),
      recovery:!!document.querySelector(${JSON.stringify(recovery)})};
  })()`);
  const select = async (selector,expected,from,to,reverse=false)=>{
    await frames();
    const points=await drag(selector,from,to,reverse);
    await frames();
    const paper=await view(selector);
    assert.equal(paper.selected,expected);
    assert.equal(paper.focused,true);
    assert.deepEqual([paper.anchor,paper.focus],reverse?[to,from]:[from,to]);
    return {points,paper};
  };

  // Delay exactly the outbound replacement request, before the service sees
  // it. All commands and responses, including any retries, are unmodified.
  const instrument = (id,hold)=>evaluate(`(()=>{
    const original=window.fetch,gate=Promise.withResolvers();
    const trace=window.__pencil={requests:[],notices:[],release:gate.resolve};
    const notice=document.querySelector('#notice');
    const watch=new MutationObserver(()=>{
      const text=notice.textContent;
      if(text&&notice.getClientRects().length) trace.notices.push(text);
    });
    watch.observe(notice,{subtree:true,childList:true,characterData:true,attributes:true});
    trace.dispose=()=>{gate.resolve();watch.disconnect();window.fetch=original;delete window.__pencil};
    window.fetch=async(url,options)=>{
      if(url!=='/api/action'||typeof options?.body!=='string'||!options.body.includes('"action":"document.command"'))
        return original(url,options);
      const {args}=JSON.parse(options.body);
      if(args.id!==${JSON.stringify(id)}||args.command?.kind!=='word.editTextSelection')return original(url,options);
      const request={args};
      trace.requests.push(request);
      if(${hold}&&trace.requests.length===1)await gate.promise;
      const response=await original(url,options);
      const body=await response.clone().json();
      request.response={ok:response.ok,status:response.status,error:body.error,change:body.result?.change};
      return response;
    };
  })()`);
  const seen=(index,key)=>until(()=>evaluate('window.__pencil.requests['+index+']?.'+key),'paper command '+index+' '+key);
  const trace=()=>evaluate('({requests:window.__pencil.requests,notices:window.__pencil.notices})');

  await resize(1680,1000);
  try {
    for (const [i,name] of pencilActorFixtures.entries()) {
      const concurrent=i===1, label=concurrent?'e089':'e088',sample=concurrent?'D027':'D011';
      const source=join(mediaFixture,'__echoink_document_fixtures__','docx',name),file=join(project,name);
      const original=fileHash(source);
      assert.equal(original.slice(0,12),concurrent?'9722dbc0a1e5':'629a721c6698');
      assert.equal(fileHash(file),original);
      const a=statSync(source),b=statSync(file);
      assert.ok(a.dev!==b.dev||a.ino!==b.ino);
      await scenario(name);
      const id=await activeDocument(),initial=await status();
      const target=concurrent?'gauge':'Bold';
      const hits=await invoke('document_read',{id,word:{scope:'search',query:target}});
      const hitsByName=hits.content.word.items.filter(m=>m.expectedText===target);
      const anchors=concurrent?await invoke('document_read',{id,word:{scope:'search',query:'START  alpha gauge omega  END'}}):undefined;
      const matches=concurrent?hitsByName.filter(hit=>anchors.content.word.items.some(anchor=>anchor.paragraphId===hit.paragraphId)):hitsByName;
      assert.equal(matches.length,concurrent?1:3);
      const paragraphId=matches[0].paragraphId;
      const p=editor+JSON.stringify(paragraphId)+']';
      const steps=[], report={item:'UI-'+label.toUpperCase(),sample,name,original,id,paragraphId,
        build:buildId(),steps};
      const check=async (phase,line,count,expectedStyle,options={})=>{
        const now=await activeDocument();
        if(options.reopened)assert.notEqual(now,id);
        else assert.equal(now,id);
        await expect(p,line);
        await frames();
        const before=await view(p),doc=await read(now,paragraphId),state=await status();
        const after=await view(p);
        assert.equal(before.text,line);
        assert.equal(after.text,line);
        assert.equal(doc.paragraph.text,line);
        assert.equal(doc.cursor,count);
        assert.equal(state.cursor,count);
        assert.equal(doc.revision,state.revision);
        if(options.revision!==undefined)assert.equal(doc.revision,options.revision);
        assert.equal(state.dirty,count>0&&!options.saved);
        assert.equal(fileHash(source),original);
        if(!options.saved)assert.equal(fileHash(file),original);
        if(options.selected){
          assert.ok(before.focused&&after.focused);
          assert.equal(before.selected,options.selected);
          assert.deepEqual(after,before);
        }
        if(expectedStyle)assert.deepEqual(styles(doc.paragraph.runs),expectedStyle);
        assert.equal(after.runs.map(r=>r.text).join(''),line);
        assert.deepEqual(styles(after.runs).map(r=>r.slice(0,2)),styles(doc.paragraph.runs).map(r=>r.slice(0,2)));
        report.steps.push({phase,documentId:now,cursor:state.cursor,dirty:state.dirty,revision:state.revision,
          canUndo:state.canUndo,canRedo:state.canRedo,copy:fileHash(file),before,after,agent:doc});
        await shot('pencil-'+label+'-'+phase);
        return doc;
      };
      const originalText=(await read(id,paragraphId)).paragraph.text;
      const base=await check('original',originalText,0,undefined,{revision:initial.revision});
      const sourceStyle=styles(base.paragraph.runs);
      const start=matches[0].startOffset+(concurrent?0:1),end=matches[0].endOffset-(concurrent?0:1);
      const draft=concurrent?'待恢复':'核验';
      assert.equal(originalText.slice(start,end),concurrent?'gauge':'ol');
      if(!concurrent)assert.ok(sourceStyle.slice(start,end).every(style=>style[0]));
      const selectInput=async(index,doc,offset,to,value)=>{
        const selected=doc.paragraph.text.slice(offset,to);
        const choice=await select(p,selected,offset,to);
        await shot('pencil-'+label+'-target-'+index);
        await typing(value);
        const req=await seen(index,'args');
        assert.equal(req.id,id);
        assert.equal(req.revision,doc.revision);
        const {kind,paragraphId:node,startOffset,endOffset,text}=req.command;
        assert.deepEqual([kind,node,startOffset,endOffset,text],['word.editTextSelection',paragraphId,offset,to,value]);
        return {choice,req};
      };
      let accepted,committed;
      await instrument(id,concurrent);
      try {
        report.initialRequest=await selectInput(0,base,start,end,draft);
        if (concurrent) {
          assert.equal((await status()).cursor,0);
          const fresh=await read(id,paragraphId);
          assert.deepEqual(fresh,base);
          const agentText='Agent 复核';
          const command={kind:'word.editTextSelection',paragraphId,startOffset:start,endOffset:end,
            text:agentText,nodeRef:fresh.nodeRef};
          try {
            const result=await invoke('document_edit',{id,revision:fresh.revision,command});
            assert.equal(result.change.origin,'agent');
            assert.equal(result.change.revision,fresh.revision+1);
            assert.deepEqual(result.change.changedParts,['word/document.xml']);
            report.agent={command,change:result.change,held:await read(id,paragraphId)};
            assert.equal(report.agent.held.paragraph.text,replace(originalText,start,end,agentText));
            assert.equal((await status()).cursor,1);
          } finally {await evaluate('window.__pencil.release()')}
          const stale=await seen(0,'response');
          assert.equal(stale.ok,false);
          assert.match(stale.error,/版本/u);
          await observe(recovery);
          const notice=await until(()=>evaluate('window.__pencil.notices.find(value=>value.includes("版本"))'),'stale request notice');
          report.rejection={notice,stale};
          const line=replace(originalText,start,end,agentText);
          committed=await check('conflict',line,1,replaceStyle(base.paragraph.runs,start,end,agentText),
            {revision:report.agent.change.revision});
          assert.equal(report.steps.at(-1).after.recovery,true);
          assert.equal((await trace()).requests.length,1);
          assert.deepEqual(await clipboard.read(),{});
          await mouseClick(recovery);
          await until(()=>evaluate('!document.querySelector('+JSON.stringify(recovery)+')'),'recovery acknowledged');
          const recovered=(await clipboard.read())['text/plain'];
          assert.equal(recovered,draft);
          assert.deepEqual(await read(id,paragraphId),committed);
          const retryStart=committed.paragraph.text.indexOf('omega'),retryEnd=retryStart+'omega'.length;
          assert.ok(retryStart>start+agentText.length);
          assert.notEqual(retryStart,originalText.indexOf('omega'));
          report.retry={confirmed:'omega',recovered,...await selectInput(1,committed,retryStart,retryEnd,recovered)};
          const response=await seen(1,'response');
          assert.equal(response.ok,true,response.error);
          assert.equal(response.change.origin,'editor');
          assert.equal(response.change.revision,committed.revision+1);
          accepted=await check('retry-confirmed',replace(line,retryStart,retryEnd,recovered),2,
            replaceStyle(committed.paragraph.runs,retryStart,retryEnd,recovered),{revision:response.change.revision});
          assert.equal(accepted.paragraph.text.split(recovered).length,2);
          assert.ok(accepted.paragraph.text.includes(agentText));
          assert.equal(report.steps.at(-1).after.recovery,false);
          await clipboard.clear();
        } else {
          const result=await seen(0,'response');
          assert.equal(result.ok,true,result.error);
          assert.equal(result.change.origin,'editor');
          assert.equal(result.change.revision,base.revision+1);
          const line=replace(originalText,start,end,draft);
          await expect(p,line);
          report.retained=await select(p,draft,start,start+draft.length,true);
          accepted=await check('agent-read-selection',line,1,replaceStyle(base.paragraph.runs,start,end,draft),
            {revision:result.change.revision,selected:draft});
          const {source,content}=await invoke('document_read',{id,word:{scope:'paragraph',id:paragraphId,
            offset:start,limit:draft.length,nodeRef:accepted.nodeRef}});
          report.agentRange={source,content};
          const range=content.word;
          assert.equal(report.agentRange.source.revision,accepted.revision);
          assert.deepEqual([range.startOffset,range.endOffset,range.text],[start,start+draft.length,draft]);
          assert.ok(range.runs.length&&range.runs.every(r=>r.bold));
          report.otherParagraphs=[];
          for(const peer of matches.slice(1)){
            const other=await read(id,peer.paragraphId);
            assert.equal(other.paragraph.text,originalText);
            assert.deepEqual(styles(other.paragraph.runs),sourceStyle);
            report.otherParagraphs.push(other);
          }
          assert.deepEqual(await view(p),report.retained.paper);
        }
        const verifyHistory=async (phase,direction,expected)=>{
          await history(direction);
          const result=await check(phase,expected.paragraph.text,expected.cursor,styles(expected.paragraph.runs));
          assert.deepEqual(result.paragraph,expected.paragraph);
          return result;
        };
        if(concurrent)await verifyHistory('undo-retry','撤销',committed);
        await verifyHistory('undo-original','撤销',base);
        assert.equal((await status()).canUndo,false);
        if(concurrent)await verifyHistory('redo-agent','重做',committed);
        await verifyHistory('redo-editor','重做',accepted);
        assert.equal((await status()).canRedo,false);
        report.transport=await trace();
        assert.equal(report.transport.requests.length,concurrent?2:1);
      } finally {await evaluate('window.__pencil?.dispose()')}
      await saveDocument();
      const before=archive(source),after=archive(file);
      assert.notEqual(fileHash(file),original);
      assert.deepEqual(Object.keys(before).sort(),Object.keys(after).sort());
      assert.deepEqual(Object.keys(after).filter(k=>after[k]!==before[k]),['word/document.xml']);
      report.saved={sha256:fileHash(file),parts:after};
      const saved=await check('saved',accepted.paragraph.text,accepted.cursor,styles(accepted.paragraph.runs),{saved:true});
      assert.deepEqual(saved.paragraph,accepted.paragraph);
      await reopenSavedOffice(name,p);
      const reopened=await check('reopened',accepted.paragraph.text,0,styles(accepted.paragraph.runs),{reopened:true,saved:true});
      assert.deepEqual(reopened.paragraph,accepted.paragraph);
      assert.equal(fileHash(file),report.saved.sha256);
      assert.equal(fileHash(source),original);
      assert.deepEqual(await clipboard.read(),{});
      record('pencil-'+label,name,report);
      passed(report.item+' '+sample+' shared editor and agent revision, history and reopen');
      if(!concurrent)await toggleMax(false);
    }
  } finally {await clipboard.dispose()}
}
