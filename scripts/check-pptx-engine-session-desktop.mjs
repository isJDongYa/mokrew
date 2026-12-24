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
// E-01 and E-06 on a real, isolated desktop. The idle probe installs no
// animation loop or polling timer in the application being measured.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {setTimeout as sleep} from 'node:timers/promises';

const [brief,large]=['pptx-01-operations-briefing.pptx','pptx-70-large-composite-geometry.pptx'];
export const sessionInputs=[brief,large];
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const stamp=()=>performance.timeOrigin+performance.now();
const digest=file=>createHash('sha256').update(readFileSync(file)).digest('hex');

function observeSession(){
  const now=()=>performance.timeOrigin+performance.now();
  const requests=[],changes={all:0,slide:0,thumbnail:0,last:null,attributes:{}};
  const original=window.fetch;
  window.fetch=function(url,params){
    const start=now();
    const result=original.apply(this,arguments);
    if(typeof params?.body==='string' && String(url).endsWith('/api/action')){
      const {action}=JSON.parse(params.body);
      const request={action,start};
      requests.push(request);
      result.then(reply=>{request.status=reply.status;request.end=now()},()=>{request.error=true;request.end=now()});
    }
    return result;
  };
  const observer=new MutationObserver(records=>{
    changes.last=now();
    for(const record of records){
      changes.all++;
      const el=record.target.nodeType===1?record.target:record.target.parentElement;
      if(el?.closest('.document-body')) changes.slide++;
      if(el?.closest('.office-nav')) changes.thumbnail++;
      const name=record.attributeName||record.type;
      changes.attributes[name]=(changes.attributes[name]||0)+1;
    }
  });
  observer.observe(document.documentElement,{subtree:true,childList:true,characterData:true,attributes:true});
  window.sessionSummary=()=>({changes,pending:requests.filter(r=>!r.end).map(r=>r.action),calls:requests.length,
    waiting:document.querySelectorAll('[data-thumbnail-status=loading]').length,
    ready:document.querySelectorAll('[data-thumbnail-status=ready]').length,fonts:document.fonts.status});
  window.sessionActions=requests;
}

// Darwin rusage_info_v2 from sys/resource.h. Measure the test's own host,
// Electron process and its children. Disk bytes are physical, excluding cache
// hits. A process which exits between enumeration and sampling is omitted.
function processCounters(desktop){
  const listing=execFileSync('/bin/ps',['-axo','pid=,ppid='],{encoding:'utf8'}).trim().split('\n')
    .map(line=>line.trim().split(/\s+/u).map(Number));
  const group=new Set([desktop]);
  for(const pid of group)for(const [child,parent] of listing)if(parent===pid)group.add(child);
  const source=`
import ctypes,sys,json
lib=ctypes.CDLL('/usr/lib/libproc.dylib')
timebase=(ctypes.c_uint32*2)()
ctypes.CDLL('/usr/lib/libSystem.dylib').mach_timebase_info(ctypes.byref(timebase))
out=[]
for arg in sys.argv[1:]:
    buf=(ctypes.c_uint64*20)()
    if lib.proc_pid_rusage(int(arg),2,ctypes.byref(buf))==0:
        out.append(dict(pid=int(arg),cpuNs=(buf[2]+buf[3])*timebase[0]//timebase[1],wakeups=buf[4],pageIns=buf[6],
          rss=buf[8],footprint=buf[9],readBytes=buf[18],writeBytes=buf[19]))
print(json.dumps(out))
`;
  const rows=JSON.parse(execFileSync('/usr/bin/python3',['-c',source,process.pid,...group].map(String),{encoding:'utf8'}));
  assert.ok(rows.some(x=>x.pid===desktop)&&rows.some(x=>x.pid===process.pid));
  return rows;
}

async function sample(context,id,stage){
  const {call,evaluate,host,desktopPid}=context;
  const at=stamp();
  const metrics=Object.fromEntries((await call('Performance.getMetrics')).metrics.map(m=>[m.name,m.value]));
  const view=await evaluate('sessionSummary()');
  const native=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
  const cache=native.pageCacheStats?.();
  const handles=process.getActiveResourcesInfo().sort();
  const memory=process.memoryUsage();
  const processes=processCounters(desktopPid);
  return {stage,at,metrics,view,cache,memory,handles,processes,end:stamp()};
}

export async function checkEngineSession(context){
  const {activeDocument,call,evaluate,project,host,ui,openOffice,resize,toggleMax,mouseClick,mousePoint,
    until,savedChecklistSamples,passed,startup,tree,desktopPid}=context;
  const mode=process.env.MOKREW_PPTX_SESSION_CASE??'startup';
  assert.ok(['startup','empty','other','idle'].includes(mode));
  const name=mode==='idle'?large:brief;
  const file=join(project,name);
  const run={mode,name,startup,hostPid:process.pid,desktopPid,source:digest(file),lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
    observations:[],platform:process.platform};
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const visible=selector=>until(()=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)'),selector);
  const path='.file-row[aria-label="'+name+'"]';
  const thumb='.office-nav:not([hidden]) [data-slide-number="1"]';
  try{
    await call('Performance.enable');
    await resize(1550,945);
    await evaluate('('+observeSession.toString()+')()');
    await visible(path);
    run.filesReady=stamp();
    let other;
    if(mode==='other'){
      await openOffice(large,page);
      other=await activeDocument();
      run.other={id:other,sha:digest(join(project,large))};
      await toggleMax(false);
      await visible(path);
      await frames();
    }
    if(mode==='empty'||mode==='other')await sleep(3000);
    const checkTab='.tab[data-active=true] button[aria-label="'+name+'"]';
    run.open=stamp();
    await mouseClick(path);
    await visible(checkTab);
    await visible(page);
    const id=await activeDocument();
    run.id=id;
    const state=()=>host.runtime.dispatch('document.status',{id});
    const before=await state();
    assert.equal(before.path,file);
    // The read view has source-qualified AST ids. Selection handles are
    // installed only when the user enters edit mode.
    const locate=page+' [data-slide-text-object^="slide:"]';
    await visible(locate);
    await frames();
    run.target=await evaluate('('+ui(locate)+').dataset.slideTextObject.slice(6)');
    run.located=stamp();
    assert.ok(run.target);
    const revision=()=>evaluate(ui(page)+'?.dataset.documentRevision');
    assert.equal(await revision(),String(before.revision));
    run.before=before.revision;
    if(mode==='idle'){
      const first=stamp();
      for(const [stage,after] of [['first',0],['settled',5000],['idle',10000],['long',30000]]){
        if(after)await sleep(Math.max(0,after+first-stamp()));
        run.observations.push(await sample(context,id,stage));
      }
      assert.equal((await state()).revision,before.revision);
      const last=run.observations.at(-1).view;
      assert.equal(last.waiting,0);
      assert.equal(last.fonts,'loaded');
      assert.equal(await revision(),String(before.revision));
    }else{
      await mouseClick('.document-mode[aria-label="编辑"]');
      await visible('.document-mode[aria-label="只读"]:not([aria-busy])');
      await visible(thumb);
      await frames();
      const editing=await state();
      assert.equal(editing.dirty,false);
      run.editMode=editing.revision;
      const point=await mousePoint(thumb);
      for(const type of ['mousePressed','mouseReleased'])
        await call('Input.dispatchMouseEvent',{type,...point,clickCount:1,button:'right',buttons:type==='mousePressed'?2:0});
      const hide='[role=menuitem][aria-label="隐藏幻灯片"]:not(:disabled)';
      await visible(hide);
      run.editStart=stamp();
      await mouseClick(hide);
      const edited=await until(async()=>{const v=await state();return v.revision>editing.revision&&v},'first hide accepted');
      run.committed=stamp();
      await until(async()=>await revision()===String(edited.revision),'edited revision on screen');
      await frames();
      run.painted=stamp();
      run.after=edited.revision;
      assert.equal(edited.dirty,true);
      assert.equal(edited.revision,editing.revision+1);
      if(other){
        const preserved=await host.runtime.dispatch('document.status',{id:other});
        assert.equal(preserved.path,join(project,large));
        assert.equal(preserved.dirty,false);
      }
    }
    const {content}=await host.runtime.dispatch('document.preview',{id,view:'workbench'});
    const slides=content.presentation.slides;
    assert.ok(slides[0].elements.some(s=>s.id===run.target));
    assert.equal(Boolean(slides[0].hidden),mode!=='idle');
    run.pages=slides.length;
    run.hidden=slides[0].hidden;
    assert.equal(run.source,digest(file));
    run.ok=true;
    passed(mode==='idle'?'E-06':'E-01',mode);
  }finally{
    run.actions=await evaluate('sessionActions').catch(()=>[]);
    run.rendererStart=await evaluate('performance.timeOrigin').catch(()=>null);
    run.peakHostRss=process.resourceUsage().maxRSS*1024;
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'engine-session.json'),JSON.stringify(run,null,2)+'\n');
  }
}
