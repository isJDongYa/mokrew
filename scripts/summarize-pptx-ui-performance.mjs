// Aggregate only completed real desktop rounds. Preserve failures and the
// original observations separately from the summary and timing comparisons.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {existsSync,readFileSync,writeFileSync,mkdirSync,copyFileSync} from 'node:fs';
import {join,basename,dirname} from 'node:path';
import {gzipSync} from 'node:zlib';
import {unzipSync} from 'fflate';

const [out,...batches]=process.argv.slice(2);
const pilots=batches.includes('--pilots')?batches.splice(batches.indexOf('--pilots')).slice(1):[];
assert.ok(out&&batches.length,'output directory followed by one or more run directories');
const fixtures=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const read=file=>JSON.parse(readFileSync(file,'utf8'));
const pick=(file,fallback)=>existsSync(file)?read(file):fallback;
const median=xs=>xs.length?(xs[Math.floor(xs.length/2)]+xs[Math.floor((xs.length-1)/2)])/2:null;
const round=n=>Number.isFinite(n)?Math.round(n*100)/100:null;
function stats(values){
  const xs=values.filter(Number.isFinite).sort((a,b)=>a-b);
  if(!xs.length)return null;
  const mid=median(xs);
  return {n:xs.length,min:round(xs[0]),p50:round(mid),max:round(xs.at(-1)),
    spread:round(xs.at(-1)-xs[0]),mad:round(median(xs.map(v=>Math.abs(v-mid)).sort((a,b)=>a-b)))};
}
const measures={text:'save',live:'save',shortcut:'save',ime:'native-confirm',selection:'selectRange',switch:'switchAway',
  close:'saveClose',lifecycle:'reopen',dense:'secondWrite',menu:'save',scroll:'scroll',reorder:'dragSlide',double:'enter-double',
  enter:'enter-enter',copy:'replaceCopy',as:'saveAs',nativeAs:'acceptToDisk',recovery:'restartDesktop',table:'chartUpdate',layout:'apply',background:'apply',
  picture:'cropConfirm',effect:'effectPreview',rehearse:'keepTimings',drag:'drag',paste:'pastePlain',rich:'pasteRich'};
const references={text:'02/07',live:'07/08',shortcut:'07',ime:'03',selection:'04',switch:'08/11',close:'08/11',lifecycle:'12',
  dense:'10',menu:'20',scroll:'06',reorder:'15',double:'13',enter:'13',copy:'09',as:'09',nativeAs:'09',recovery:'11',table:'17',
  layout:'16',background:'16',picture:'18',effect:'18',rehearse:'19',drag:'14',paste:'05',rich:'05',
  queueDelayedAs:'09/10',queueDelayedClose:'08/10/11',queueNotes:'10'};
const rows=[],raw=[],groups=[],screens=[],inputs=new Map(),largeEdits=new Map();
const nativeOutputs=new Map();
const zipParts=bytes=>Object.fromEntries(Object.entries(unzipSync(bytes)).map(([part,data])=>[part,sha(data)]));
function checksum(r,dir,folder){
  if(!r.source||!r.name)return;
  if(!inputs.has(r.source)){
    const file=r.key.startsWith('B')?[join(folder,r.key+'.pptx'),join(dirname(folder),r.key+'.pptx'),process.env['MOKREW_UI_'+r.key]].find(p=>p&&existsSync(p)):join(fixtures,r.name);
    assert.ok(file,'missing unmodified '+r.key);
    const bytes=readFileSync(file);
    assert.equal(sha(bytes),r.source,'input bytes have changed '+r.key);
    inputs.set(r.source,zipParts(bytes));
  }
  const file=join(dir,'saved.pptx');
  if(!existsSync(file))return;
  const bytes=readFileSync(file);
  assert.equal(sha(bytes),r.saved,r.id+' persisted artifact mismatch');
  const before=inputs.get(r.source),after=zipParts(bytes);
  const unchanged=Object.keys(before).filter(part=>before[part]===after[part]);
  const changed=Object.keys(after).filter(part=>after[part]!==before[part]);
  const missing=Object.keys(before).filter(part=>!(part in after));
  if(r.ok&&r.scenario==='nativeAs'){
    assert.deepEqual(missing,[]);
    assert.equal(changed.length,1);
    assert.match(changed[0],/^ppt\/slides\/slide\d+\.xml$/u);
    assert.equal(unchanged.length,Object.keys(before).length-1);
    if(nativeOutputs.has(r.source))assert.equal(nativeOutputs.get(r.source),r.saved,'identical native Save As output');
    nativeOutputs.set(r.source,r.saved);
    if(r.nativeSource){
      assert.equal(r.nativeSource.afterConflict,r.nativeSource.collision);
      assert.equal(r.nativeSource.sha256,r.source);
      assert.equal(r.nativeSource.savedAs,r.saved);
      assert.notEqual(r.saved,r.source);
    }
  }
  if(r.ok&&r.key==='B300'&&['menu','text'].includes(r.scenario)){
    // P101's media slide is last in the generated input. The first logical
    // slide is slide2.xml on disk. No other part may change in either route.
    const part='ppt/slides/slide2.xml',key=r.source+'/'+r.scenario;
    assert.deepEqual(changed,[part]);
    assert.deepEqual(missing,[]);
    assert.equal(unchanged.length,638);
    if(largeEdits.has(key))assert.equal(after[part],largeEdits.get(key),'B300 operation changed its output');
    largeEdits.set(key,after[part]);
  }
  return {writtenBytes:bytes.length,parts:Object.keys(after).length,unchanged:unchanged.length,changed,missing,
    changedHashes:Object.fromEntries(changed.map(part=>[part,after[part]]))};
}
function derive(r,trace){
  const labels={};
  const put=(key,v)=>{if(Number.isFinite(v)&&v>=0)(labels[key]??=[]).push(v)};
  const parts=r.steps??[];
  const first=label=>parts.find(s=>s.label===label);
  const events=trace?.events??[];
  const open=first('open');
  const requests=trace?.requests??[];
  const saves=requests.filter(req=>req.action==='document.save');
  if(r.ok&&['as','nativeAs'].includes(r.scenario)){
    const conflict=first('conflict'),save=first('saveAs');
    assert.ok(first('cancelPicker').end<conflict.start&&conflict.end<save.start);
    assert.match(conflict.reason,/另存目标已存在/u);
    assert.deepEqual(saves.map(t=>t.status),[400,200]);
    assert.equal(saves[0].revision,saves[1].revision,'retry the same edit after the name conflict');
    assert.ok(save.readable>=save.start&&save.title>=save.start);
    if(r.scenario==='nativeAs'){
      const cancel=first('cancelNative');
      assert.ok(r.visible&&cancel.end<first('cancelPicker').start);
      for(const step of [cancel,conflict,save]){
        assert.ok(step.panelRequest>=step.start&&step.sheet>=step.panelRequest&&step.confirmed>=step.sheet);
        assert.ok(step.confirmed<=step.end);
      }
      assert.ok(conflict.replaced>=conflict.confirmed&&conflict.replaced<=saves[0].at);
      assert.ok(save.confirmed<=saves[1].at&&save.readable>=save.confirmed&&save.title>=save.confirmed);
      put('nativeCancelOpen',cancel.sheet-cancel.panelRequest);
      put('nativeCancelReturn',cancel.end-cancel.confirmed);
      put('nativeConflictOpen',conflict.sheet-conflict.panelRequest);
      put('nativeConflictReturn',conflict.end-conflict.replaced);
      put('nativeSaveOpen',save.sheet-save.panelRequest);
    }
  }
  put('launch',r.startupMs);
  if(open){
    put('openToMount',open.mounted-open.start);
    put('openToEditable',first('editMode')?.end-open.start);
    put('openToInput',first('input')?.reflected-open.start);
    put('openToInputFrames',first('input')?.end-open.start);
  }
  for(const step of parts){
    if(!step.ok)continue;
    put(step.label,step.ms);
    const end=step.end;
    const start=step.start;
    const intervals=(trace?.frames??[]).filter(t=>t>=start&&t<=end);
    const gaps=intervals.slice(1).map((t,i)=>t-intervals[i]);
    if(gaps.length)put('frameMax.'+step.label,Math.max(...gaps));
    if(step.label==='reopen'&&['nativeAs','as'].includes(r.scenario)){
      const operations=requests.filter(t=>t.at>=start&&t.at<=end);
      const begin=operations.find(t=>t.action==='document.open');
      const mount=events.find(t=>t.at>=begin?.at&&t.at<=end&&t.kind==='surface'&&t.state?.[0]);
      put('reopenBeforeOpen',begin?.at-start);
      put('reopenOpenRpc',begin?.end-begin?.at);
      put('reopenOpenToSurface',mount?.at-begin?.end);
      put('reopenAfterSurface',end-mount?.at);
      for(const action of ['runtime.snapshot','runtime.observeFiles','document.preview','document.mode']){
        put('reopenLongest.'+action,Math.max(...operations.filter(t=>t.action===action).map(t=>t.end-t.at)));
      }
      if(step.host){
        for(const name of new Set(step.host.map(q=>q.name))){
          put('reopenHost.'+name,Math.max(...step.host.filter(t=>t.name===name).map(t=>t.end-t.at)));
        }
        put('reopenHostLongestGap',Math.max(0,...step.hostGaps.map(t=>t.end-t.at)));
      }
    }
    if(step.label==='input'){
      put('inputDom',step.reflected-step.sent);
      put('inputCaret',events.find(e=>e.kind==='caret'&&e.at>=step.sent&&e.at<=end+70)?.at-step.sent);
      put('inputFrame',events.find(e=>e.kind==='inputFrame'&&e.at>=step.sent&&e.at<=end+70)?.at-step.sent);
    }
    if(step.label==='commit'){
      put('inputToAst',step.committed-start);
      put('postCommit',end-step.committed);
    }
    if(step.label==='save'){
      const sent=step.sent;
      const write=saves.find(q=>q.at>=sent&&q.at<=end);
      const tasks=(trace?.tasks??[]).filter(t=>t.start>=sent&&t.start<end);
      put('writeLaunch',write?.at-sent);
      put('firstLongTask',tasks[0]?.start-sent);
      put('longestBlocked',Math.max(...tasks.map(t=>t.duration)));
      put('firstFrameStall',intervals[gaps.findIndex(g=>g>=50)]-sent);
      put('readable',step.fileReadable-sent);
      put('clean',step.iconCleared-sent);
      put('retype',parts.find(s=>s.label==='input'&&s.start>end)?.reflected-sent);
      const retained=requests.find(cmd=>cmd.at>=start&&cmd.at<=end&&cmd.action==='document.command');
      put('inlineToCommit',retained?.end-sent);
    }
    if(step.label==='denseSave'){
      if(r.ok){
        assert.equal(saves.length,2,'exactly two save operations for two edits');
        assert.ok(saves[0].revision<saves[1].revision&&saves[0].end<=saves[1].at,'revision and RPC order');
        const interval=events.filter(e=>e.kind==='surface'&&e.at>=saves[0].at&&e.at<saves[1].end);
        assert.ok(interval.length&&interval.every(e=>e.state[2]),'dirty feedback retained until second save');
        assert.ok(events.some(e=>e.kind==='surface'&&e.at>=saves[1].end&&!e.state[2]),'clean indicator after second save');
      }
      put('secondWrite',saves[1]?.end-step.saveSent);
      put('firstWrite',saves[0]?.end-step.keys[0]?.at);
      put('firstDisk',step.writes?.[0]?.at-step.keys[0]?.at);
      put('afterFirst',saves[1]?.at-saves[0]?.end);
      put('longestBlocked',Math.max(...(trace?.tasks??[]).filter(t=>t.start>=start&&t.start<end).map(t=>t.duration)));
      put('queuedSaveDelay',saves[1]?.at-step.saveSent);
      put('inputQueue',r.overlap?.queuedMs);
      put('writesToDisk',step.writes?.[1]?.at-step.saveSent);
    }
    if(step.label==='openPicker')put('pickerChosenToVisible',step.end-step.chosen);
    if((step.label==='saveAs'||step.label==='conflict')&&['as','nativeAs'].includes(r.scenario)){
      const rpc=saves.find(t=>t.at>=step.start&&t.at<=step.end);
      if(rpc)put(step.label+'Rpc',rpc.end-rpc.at);
    }
    if(step.label==='saveAs'){
      // The host and CDP driver can share the same event loop. The return
      // from click() can itself wait until the disk write is complete.
      put('pressToDisk',step.readable-step.start);
      put('pressToTitle',step.title-step.start);
      put('acceptToDisk',step.readable-step.confirmed);
      put('acceptToTitle',step.title-step.confirmed);
    }
    if(step.label==='effectPreview'){
      put('strengthToDecode',step.decoded-step.input);
      put('strengthToFrame',step.end-step.input);
    }
    if((step.label==='selectRange'||step.label==='caret')&&step.rangeChanges){
      const prefix=step.label+'.';
      put(prefix+'renders',step.ribbonRenders.length);
      put(prefix+'beforeRelease',step.beforeRelease);
      put(prefix+'nativeEvents',step.rangeChanges.length);
      put(prefix+'firstSelection',step.toSelection);
      put(prefix+'finalToolbar',step.toCommands);
      put(prefix+'focusFeedback',step.toFeedback);
      for(const [key,value] of Object.entries(step.work??{}))put(prefix+key,value);
    }
    if(step.label==='apply'){
      put('applyToChange',step.applied-step.click);
      put('applyToThumb',step.ready-step.click);
    }
    if(step.label==='scroll'&&r.navigation){
      const wheel=events.find(e=>e.kind==='wheel'&&e.at>=start&&e.at<=end);
      const visible=r.navigation.find(f=>f.at>=wheel?.at&&f.top>step.top&&f.visible.length&&!f.pending.length);
      put('wheelToReady',visible?.at-wheel?.at);
    }
    if(step.label==='pasteRich'||step.label==='pastePlain'){
      const started=events.find(e=>e.kind==='paste'&&e.at>=start&&e.at<=end)?.at??start;
      const command=requests.find(q=>q.action==='document.command'&&q.at>=start&&q.at<=end);
      put('pasteToCommand',command?.at-started);
      put('pasteCommand',command?.end-command?.at);
      put('pasteToInsertion',step.inserted-started);
      put('pasteStability',step.end-step.inserted);
    }
    if(step.label==='drag'||step.label==='marquee'){
      put('releaseToRepaint',step.end-step.release);
      for(const ms of step.moves??[])put('moveToFrame',ms);
    }
    if(step.label==='native-confirm'||step.label==='native-cancel'){
      const native=events.find(e=>e.kind==='compositionupdate'&&e.trusted&&e.at>=step.sent&&e.at<=end);
      put('nativeMarkToFrame',events.find(e=>e.kind==='inputFrame'&&e.at>=native?.at)?.at-native?.at);
    }
  }
  for(const req of saves)put('saveRpc',req.end-req.at);
  if(r.navigation?.length){
    let blank=0,wait=0;
    for(const [i,f] of r.navigation.entries()){
      const elapsed=(r.navigation[i+1]?.at??f.at)-f.at;
      if(!f.scene)blank+=elapsed;
      if(f.pending.length)wait+=elapsed;
    }
    put('sceneAbsent',blank);
    put('visibleThumbPending',wait);
    put('retainedReadyThumbnails',Math.max(...r.navigation.map(f=>f.ready-f.visible.filter(id=>!f.pending.includes(id)).length)));
  }
  const frames=trace?.frames??[];
  const intervals=frames.slice(1).map((n,i)=>n-frames[i]);
  put('maxRafGap',Math.max(...intervals));
  put('taskMs',parts.filter(s=>s.ok&&!s.exclude).reduce((sum,s)=>sum+s.ms,0));
  put('peakMiB',r.peakTreeKiB/1024);
  return {labels:Object.fromEntries(Object.entries(labels).map(([k,values])=>[k,stats(values)])),raf:stats(intervals),
    over50ms:intervals.filter(t=>t>50).length,longTasks:trace?.tasks?.length,commands:requests.filter(q=>q.action==='document.command').length,
    saves:saves.length,firstCleanAfterLastSave:events.find(e=>e.kind==='surface'&&e.at>=saves.at(-1)?.end&&!e.state[2])?.at};
}
const traceDir=join(out,'perf-ui-screens');
mkdirSync(traceDir,{recursive:true});
for(const folder of batches){
  const {metrics,runs}=read(join(folder,'ui-runs.json'));
  const batch=basename(folder);
  for(const run of runs){
    if(run.timedOut||run.signal||run.exit!==0)run.ok=false;
    const dir=join(folder,run.id),trace=pick(join(dir,'trace.json'),null);
    const resources=pick(join(dir,'resources.json'),[]);
    const pkg=checksum(run,dir,folder);
    const timings=derive(run,trace);
    for(const w of run.windows??[]){
      if(!Array.isArray(w.timers))continue;
      const period=run.steps.filter(s=>s.start>=w.start&&s.start<=w.end);
      w.worst=period.reduce((worst,s)=>!worst||s.ms>worst.ms?{label:s.label,ms:s.ms}:worst,null);
      w.peakMiB=round(Math.max(...resources.filter(v=>v.at>=w.start&&v.at<=w.end).map(v=>v.rssKiB/1024)));
      w.raf=stats((trace.frames??[]).slice(1).flatMap((v,i)=>v>=w.start&&v<=w.end?[v-trace.frames[i]]:[]));
    }
    let screen;
    if(run.visible&&run.firstScreen){
      const img=join(dir,run.firstScreen.file);
      assert.equal(sha(readFileSync(img)),run.firstScreen.sha256);
      screen='perf-ui-screens/'+batch+'-'+run.id+'.png';
      copyFileSync(img,join(out,screen));screens.push(screen);
    }
    const key=batch+'/'+run.id;
    raw.push({key,metrics,run,trace,beforeExit:pick(join(dir,'before-exit.json'),undefined),resources,pkg,timings,screen});
    const {labels,...diag}=timings;
    rows.push({key,batch,job:run.job,scenario:run.scenario,fixture:run.key,round:run.round,phase:run.phase,version:run.fingerprint,launch:run.launch,
      source:run.source,output:run.saved,ok:run.ok,diagnostic:Boolean(run.diagnostic||run.steps?.some(t=>t.hostGaps)),error:run.error,timeout:run.timedOut||/time.?out|timed out/iu.test(run.error??''),
      visible:run.visible,window:run.window,screen,checks:run.checks,stages:Object.fromEntries(Object.entries(labels).map(([k,s])=>[k,s.p50])),diag,
      overlap:run.overlap,actual:run.actual,versions:run.versions,limit:run.limit,changed:pkg?.changed,removed:pkg?.missing,unchanged:pkg?.unchanged});
  }
  for(const job of new Set(runs.map(s=>s.job))){
    const all=rows.filter(r=>r.batch===batch&&r.job===job);
    const r=all[0];
    const startup=r.scenario==='text'&&r.visible&&r.fixture==='P046';
    const focus=startup?'openToInput':measures[r.scenario]??'taskMs';
    const ids=startup?'01':job==='text:B300'?'20':references[r.scenario]??'10';
    const summarize=phase=>{
      const phaseRows=all.filter(item=>item.phase===phase);
      const verified=phaseRows.filter(item=>item.ok);
      const stages=Object.fromEntries([...new Set(verified.flatMap(item=>Object.keys(item.stages)))].map(k=>[k,stats(verified.map(row=>row.stages[k]))]));
      const peak=stats(phaseRows.map(row=>row.stages.peakMiB));
      const slowest=verified.slice().sort((a,b)=>(b.stages[focus]??0)-(a.stages[focus]??0))[0]?.key;
      return {attempts:phaseRows.length,ok:verified.length,failed:phaseRows.length-verified.length,timeout:phaseRows.filter(x=>x.timeout).length,
        version:phaseRows[0]?.version,peak,slowest,stages};
    };
    const before=summarize('before'),after=summarize('after');
    const sameInput=new Set(all.map(r=>r.source)).size===1&&Boolean(r.source);
    const windows=new Set(all.map(r=>JSON.stringify([r.visible,r.window?.width,r.window?.height,r.window?.scale,r.window?.devicePixelRatio,r.window?.fonts])));
    const pairs=before.attempts===after.attempts&&before.attempts>0&&all.every(r=>all.some(q=>q.phase!==r.phase&&q.round===r.round));
    const sameLaunch=new Set(all.map(r=>Boolean(r.launch?.emptyLaunch))).size===1;
    const comparable=pairs&&sameInput&&sameLaunch&&windows.size===1&&all.every(r=>!r.diagnostic&&r.ok);
    const ratio=comparable&&before.stages[focus]?.p50&&after.stages[focus]?round(100*(after.stages[focus].p50/before.stages[focus].p50-1)):null;
    groups.push({batch,job,ids,focus,sameInput,sameLaunch,sameWindow:windows.size===1,paired:pairs,source:r.source,
      before,after,comparable,medianDeltaPercent:ratio});
  }
}
const write=(name,data)=>writeFileSync(join(out,name),data);
write('perf-ui-raw.json.gz',gzipSync(JSON.stringify(raw),{level:9}));
if(pilots.length){
  const results=pilots.map(folder=>{
    const {runs}=read(join(folder,'ui-runs.json'));
    return {batch:basename(folder),attempted:runs.length,verified:runs.filter(r=>r.ok).length,
      runs:runs.map(({id,job,phase,round,visible,fingerprint,source,ok,error,timedOut,elapsedMs,peakTreeKiB,saved,actual,overlap,checks,steps})=>({
        id,job,phase,round,visible,fingerprint,source,ok,error,timedOut,elapsedMs,peakTreeKiB,saved,actual,overlap,checks,
        steps:steps?.map(({label,ok,ms})=>({label,ok,ms}))}))};
  });
  write('perf-ui-pilots.json.gz',gzipSync(JSON.stringify(results),{level:9}));
}
write('perf-ui-summary.json',JSON.stringify({groups,rows},null,2)+'\n');
const label=s=>s?s.p50+' / '+s.max+' / '+s.spread:'—';
const count=s=>s.ok+'/'+s.attempts;
const lines=['# 人工操作逐场对照','',
  '表内耗时为每轮该阶段中位数的 P50、最大值和极差，单位 ms。成功数包含业务断言和落盘结果。前后任一失败、窗口或启动方式不同、诊断探针或未形成配对时不计算相对值。最大 RSS 以 MiB 计，包含失败轮次。','',
  '| 批次 | 编号 | 场景 | 阶段 | 基准成功 | 候选成功 | 基准耗时 | 候选耗时 | P50 变化 | 最高 RSS 基准 / 候选 |',
  '| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |'];
for(const g of groups){
  const {before:a,after:b,focus:k}=g;
  lines.push('| '+[g.batch,g.ids,g.job,k,count(a),count(b),label(a.stages[k]),label(b.stages[k]),g.medianDeltaPercent===null?'—':g.medianDeltaPercent+'%',
    (a.peak?.max??'—')+' / '+(b.peak?.max??'—')].join(' | ')+' |');
}
const selections=rows.filter(r=>r.scenario==='selection'&&r.stages['selectRange.renders']!==undefined);
const moved=rows.filter(r=>r.scenario==='as');
const native=rows.filter(r=>r.scenario==='nativeAs');
if(native.length){
  lines.push('','## U-09 本机系统另存为面板','',
    '从工作台调用系统面板到首次读到本实例的独立系统面板，分开记录取消、同名和新文件三次首显。取消以按下系统取消到恢复原选址器和内容复核为止。同名以按下系统替换到工作台拒绝且核对目标原内容为止。成功按下系统保存至文件可读和新标题各自计时。单位为毫秒。','',
    '| 轮次 | 首开 | 取消 | 同名首显 | 替换被拒 | 冲突 RPC | 成功首显 | 成功 RPC | 文件可读 | 标题变更 | 独立重开 |',
    '| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |');
  for(const r of native){
    const keys=['nativeCancelOpen','nativeCancelReturn','nativeConflictOpen','nativeConflictReturn','conflictRpc','nativeSaveOpen','saveAsRpc','acceptToDisk','acceptToTitle','reopen'];
    lines.push('| '+[r.key,...keys.map(k=>r.stages[k]??'—')].join(' | ')+' |');
  }
}
if(moved.length){
  lines.push('','## U-09 另存、冲突与重开','',
    '每个场景先取消一次，再尝试同名路径。保留未保存编辑后改用新文件名并落盘。可读及新标题从派发确认点击前计时，以免事件循环忙时漏计点击返回前的等待。单位为毫秒。','',
    '| 轮次 | 选址窗口 | 取消 | 提示同名 | 冲突 RPC | 成功 RPC | 文件可读 | 标题变更 | 另存完成 | 独立重开 |',
    '| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |');
  for(const r of moved){
    const keys=['openPicker','cancelPicker','conflict','conflictRpc','saveAsRpc','pressToDisk','pressToTitle','saveAs','reopen'];
    lines.push('| '+[r.key,...keys.map(k=>r.stages[k]??'—')].join(' | ')+' |');
  }
}
if(selections.length){
  lines.push('','## U-04 拖选反馈与渲染开销','',
    '每次取三次拖选的中位数。时长单位为毫秒。首次变化按浏览器 selectionchange 事件，重建按实际功能组节点替换，反馈在抬起后复核选区和焦点。任务、脚本、布局、样式为同一段内渲染进程的累计时长，彼此包含，不能相加。未启用额外性能取样的轮次留空。','',
    '| 轮次 | 首次变化 | 抬起前重建 | 总重建 | 焦点反馈 | 任务 | 脚本 | 布局 | 样式 | 总时长 |',
    '| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |');
  for(const r of selections){
    const keys=['firstSelection','beforeRelease','renders','focusFeedback','TaskDuration','ScriptDuration','LayoutDuration','RecalcStyleDuration'];
    lines.push('| '+[r.key,...keys.map(k=>r.stages['selectRange.'+k]??'—'),r.stages.selectRange].join(' | ')+' |');
  }
}
lines.push('','## U-20 大稿逐轮反馈','',
  '时间均为毫秒。点击起点到调用是开始发起保存请求的时间。首个长帧为保存内第一个至少 50 ms 的帧间隔起点。长任务从渲染器 PerformanceObserver 独立取样，未观察到时留空。首次可读取实际替换后的文件非空时刻，文件正确性再以真实冷开核验。','',
  '| 轮次 | 发起调用 | 保存 RPC | 首个长帧 | 最大帧间隔 | 首个长任务 | 最长任务 | 文件可读 | 脏标清除 | 保存结束 | 再次输入 | 重开 |',
  '| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |');
for(const r of rows.filter(r=>r.fixture==='B300'&&['text','menu'].includes(r.scenario))){
  const keys=['writeLaunch','saveRpc','firstFrameStall','frameMax.save','firstLongTask','longestBlocked','readable','clean','save','retype','reopen'];
  lines.push('| '+[r.key,...keys.map(k=>r.stages[k]??'—')].join(' | ')+' |');
}
lines.push('','## C-07 与 U-10 两次实际写盘','',
  '只列有逐版磁盘快照的轮次。键入等待指派发 b 到真实 keydown，排队指第二次快捷键到第二个保存请求开始，写盘及返回相对每次快捷键。未产生第二版时显示空位，不能计为更快。完整文本与两份文件的 SHA-256 在逐次 JSON 的 versions 字段。','',
  '| 轮次 | 首次写盘 | 首次返回 | 键入等待 | 排队 | 最长阻塞 | 再次写盘 | 再次返回 | 逐版重开文字前缀 |',
  '| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | --- |');
for(const r of rows.filter(r=>r.scenario==='dense'&&r.versions)){
  const keys=['firstDisk','firstWrite','inputQueue','queuedSaveDelay','longestBlocked','writesToDisk','secondWrite'];
  lines.push('| '+[r.key,...keys.map(k=>r.stages[k]??'—'),r.versions.map(v=>v.text.slice(0,7)).join(' → ')].join(' | ')+' |');
}
lines.push('','## 首屏截图','',...screens.map(file=>'- ['+basename(file)+']('+file+')'),'','## 未通过的轮次','');
for(const r of rows.filter(r=>!r.ok))lines.push('- '+r.key+'，'+(r.error??'进程异常').replace(/\s+/gu,' ').slice(0,210));
write('perf-ui-comparison.md',lines.join('\n')+'\n');
console.log(JSON.stringify({attempted:rows.length,verified:rows.filter(row=>row.ok).length,groups:groups.length,comparable:groups.filter(g=>g.comparable).length}));
