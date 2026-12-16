// Group literal inputs and successful host actions. Keep every input, phase,
// transaction, resource observation and negative control in the raw archive.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {join} from 'node:path';
import {gzipSync} from 'node:zlib';
const [guard,save,text,out]=process.argv.slice(2);
const read=path=>JSON.parse(fs.readFileSync(path));
const cases=read(guard),original=read(save),written=read(text);
assert.ok(cases.ok);
assert.deepEqual(original.builds,written.trees);
assert.deepEqual([cases.baseline,cases.candidate],[original.builds.A,original.builds.B]);
const groups=[];
const stats=values=>{
  const sorted=values.slice().sort((a,b)=>a-b);
  if(!sorted.length)return;
  const n=sorted.length;
  const p50=(sorted[Math.floor((n-1)/2)]+sorted[Math.floor(n/2)])/2;
  return {n,p50,max:sorted.at(-1),min:sorted[0],spread:sorted.at(-1)-sorted[0]};
};
const group=(name,runs)=>{
  const phases={};
  for(const key of ['A','B']){
    const phase=runs.filter(r=>r.key===key);
    const events=phase.filter(r=>r.ok);
    const values=fn=>stats(events.map(fn));
    const stage=name=>values(r=>r.e.stages.filter(s=>s.name===name).reduce((v,s)=>v+s.end-s.at,0));
    const slow=events.slice().sort((a,b)=>b.wall-a.wall)[0];
    phases[key]={attempts:phase.length,ok:events.length,failed:phase.length-events.length,
      compiler:stage('serializePackage'),atomic:stage('atomic'),sync:stage('fsync'),reply:values(r=>r.reply),
      wall:values(r=>r.wall),peakMiB:values(r=>r.peak),slowest:slow?.run};
  }
  groups.push({name,...phases});
};
for(const code of ['P046','P115']){
  for(const label of ['fresh','same','undone','round-0']){
    group(code+' '+label,original.runs.filter(r=>r.id===code).map(r=>{
      const e=r.events?.find(e=>e.label===label);
      const u=r.unchanged?.find(x=>x.kind===label);
      if(r.passed&&label!=='round-0'){
        assert.ok(u?.sameBytes&&u.unchangedSource&&u.identicalAst&&!u.dirty);
        assert.equal(u.ready,u.after);
        if(u.compilation)assert.equal(u.compilation.regeneratedCount,0);
      }
      return {key:r.key,ok:!!r.passed&&!!e,run:r.index,wall:u?.persistedMs??e?.reply,reply:e?.reply,e,peak:e?.peak/1048576};
    }));
  }
  for(const kind of ['save-as','in-place','copy']){
    const label=code+'-'+kind;
    group(label,written.runs.map(r=>{
      const e=r.events?.find(e=>e.label===label);
      return {key:r.key,ok:!!r.ok&&!!e?.ok,run:r.index,wall:e?.confirmMs,reply:e?.confirmMs,e,peak:e?.peakMiB};
    }));
  }
}
fs.mkdirSync(out,{recursive:true});
const write=(file,bytes)=>fs.writeFileSync(join(out,file),bytes);
write('compiler-bindings.json',JSON.stringify(cases,null,2)+'\n');
write('compiler-raw.json.gz',gzipSync(JSON.stringify({original,written}),{level:9}));
write('compiler-groups.json',JSON.stringify(groups,null,2)+'\n');
const pair=(ab,key,stat='p50')=>[ab.A,ab.B].map(d=>d[key]?.[stat]?.toFixed(3)??'—').join(' → ');
const lines=['# PPTX 文件保存分段计时','',
  '构建 '+cases.baseline.slice(0,12)+' → '+cases.candidate.slice(0,12)+'，无修改与隐藏组 '+original.which+'，正文组 '+written.sequence+'。每项使用独立输入副本，实际写入并冷重开。两个版本的运行顺序均在[主机原始记录](compiler-raw.json.gz)中。另附[峰值、极差及最慢轮次索引](compiler-groups.json)和[全量、增量与拒写组](compiler-bindings.json)。','',
  '单位为毫秒，内存峰值为 MiB。fresh 是只读另存，same 是设置当前值后另存，undone 是编辑再撤销后另存，这三项总时长包含前置操作，其余按主机保存请求至回复。round-0 是隐藏状态切换后的首次原位保存。正文依次为同名被拒后的新文件名另存、原位保存和独立副本，另存的冲突尝试单列在原始记录。分段中位数不能相加。','',
  '| 场景 | 基线及候选通过 | 总时长 P50 | 最大 | 极差 | 编译 P50 | 原子保存 P50 | 同步 P50 | 峰值内存 |',
  '| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |'];
for(const r of groups)lines.push('| '+[r.name,[r.A,r.B].map(p=>p.ok+'/'+p.attempts).join(' → '),pair(r,'wall'),pair(r,'wall','max'),
  pair(r,'wall','spread'),pair(r,'compiler'),pair(r,'atomic'),pair(r,'sync'),pair(r,'peakMiB','max')].join(' | ')+' |');
write('compiler-timings.md',lines.join('\n')+'\n');
