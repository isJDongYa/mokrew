// Second-round verifier. Validate measured results before deriving the
// coverage index. Never regenerate an expected workbook or review here.
import {createHash} from 'node:crypto';
import {existsSync,readFileSync,writeFileSync} from 'node:fs';
import assert from 'node:assert/strict';
import {join,resolve} from 'node:path';
import {execFileSync} from 'node:child_process';
import {checkMatrix,checkTrace,legacyNames,localFunctions,modes,sha} from './xlsx-regression-contract.mjs';
import {negativeControls} from './xlsx-interop-gate.mjs';
import {xlsxCommands} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/ast/contract.js';
import {xlsxFunctionInventory as inventory} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js';

// Validate declarations independently of the evidence directory. A source
// trace for the transaction envelope is not a second edit implementation.
function readSourceContract(){
  const [header,...lines]=readFileSync(new URL('xlsx-source-contract.tsv',import.meta.url),'utf8').replace(/\r?\n$/u,'').split(/\r?\n/u);
  assert.equal(header,'command\troutes\towner\tselector\tpreservation\treason\treplay');
  const contract=new Map();
  for(const line of lines){
    const [kind,...fields]=line.split('\t');
    assert.ok(kind&&fields.length===6&&fields.every(field=>field.trim()),'Incomplete source contract '+kind);
    assert.ok(!contract.has(kind),'Duplicate source contract '+kind);
    for(const replay of fields[5].split(',')){
      const file=replay==='checklists.log'?'check-document-checklists.mjs':
        replay.endsWith('.log')?'check-xlsx-'+replay.slice(0,-4)+'.mjs':replay;
      assert.match(file,/^check-(?:document-checklists|xlsx-[a-z-]+)\.mjs$/u,kind);
      assert.ok(existsSync(new URL(file,import.meta.url)),'Unknown source replay '+kind+' '+file);
    }
    contract.set(kind,fields);
  }
  assert.deepEqual(xlsxCommands.find(c=>c.kind==='document.batch')?.routes,['source','transaction']);
  const expected=xlsxCommands.filter(c=>c.kind!=='document.batch'&&c.routes.includes('source'));
  assert.deepEqual([...contract.keys()].sort(),expected.map(c=>c.kind).sort(),'Source contract differs from registered commands');
  assert.equal(contract.size,147);
  for(const {kind,routes} of expected){
    assert.equal(contract.get(kind)[0],routes.join(','),kind);
    assert.ok(['source','domain,source'].includes(routes.join(',')),kind);
  }
  assert.equal(expected.filter(c=>c.routes.includes('domain')).length,10);
  return contract;
}
const currentContract=readSourceContract();
if(process.argv[2]==='--check-source-contract'){
  assert.equal(process.argv.length,3,'Contract-only mode cannot review, index or certify a run');
  console.log('Declarations only. Registered commands',xlsxCommands.length,'source and mixed',currentContract.size);
  process.exit(0);
}
if(!process.argv[2])throw Error('Provide a local evidence directory');
const dir=resolve(process.argv[2]);
const release=process.argv.includes('--release');
const indexOnly=process.argv.includes('--index');
const docs=process.argv.includes('--check-docs');
assert.ok(!indexOnly||(!release&&!docs),'review mode is read-only');
const legacy=!existsSync(join(dir,'回归版本.json'));
assert.ok(!legacy||(!release&&!indexOnly),'Historical evidence cannot certify a current release. Collect a fresh matrix.');
if(indexOnly)for(const file of ['验收摘要.json','证据摘要.tsv','release-review.json']){
  assert.ok(!existsSync(join(dir,file)),'Refusing to change a sealed run');
}
const read=path=>readFileSync(join(dir,path),'utf8');
const lines=path=>read(path).trimEnd().split(/\r?\n/u);
const table=path=>lines(path).slice(1).map(line=>line.split('\t'));
const json=path=>JSON.parse(read(path));
const hash=path=>createHash('sha256').update(readFileSync(join(dir,path))).digest('hex');
const local=localFunctions(inventory);
if(legacy){
  // Do not infer a historical profile from a row count, a missing function or a flag.
  // Only the original K2 snapshot can use the old catalog.
  assert.equal(hash('证据摘要.tsv'),'90fda1a99b2012d38a3b859d60d683037ecdd753b26271c734865ca5286c6b07','unrecognized K2 archive');
  const prefix='验收/2026-12-13-第二轮/';
  for(const [name,digest] of table('证据摘要.tsv')){
    const path=name.startsWith(prefix)?name.slice(prefix.length):join('../..',name);
    assert.equal(hash(path),digest,name);
  }
}else{
  assert.deepEqual(json('回归版本.json'),{version:3,fixture:true,input:hash('Mokrew-Core2.xlsx'),
    matrix:hash('参数矩阵.json'),catalog:sha(JSON.stringify(inventory)),local:local.length,modes,rows:local.length*modes.length});
}
console.log(legacy?'Historical K2 snapshot only':'Current regression',legacy?legacyNames.length:local.length);
for(const [area,count] of [['回归',87],['轨迹',87],['入口',44],['编译',39]]){
  const runs=table(area+'/结果.tsv');
  assert.ok(runs.length>=count,area);
  assert.equal(new Set(runs.map(r=>r[0])).size,runs.length,area+' duplicate script');
  assert.equal(new Set(runs.map(r=>r[1])).size,runs.length,area+' duplicate log');
  for(const [cmd,log,status,passed,,digest] of runs){
    assert.match(cmd,/^scripts\/check-(?:document-checklists|xlsx-[a-z-]+)\.mjs$/u);
    assert.equal(log,cmd==='scripts/check-document-checklists.mjs'?'checklists.log':cmd.slice('scripts/check-xlsx-'.length,-4)+'.log',cmd);
    assert.equal(status,'0',area+cmd);
    const path=area+'/'+log;
    assert.equal(digest,hash(path),path);
    const text=read(path);
    if(['layer-dependencies.log','extension-elements.log'].includes(log)){
      assert.match(text,/passed|occurrences restored/u,path);
    }else{
      assert.ok(Number(passed)>0&&Number(text.match(/^(?:ℹ |# )pass (\d+)$/mu)?.[1])===Number(passed),path);
      for(const k of ['fail','skipped','todo','cancelled'])assert.ok(text.includes('ℹ '+k+' 0')||text.includes('# '+k+' 0'),path+' '+k);
    }
  }
  console.log(area,runs.length,runs.reduce((n,r)=>n+Number(r[3]||0),0));
}
assert.match(read('second.log'),/ℹ fail 0/u);
assert.ok(Number(read('second.log').match(/ℹ pass (\d+)/u)?.[1])>=20);
const trace=[...lines('transactions.tsv'),...lines('专项轨迹.tsv')].map(line=>line.split('\t'));
const observed=checkTrace(trace,inventory,legacy);
const compiled=lines('编译对照.jsonl').map(JSON.parse);
assert.ok(compiled.length>=231);
for(const row of compiled){
  assert.deepEqual(row.unplanned,[],row.kinds.join(','));
  assert.ok(row.ast&&row.ast===row.incremental&&row.ast===row.full,row.kinds.join(','));
}
const actors=lines('三入口对照.jsonl').map(JSON.parse);
assert.ok(actors.length>=211);
for(const row of actors){
  assert.ok(row.passed&&row.session.hash,row.kinds.join(','));
  assert.deepEqual(row.session,row.agent);
  assert.deepEqual(row.session,row.human);
  assert.equal(row.branches.permission,'denied');
  assert.equal(row.branches.invalid,'rejected');
  assert.equal(row.branches.stale,'rejected');
  for(const actor of ['agent','human']){
    const branch=row.branches[actor];
    assert.equal(branch.history,actor==='agent'?'human':'agent');
    assert.equal(branch.invalid,'XLSX_UNSUPPORTED_PROTOCOL');
    assert.equal(branch.stale,'XLSX_STALE_REVISION');
    assert.equal(branch.reuse,'XLSX_REQUEST_REUSED');
    assert.equal(branch.retry,'one-edit');
    assert.ok(branch.permission);
  }
}
const index=[['命令','路径','读取策略','语义归属','读取出口','变更影响','保留理由','逆操作','实参分支','拒绝','无变化','三入口行','双编译行','测试文件']];
// The hash-verified K2 archive predates 22 commands, the source routes for
// moveSheet and setProperties and the current pivot read policies. Still reconstruct every
// archived route from traces and check the entire index against its digest.
const archived=legacy?new Map(table('命令路径与覆盖.tsv').map(([kind,route,policy])=>[kind,{route,policy}])):null;
const commands=legacy?xlsxCommands.filter(c=>archived.has(c.kind)):xlsxCommands;
const contract=legacy?new Map([...currentContract].filter(([kind])=>archived.get(kind)?.route.split(',').includes('source'))):currentContract;
if(legacy){
  assert.equal(archived.size,157);
  assert.equal(commands.length,archived.size);
  assert.equal(contract.size,123);
}
const sources=new Set();
const replay=(items,name)=>items.flatMap((r,i)=>r.kinds.includes(name)?[i+1]:[]).join(',');
for(const c of commands){
  const rows=trace.filter(r=>r[1]===c.kind);
  const paths=[...new Set(rows.filter(r=>r[3]==='change'&&['domain','source'].includes(r[2])).map(r=>r[2]))].sort();
  if(c.kind==='document.batch')paths.push('transaction');
  if(!c.headless&&rows.some(r=>r[2]==='service'))paths.push('service');
  assert.ok(paths.length,c.kind);
  assert.equal(paths.join(','),legacy?archived.get(c.kind).route:c.routes.join(','),c.kind);
  if(paths.includes('source')&&c.kind!=='document.batch'){
    sources.add(c.kind);
    assert.equal(contract.get(c.kind)?.[0],paths.join(','),c.kind);
  }
  const entry=replay(actors,c.kind),output=replay(compiled,c.kind);
  if(c.headless)assert.ok(output,c.kind);
  if(c.headless&&c.agent)assert.ok(entry,c.kind);
  const [_,owner,selector,impact,reason]=contract.get(c.kind)??[];
  const count=tag=>rows.filter(r=>r[3]===tag).reduce((sum,r)=>sum+Number(r[4]),0);
  index.push([c.kind,paths.join(','),legacy?archived.get(c.kind).policy:c.readPolicy,owner??'AST',selector??'changes',impact??'nodes / parts / references',
    reason??'领域节点或事务入口','同一事务前后快照',
    [...new Set(rows.filter(r=>r[2].startsWith('branch-')).map(r=>r[3]))].join(' | ')||'未采集独立参数分支',
    count('reject'),count('noop'),entry,output,[...new Set(rows.map(r=>r[0]))].join(',')]);
}
assert.deepEqual([...sources].sort(),[...contract.keys()].sort());
for(const row of trace)if(row[2]==='source'&&row[3]==='change')
  assert.ok(commands.some(c=>c.kind===row[1]),'Unregistered source handler '+row[1]);
console.log('commands',commands.length,'source and mixed',sources.size,'compiled',compiled.length,'replays',actors.length);
const matrix=json('参数矩阵.json');
checkMatrix(matrix,local,{legacy});
const ref=json('本轮对照.json');
assert.equal(ref.input,hash('Mokrew-Core2.xlsx'));
assert.equal(ref.native,hash('External-Core2.xlsx'));
assert.equal(ref.matrix,hash('输入矩阵.json'));
assert.notEqual(ref.native,ref.input);
assert.equal(ref.rows.length,656);
assert.equal(ref.exhaustiveInput,hash('477函数/Mokrew-函数输入.xlsx'));
assert.equal(ref.exhaustiveNative,hash('477函数/External-函数复算.xlsx'));
assert.deepEqual(ref.fullCatalog.map(x=>x.name).sort(),legacyNames,'External sample names');
assert.equal(json('名称样本/索引.json').length,46);
for(const item of json('名称样本/索引.json'))assert.equal(hash('名称样本/'+item.name+'.xlsx'),item.sha256);
const scenarios=json('性能/场景.json');
assert.equal(scenarios.length,10);
assert.equal(scenarios.filter(row=>row.ok).length,9);
assert.ok(scenarios.at(-1).rejected);
for(const stem of ['Mokrew','External'])assert.deepEqual(json(stem+'-AST.json').drift,[]);
const native=table('477函数/WPS函数逐格.tsv');
assert.deepEqual(native.map(r=>r[0]),legacyNames);
assert.notEqual(hash('477函数/Mokrew-函数输入.xlsx'),hash('477函数/External-函数复算.xlsx'));
const delta=json('477函数/函数复算.json').delta;
assert.deepEqual(native.filter(r=>r[6]==='否').map(r=>r[0]),delta.map(r=>r[0]));
console.log('calls',matrix.length,'non-error names in corpus',observed,'native',native.length,'different',delta.length,'negative controls',negativeControls(ref));
assert.equal(lines('独立验包.log').filter(s=>s.includes(' rejected ')).length,10);
for(const n of [10000,100000,1000000]){
  const bench=json('性能/sum-'+n+'.json');
  assert.equal(bench.steps.length,26);
  assert.ok(bench.steps.slice(1).every(step=>step.scanned<=512&&step.reused>0));
}
assert.ok(json('性能/混合.json').data.every(op=>op.pagedCells===1_000_000));
assert.equal(json('性能/会话.json').rss.at(-1).i,10000);
for(const profile of ['S7','S7text','S7grid']){
  const runs=[1,2,3].map(n=>json('性能/'+profile+'-'+n+'.json'));
  assert.ok(runs.every(x=>x.ok&&x.compile>0&&x.reopen>0&&x.sha256===runs[0].sha256));
}
for(const profile of ['S1','S2','S3a','S4a','S8'])assert.ok(json('分层/tiers-'+profile+'.json').ok);
for(const [file,count] of [['second.log',32],['复合回归.log',14],['权限与跨簿.log',12],['跨簿.log',3],['保存恢复矩阵.log',18],['新目录/样本.log',14]]){
  const text=read(file);
  assert.ok(Number(text.match(/ℹ pass (\d+)/u)?.[1])>=count,file);
  assert.match(text,/ℹ fail 0/u,file);
  assert.match(text,/ℹ skipped 0/u,file);
}
assert.match(read('缩减.log'),/reduced 5 to 2 steps and replayed in a separate process/u);
assert.match(read('新目录.log'),/independent checkout passed/u);
assert.match(read('图表核查.log'),/\nOK\n/u);
const chart=json('图表各阶段.json');
for(const key of ['charts','axes','drawings','relations','names','hidden','themes'])
  assert.deepEqual(chart['External'][key],chart['重开'][key]);
assert.equal(chart['隐藏列'].M1,'9');
assert.equal(chart.External.M1,'17');
assert.equal(chart['重开'].M2,'29');
assert.notEqual(hash('图表-External.xlsx'),hash('图表-隐藏列.xlsx'));
const cross=json('性能/混合.json').data.filter(r=>r.dependency!==undefined);
assert.deepEqual(cross.map(r=>r.dependency),[54,93,54]);
assert.ok(cross.every(r=>r.metrics.indexedCells<=2));
const large=table('性能/大文件对照.tsv');
assert.equal(large.length,3);
assert.ok(large.every(r=>Number(r[5])<=Number(r[4])&&Number(r[7])<=Number(r[6])));
assert.notEqual(hash('External-数组与文本.xlsx'),hash('数组与文本-输入.xlsx'));
assert.equal(table('数组与文本-逐格.tsv').length,60);
assert.ok(json('数值结果.json').length>=198);
assert.match(read('独立数值.log'),/198 failed 0/u);
const routes=[...contract].filter(([,row])=>row[0]==='domain,source').map(([kind])=>kind).sort();
assert.equal(routes.length,legacy?8:10);
assert.ok(routes.includes('sheet.sortRange'));
const samples=new Map();
for(const path of ['domain','source']){
  const results=lines('双路径-'+path+'.log').map(JSON.parse);
  const runs=lines('复跑-'+path+'.jsonl').map(JSON.parse);
  assert.equal(runs.length,routes.length);
  assert.deepEqual(results.map(r=>r.kind).sort(),routes);
  assert.deepEqual(runs.flatMap(r=>r.kinds).sort(),routes);
  for(const r of results){
    assert.equal(r.path,path);
    assert.deepEqual(r.state,r.after);
    if(samples.has(r.kind))assert.deepEqual(r.state,samples.get(r.kind));
    else samples.set(r.kind,r.state);
  }
  for(const r of runs){
    assert.ok(r.passed);
    assert.deepEqual(r.session,r.agent);
    assert.deepEqual(r.session,r.human);
    assert.equal(r.branches.human.history,'agent');
    assert.equal(r.branches.agent.history,'human');
  }
}
const branches=trace.filter(r=>r[2].startsWith('branch-'));
assert.ok(branches.some(r=>r[1]==='sheet.updateChartSeries'&&r[3].includes('remove=true')));
assert.match(read('权限与跨簿.log'),/copy between two open workbooks validates both revisions/u);
const coverage=[['命令','执行路径','参数等价类','拒绝字段','只读字段拒绝','不支持的特性拒绝','成功次数','样本脚本']];
for(const [script,name,path,probe,count] of branches){
  const [shape,field]=probe.split('~');
  assert.ok(field&&shape&&Number(count)>0,probe);
  coverage.push([name,path.slice(7),shape,field,'sourceEntries','missing-feature',count,script]);
}
coverage.push(['workbook.copyWorksheetFrom','service','sourceId,sourceRevision,sheetId','sourceRevision / 目标版本 / 撤权 / 关闭','服务边界','服务边界',1,'check-xlsx-ast-concurrency.mjs']);
for(const row of index.slice(1)){
  const matches=coverage.slice(1).filter(r=>r[0]===row[0]);
  assert.ok(matches.length,row[0]+' has no successful argument case');
  if(row[0]==='workbook.copyWorksheetFrom')row[8]=matches[0][2];
}
console.log('argument and boundary samples',coverage.length-1,'dual routes',routes.length,'cross-sheet',cross.length);
const writeIndex=(file,rows)=>{
  const content=rows.map(row=>row.join('\t')).join('\n')+'\n';
  if(process.argv.includes('--index'))writeFileSync(join(dir,file),content);
  else assert.equal(hash(file),createHash('sha256').update(content).digest('hex'),file);
};
writeIndex('命令路径与覆盖.tsv',index);
writeIndex('参数分支与边界.tsv',coverage);
if(!legacy){
  execFileSync('python3',['scripts/check-xlsx-witnesses.py',dir],{stdio:'inherit'});
}
if((release||docs)&&!legacy){
  execFileSync('python3',['scripts/verify-xlsx-acceptance.py',dir,...(release?['--release']:[])],{stdio:'inherit'});
}
if(legacy&&docs){
  const checklist=table('逐项验收.tsv');
  const tracker=table('../../XLSX_第二轮跟踪.tsv');
  const boxes=[...read('../../XLSX_核心引擎第二轮差距与实现清单.md').matchAll(/^- \[([x ])\] \*\*(XLSX-K2-\d+) · (P\d) · (.+)\*\*$/gmu)];
  assert.equal(checklist.length,64);
  assert.equal(tracker.length,64);
  assert.equal(boxes.length,64);
  for(const [i,row] of checklist.entries()){
    const [key,level,status,title,detail,files,limits,owner,source]=row;
    const line=tracker[i];
    assert.equal(key,'XLSX-K2-'+String(i+1).padStart(3,'0'));
    assert.ok(['通过','部分通过'].includes(status));
    assert.ok(detail&&owner&&source&&limits&&files);
    assert.deepEqual(boxes[i].slice(1),[status==='通过'?'x':' ',key,level,title]);
    assert.deepEqual([line[0],line[1],line[4],line[5],line[12],line[14]],[key,level,title,status,source,limits]);
    assert.deepEqual(files.split(';').map(name=>resolve(dir,name)),line[13].split('；').map(name=>resolve(dir,'../..',name)));
    for(const file of files.split(';'))assert.ok(readFileSync(join(dir,file)).length,key+' '+file);
  }
}
console.log('Verified measured results. Release approval is a separate check.');
