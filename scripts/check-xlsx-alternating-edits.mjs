import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync, writeFileSync} from 'node:fs';
import {join, resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

// B02: never simulate a External save. The caller supplies each returned workbook.
//   prepare W001.xlsx DIR
//   resume DIR      after editing wa, bi and bf in the target application (save as NAME-external.xlsx)
//   verify DIR      after editing ai and af in the target application (same convention)
// A final edit/undo in the target application of bii/bif/bfi/bff is observed separately.
const [action,input,output]=process.argv.slice(2);
const dir=action==='prepare'?output:input;
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
const sha=b=>createHash('sha256').update(b).digest('hex');
const file=name=>join(dir,name+'.xlsx');
const load=name=>readFileSync(file(name));
const report=[];
const data=[[90,80,80,60,310],[105,80,80,60,325],[105,75,80,60,320],[105,75,85,60,325]];
const opts={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const refs=['B2','B3','B4','B5','C15'];
const cell=(s,sheetId,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
function snapshot(s) {
  return [...s.ast().worksheets.values()].map(ws=>[ws.name,ws.cells.map(c=>{
    const x=cell(s,ws.id,c.reference);
    return [x.reference,x.valueKind,x.value,x.formula?.text??null,x.formattedValue,x.styleIndex??0];
  })]);
}
const source=action==='prepare'?readFileSync(input):load('wa');
assert.equal(sha(source),'e0955ee5cc1c576b49178a8c1887b5ff7be625c5b17c992e2546a341e3ae6aaf');
const baseline=open('W001.xlsx',source,opts);
const initial=snapshot(baseline);
const id=baseline.ast().workbook.sheets[0].id;
baseline.close();
assert.deepEqual(initial.map(s=>s[0]),['Cases','Zinc','Alpha']);
function verify(s,step) {
  const expected=structuredClone(initial);
  for(const row of expected[0][1]){
    const idx=refs.indexOf(row[0]);
    if(idx!==-1){row[2]=data[step][idx];row[4]=String(row[2]);}
  }
  assert.deepEqual(snapshot(s),expected);
  const cells=refs.map(r=>cell(s,id,r));
  assert.deepEqual(cells.map(c=>c.value),data[step]);
  assert.equal(cells[4].formula.text,'SUM(B2:B5)');
  return {values:cells.map(c=>c.value),formula:cells[4].formula.text,source:cells[4].resultSource,
    sheets:expected.length,cells:expected.flatMap(s=>s[1]).length,contentHash:sha(JSON.stringify(expected))};
}
const write=(name,bytes)=>writeFileSync(file(name),bytes,{flag:'wx'});
function change(s,ref,value){s.apply({kind:'sheet.setCell',sheet:id,cell:ref,value});}
function handoff(from,step,targets,emit) {
  const bytes=load(from), s=open(from+'.xlsx',bytes,opts);
  try {
    const before=verify(s,step);
    const rec={from,input:sha(bytes),before};
    report.push(rec);
    if(step===3){
      change(s,'B4',86); assert.equal(cell(s,id,'C15').value,326);
      s.undo();verify(s,3);rec.undo=true;
      return;
    }
    change(s,refs[step],data[step+1][step]);
    const after=verify(s,step+1);
    assert.equal(after.source,'calculated');
    s.undo();verify(s,step);s.redo();verify(s,step+1);
    rec.undo=rec.redo=true;
    rec.after=after;
    rec.outputs={};
    for(const [mode,name] of Object.entries(targets)){
      const {bytes:result,report:r}=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(r.unplanned,[]);
      const t=open(name+'.xlsx',result,opts);
      try{
        const reopened=verify(t,step+1);
        if(emit)write(name,result);
        else {
          assert.deepEqual(snapshotFromDisk(name,step+1),reopened);
          assert.equal(sha(load(name)),sha(result),name+' was not produced by this revision and mode');
        }
        rec.outputs[mode]={name,sha256:sha(load(name)),reopened};
      }finally{t.close();}
    }
  }finally{s.close();}
}
function snapshotFromDisk(name,step){
  const s=open(name+'.xlsx',load(name),opts);
  try{return verify(s,step);}finally{s.close();}
}
assert.ok(['prepare','resume','verify'].includes(action));
if(action==='prepare')write('wa',source);
handoff('wa',0,{incremental:'bi',full:'bf'},action==='prepare');
if(action!=='prepare'){
  handoff('wa-external',1,{incremental:'ai',full:'af'},action==='resume');
  for(const route of ['i','f']){
    handoff('b'+route+'-external',2,{incremental:'b'+route+'i',full:'b'+route+'f'},action==='resume');
    if(action==='verify')handoff('a'+route+'-external',3);
  }
}
console.log(JSON.stringify(report,null,2));
