import assert from 'node:assert/strict';
import test from 'node:test';
import {execFileSync} from 'node:child_process';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {targets,source} from './pdf-core-shaping-inputs.mjs';
import {engine,sample,save,sha,read} from './pdf-core-runtime.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const tree=readFileSync('dist/tree/tree-lock.sha256','utf8').trim();
const native=process.env.MOKREW_PDF_SHAPING_NATIVE;
const desktop=process.env.MOKREW_PDF_SHAPING_DESKTOP;
test('PDF-K-098 new process reopen, independent extraction, positions, glyph IDs and painted masks',()=>{
  const original=sample(source);
  const jobs=[];
  const add=(dir,name,t,text)=>{
    const file=join(dir,name+'.pdf');
    const bytes=readFileSync(file);
    assert.ok(bytes.subarray(0,original.length).equals(original));
    const doc=open(file,bytes);
    const items=read(doc.ast(),{scope:'text',page:1,glyphDetails:true}).items;
    assert.deepEqual(items.map(i=>i.text),[text,'Unchanged footer']);
    assert.ok(items[0].shaped);
    assert.deepEqual(items[0].actions,['replaceTextWithFont']);
    jobs.push({file,case:t,text,font:join(process.env.MOKREW_PDF_SHAPING_FONTS,t.family,'400Regular',t.file)});
  };
  assert.equal(JSON.parse(readFileSync(join(native,'run.json'))).build,tree);
  assert.equal(readFileSync(join(desktop,'build.sha256'),'utf8').trim(),tree);
  assert.equal(readFileSync(join(desktop,'exit-status.txt'),'utf8').trim(),'pdfCoreShaping 0');
  assert.deepEqual(JSON.parse(readFileSync(join(native,'agent.json'))).subprocesses,[]);
  for(const t of targets){
    add(native,t.key,t,t.text);
    add(native,t.key+'-again',t,t.again);
    add(desktop,t.key,t,t.text);
  }
  add(native,'agent',targets.at(-1),targets.at(-1).text);
  const run=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['scripts/check-pdf-core-shaped-files.py'],
    {input:JSON.stringify(jobs),encoding:'utf8'}));
  assert.equal(run.records.length,10);
  for(const [i,row] of run.records.entries()){
    row.origin=jobs[i].file.startsWith(desktop)?'desktop':'native';
    assert.equal(sha(readFileSync(jobs[i].file)),row.sha);
  }
  save('independent',{...run,tree,original:sha(original)});
});
