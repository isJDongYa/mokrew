import assert from 'node:assert/strict';
import {readFileSync as file,writeFileSync as write} from 'node:fs';
import {join} from 'node:path';
import {engine,read,sha,compile,save,out,sample} from './pdf-core-runtime.mjs';
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const build=sha(file('dist/tree/tree-lock.json'));
const reports=[];
for(const field of ['Amount','Approved','rotate']){
  const folder=join(process.argv[4],'sourceRevision-'+field,'files');
  const {name,steps,original,build:expected}=JSON.parse(file(join(folder,'session.json')));
  const bytes=file(join(folder,name));
  assert.equal(build,expected);
  assert.equal(sha(sample(name)),original);
  assert.equal(steps.at(-1).step,'verified');
  assert.equal(steps.at(-1).output,sha(bytes));
  const events=Object.fromEntries(steps.map(v=>[v.step,v]));
  const a=field==='Amount'?'417':field==='Approved'?'Off':'ROTATED 27';
  const b=field==='Amount'?'842':field==='Approved'?'Yes':'ROTATED 327';
  for(const phase of ['original','ui-undo','agent-undo','disk-control','undo-before-agent'])assert.equal(events[phase].value,a);
  for(const phase of ['ui-live','agent-live','ui-redo','agent-redo','reopen'])assert.equal(events[phase].value,b);
  const doc=open(name,bytes);
  const report={field,name,original,saved:sha(bytes)};
  try{
    const fields=ast=>Object.fromEntries(read(ast,{scope:'fields'}).items.map(x=>[x.name,x]));
    if(field==='rotate'){
      const run=ast=>read(ast,{scope:'text',page:1,lastPage:1}).items.find(v=>v.text.startsWith('ROTATED'));
      const control=events.original.detail.target;
      const current=run(doc.ast());
      for(const key of ['style','transform','fontSize','fontName','x','y'])assert.deepEqual(current[key],control[key]);
      assert.equal(current.text,b);
      assert.equal(current.sourceCodes[8].hex,'33');
      report.before=control;report.after=current;
      doc.apply({kind:'pdf.replaceText',pageNumber:1,target:current.editTarget,text:'ROTATED 427'});
      assert.equal(run(doc.ast()).text,'ROTATED 427');
      doc.undo();assert.equal(run(doc.ast()).text,b);
      doc.redo();assert.equal(run(doc.ast()).text,'ROTATED 427');
    }else{
      const active=fields(doc.ast());
      report.after=active;
      assert.equal(active[field].value,b);
      assert.equal(active.Amount.defaultValue,'417');
      if(field==='Amount'){
        doc.apply({operation:'resetForm',fieldNames:['Amount']});
        const value=()=>fields(doc.ast()).Amount.value;
        assert.equal(value(),'417');
        doc.undo();assert.equal(value(),'842');
        doc.redo();assert.equal(value(),'417');
        const reset=compile(doc.ast());
        write(join(out,'reset.pdf'),reset);
        report.reset=sha(reset);
        const cold=open(name,file(join(out,'reset.pdf')));
        try{
          const again=fields(cold.ast());
          assert.equal(again.Amount.value,'417');assert.equal(again.Amount.defaultValue,'417');
          assert.equal(again.Approved.value,'Off');
        }finally{cold.close()}
      }else{
        const value=()=>fields(doc.ast()).Amount.value;
        doc.apply({operation:'setFormFieldValue',fieldName:'Amount',value:'418'});
        assert.equal(value(),'418');doc.undo();assert.equal(value(),'417');doc.redo();assert.equal(value(),'418');
        assert.equal(fields(doc.ast()).Approved.value,'Yes');
      }
    }
  }finally{doc.close()}
  reports.push(report);
}
save('revisions',{build,reports});
