import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {join} from 'node:path';
import {sample,sha,parse,read,engine,out,save} from './pdf-core-runtime.mjs';
import {environmentBonds,raster} from './pdf-core-raster.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const cohort=JSON.parse(readFileSync(new URL('pdf-core-baseline.json',import.meta.url)));
// Physical page 1. Baselines are in the PDF user coordinate system, before
// cropping and rotation. Order is semantic, not the stream's draw order.
const labels={
  '09':[58,694,26,'Helvetica-Bold',['Foreword','System commissioning and change log','Native identity marker P1 / Commissioning record']],
  '35':[32,210,19,'Times-Roman',['FIELD CALIBRATION','Instrument zero verified / Canal team 35','Blue layer must cover red where they overlap.']],
  '36':[34,224,20,'Helvetica',['Harbor syntax reference']],
  '50':[36,234,14,'Helvetica',['A. Portrait crop witness','UPPER RED TIDE LOWER']],
  '57':[45,330,15,'Helvetica',['East canal dock photo register']],
  '67':[46,370,24,'Helvetica',['Harbor shipment','1.','Inspect arrival manifest','2.','Weigh verified cargo','Batch','Recorded mass']],
  '84':[50,442,11,'Helvetica',['Harbor manifest','Vessel','Crates','Code','Gannet','24','0042','37.5','=2+3']],
  '88':[44,443,17,'Helvetica-Bold',['Harbor operations','Gate 2 stays closed until the','second watch arrives.','Departure','Proceed at slack tide.','Maritime clearance granted.']],
};
const grids=[
  [['Harbor manifest',null,null],['Vessel','Crates','Code'],['Gannet','24','0042'],[null,'37.5','=2+3']],
  [['Vessel','Depth','Tide'],['Skua','5.25','High'],['Tern','-3','Low']],
];
test('PDF-K-223 annotations, evidence from independent readers and unresolved differences under the original thresholds',async()=>{
  const evidence=[];
  for(const task of cohort.sampled){
    const {name,fromText,toText}=task;
    const code=name.slice(4,6);
    const [x,y,size,font,sequence]=labels[code];
    const bytes=sample(name);
    assert.equal(sha(bytes),cohort.cases.find(s=>s.name===name).sha256);
    const session=open(name,bytes,{environmentBonds});
    const a=session.ast();
    const query=(a,scope)=>read(a,{scope,page:1,limit:100,...(scope==='text'?{fontDiagnostics:true}:{})},{environmentBonds}).items;
    const items=query(a,'text');
    const target=items.find(i=>i.text===fromText);
    const {requested,matched,match,sha256,unmapped,unresolved}=target.fontDiagnostics;
    const expected=code==='35'?[y-8,342-x]:code==='50'?[x-20,y-20]:[x,y];
    assert.deepEqual([target.x,target.y,target.fontSize,target.fontName],[...expected,size,font]);
    assert.deepEqual(items.slice(0,sequence.length).map(i=>i.text),sequence);
    const row={code,name,fromText,toText,x,y,size,font,sequence,display:expected,
      fontEvidence:{requested,matched,match,sha256,unmapped,unresolved},
      immutable:'all other pages and page 1 outside the old/new text union plus 3 pt'};
    if(code==='84'){
      const cells=query(a,'tables');
      assert.equal(cells.length,18);
      for(const [g,kind] of ['structure','ruled'].entries()){
        const group=cells.filter(c=>c.evidence===kind);
        for(const [i,values] of grids[g].entries())for(const [j,text] of values.entries()){
          const c=group.find(c=>c.rowIndex===i+1&&c.columnIndex===j+1);
          assert.equal(c?.text??null,text);
          if(c)assert.deepEqual([c.rowSpan,c.columnSpan],[text==='Gannet'?2:1,text==='Harbor manifest'?3:1]);
        }
      }
      row.grids=grids;
    }
    const filename=join(out,name.slice(0,-4));
    writeFileSync(filename+'.png',await raster(name,a,1,2));
    const command={operation:'replaceText',pageNumber:1,target:target.editTarget,text:toText};
    session.apply(command);session.undo();assert.equal(session.ast(),a);session.redo();
    const output=Buffer.from(session.save());session.close();
    writeFileSync(filename+'.pdf',output);
    const b=parse(readFileSync(filename+'.pdf'),{environmentBonds});
    assert.deepEqual(query(b,'text').map(t=>t.text),items.map(t=>t.text===fromText?toText:t.text));
    assert.deepEqual(output.subarray(0,bytes.length),bytes);
    evidence.push({...row,before:sha(bytes),after:sha(output)});
  }
  save('annotation',evidence);
  const python=process.env.MOKREW_PDF_VERIFY_PYTHON??'python3';
  for(const tool of ['check-pdf-core-oracle.py','pdf-core-adjudicate.py'])
    execFileSync(python,[fileURLToPath(new URL(tool,import.meta.url)),process.argv[2],out],{stdio:'inherit'});
  const report=JSON.parse(readFileSync(join(out,'review.json')));
  assert.equal(report.length,8);
  console.log('Measured independent review',report.map(({code,render,syntax})=>[code,render,syntax]));
});
