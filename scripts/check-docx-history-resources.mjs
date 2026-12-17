// Resource lifetime in real chart, media and embedded-font branches (TX-09).
import assert from 'node:assert/strict';
import { readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { createHash } from 'node:crypto';
import { crc32 } from 'node:zlib';
import { unzipSync } from 'fflate';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { readChartWorkbookValues } from '../dist/tree/node_modules/@mokrew/document/dist/drawing/chartWorkbook.js';

const samples=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const out=resolve(process.argv[3]??'dist/test-results/docx-history-resources');
mkdirSync(out,{recursive:true});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const name='docx-14-embedded-font-and-paragraph-flow.docx',donor='docx-23-valve-marker-pictures.docx';
const source=readFileSync(join(samples,name)),media=readFileSync(join(samples,donor));
const original=Buffer.from(unzipSync(media)['word/media/image1.png']);
const int=n=>{const b=Buffer.alloc(4);b.writeUInt32BE(n);return b};
function picture(n){
  const chunk=Buffer.concat([Buffer.from('tEXtVersion\0'),Buffer.alloc(16*1024,65+n)]);
  return Buffer.concat([original.subarray(0,-12),int(chunk.length-4),chunk,int(crc32(chunk)),original.subarray(-12)]);
}
const images=Array.from({length:10},(_,n)=>picture(n));
const initial=open(name,source);
const file=n=>'round-'+n+'.png';
const mediaArgs=n=>({fileName:file(n),mimeType:'image/png',base64:images[n].toString('base64')});
initial.apply({kind:'word.insertImage',paragraphId:initial.ast().word.blocks[1].id,offset:0,width:54,height:36,...mediaArgs(0)});
const values=n=>[10+n,20+n,30+n];
initial.apply({kind:'word.insertChart',title:'Gauge history',chartType:'pie',series:[
  {name:'Total',categories:['Intake','Check','Return'],values:values(0)},
]});
const prepared=initial.save();
initial.close();
const seed=open(name,prepared);
const target=s=>s.ast().word.blocks.find(b=>b.text==='Gauge verification');
const drawings=s=>s.ast().word.blocks.flatMap(b=>(b.runs??[]).map(r=>r.image).filter(Boolean));
const chart=s=>drawings(s).find(r=>r.chart);
const image=s=>drawings(s).find(r=>!r.chart&&r.resourceId);
const font=s=>s.ast().word.fonts.find(f=>f.embeddings.length===4);
const series=s=>chart(s).chart.plots[0].series[0];
const workbook=chart(seed).chart.workbook.partPath;
const fontName=font(seed).name,photoId=image(seed).drawingId,chartId=chart(seed).drawingId;
const sizes=images[0].length;
const fontMap=s=>font(s).embeddings.map(entry=>{
  const bytes=s.readPreviewResource(entry.resourceId).bytes;
  return {id:entry.resourceId,style:entry.style,raw:sha(s.readPart(entry.partPath)),decoded:sha(bytes)};
});
const fonts=fontMap(seed);
assert.equal(new Set(fonts.map(f=>f.decoded)).size,4);
const report={build:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),source:sha(source),donor:sha(media),prepared:sha(prepared),
  fontName,fonts,workbook,imageBytes:sizes,operations:[]};
writeFileSync(join(out,'input.docx'),prepared);
seed.close();
const change=(s,n)=>({kind:'document.batch',commands:[
  {kind:'word.replaceImage',drawingId:photoId,...mediaArgs(n)},
  {kind:'word.updateChart',drawingId:chartId,embeddedSeries:{plotIndex:0,seriesIndex:0,values:values(n)}},
  {kind:'word.setRunFormat',paragraphId:target(s).id,startOffset:0,endOffset:5,
    format:{asciiFont:fontName,bold:!!(n&1),italic:!!(n&2)}},
]});
function inspect(s,n,pack=false){
  const item=image(s),path=item.resourceId;
  assert.equal(item.drawingId,photoId);
  assert.equal(chart(s).drawingId,chartId);
  assert.ok(path.endsWith('/'+file(n)));
  assert.deepEqual(Buffer.from(s.readPreviewResource(path).bytes),images[n]);
  assert.deepEqual(fontMap(s),fonts);
  assert.deepEqual(series(s).values,values(n));
  assert.equal(chart(s).chart.workbook.partPath,workbook);
  if(n){
    const run=target(s).runs[0];
    assert.equal(run.asciiFont,fontName);
    assert.equal(!!run.bold,!!(n&1));assert.equal(!!run.italic,!!(n&2));
  }
  if(pack)assert.deepEqual(readChartWorkbookValues(s.readPart(workbook),series(s).valueFormula,3),values(n));
}
function checkpoint(s,n,label,save=false){
  inspect(s,n);
  const usage=s.historyUsage();
  const state=s.state();
  const step={label,n,revision:state.revision,dirty:state.dirty,usage,image:sha(images[n]),values:values(n)};
  if(save){
    const bytes=s.save(),parts=unzipSync(bytes);
    assert.deepEqual(Object.keys(parts).filter(f=>f.startsWith('word/media/')),[image(s).resourceId]);
    assert.deepEqual(Object.keys(parts).filter(f=>f.startsWith('word/embeddings/')),[workbook]);
    assert.deepEqual(Object.keys(parts).filter(f=>f.startsWith('word/fonts/')).sort(),fonts.map(f=>f.id).sort());
    const cold=open(name,bytes);inspect(cold,n,true);cold.close();
    step.saved=sha(bytes);step.xlsx=sha(parts[workbook]);step.cold=true;
    writeFileSync(join(out,label+'.docx'),bytes);
  }
  report.operations.push(step);
  writeFileSync(join(out,'history.json'),JSON.stringify(report,null,2)+'\n');
  return usage;
}
for(const [caseName,limit,cap] of [['by-count',3,8],['by-size',8,2]]){
  const s=open(name,prepared,{maxUndoEntries:limit,maxUndoResourceBytes:sizes*cap});
  const depth=Math.min(limit,cap);
  for(let i=1;i<=6;i++){
    const old=image(s).resourceId;
    s.apply(change(s,i));
    assert.throws(()=>s.readPreviewResource(old));
    const current=checkpoint(s,i,caseName+'-'+i,i===5);
    // The first undo targets the original package and adds no charge.
    // Once the budget is exceeded only the newest independent versions fit.
    assert.equal(current.undo,i-1>cap?cap:Math.min(i,limit));
    assert.equal(current.retainedResources,Math.min(i-1,depth));
    assert.equal(current.retainedBytes,sizes*Math.min(i-1,depth));
    assert.equal(current.redo,0);
  }
  for(let j=1;j<=depth;j++){
    assert.equal(s.undo(),true);
    if(j===1)assert.equal(s.state().dirty,false);
    checkpoint(s,6-j,caseName+'-undo-'+j,j===depth);
  }
  assert.equal(s.undo(),false);
  for(let j=depth;j>0;j--){
    assert.equal(s.redo(),true);
    checkpoint(s,7-j,caseName+'-redo-'+j,j===1);
  }
  assert.equal(s.redo(),false);
  assert.equal(s.undo(),true);assert.equal(s.undo(),true);
  s.apply(change(s,8));assert.equal(s.redo(),false);
  const branch=checkpoint(s,8,caseName+'-branch',true);
  assert.equal(branch.retainedBytes,sizes*(depth-1));
  assert.equal(branch.redo,0);
  assert.equal(s.undo(),true);checkpoint(s,4,caseName+'-restore');
  assert.equal(s.redo(),true);checkpoint(s,8,caseName+'-back');
  s.close();assert.equal(s.historyUsage().retainedBytes,0);
}


{
  // D034 has two different drawing IDs that share the original PNG and
  // relationship. The undo of the final delete must revive the exact bytes.
  const path='word/media/image1.png',s=open(donor,media,{maxUndoEntries:1,maxUndoResourceBytes:0});
  const both=drawings(s);assert.equal(both.length,2);
  assert.ok(both.every(item=>item.resourceId===path));
  const refs=s=>drawings(s).map(r=>r.drawingId);
  const saved=(phase,ids)=>{
    const bytes=s.save(),parts=unzipSync(bytes),cold=open(donor,bytes);
    assert.deepEqual(refs(cold),ids);
    if(ids.length){
      assert.deepEqual(Buffer.from(parts[path]),original);
      assert.deepEqual(Buffer.from(cold.readPreviewResource(path).bytes),original);
    }else{
      assert.ok(!Object.hasOwn(parts,path));
      assert.throws(()=>s.readPreviewResource(path));
      assert.throws(()=>cold.readPreviewResource(path));
    }
    cold.close();
    writeFileSync(join(out,'shared-'+phase+'.docx'),bytes);
    return {ids,preview:!!ids.length,sha256:sha(bytes),usage:s.historyUsage()};
  };
  const remove=drawingId=>s.apply({kind:'word.deleteDrawing',drawingId});
  remove('1');const one=saved('one',['2']);
  remove('2');const none=saved('none',[]);
  assert.equal(s.undo(),true);assert.equal(s.undo(),false);
  const undone=saved('undone',['2']);
  assert.equal(s.redo(),true);const redone=saved('redone',[]);
  assert.equal(s.undo(),true);s.apply({kind:'word.replaceImage',drawingId:'2',...mediaArgs(9)});
  assert.equal(s.redo(),false);
  const bytes=s.save(),parts=unzipSync(bytes),branch=open(donor,bytes);
  assert.ok(!Object.hasOwn(parts,path));assert.deepEqual(refs(branch),['2']);
  assert.deepEqual(Buffer.from(branch.readPreviewResource(image(branch).resourceId).bytes),images[9]);
  writeFileSync(join(out,'shared-new-branch.docx'),bytes);
  report.shared={initial:sha(original),one,none,undone,redone,branch:{sha256:sha(bytes),usage:s.historyUsage(),image:sha(images[9])}};
  branch.close();s.close();
}
{
  // Newly added media is no longer free when it survives only in undo.
  // One byte below the payload size drops both references to that version.
  const s=open(name,prepared,{maxUndoResourceBytes:sizes-1,maxUndoEntries:9});
  const decoded=s.readPreviewResource(fonts[0].id).bytes;
  decoded[0]^=255;
  assert.deepEqual(fontMap(s),fonts);
  s.apply(change(s,1));assert.equal(s.historyUsage().undo,1);
  s.apply(change(s,2));assert.equal(s.undo(),false);
  const usage=checkpoint(s,2,'under-budget',true);
  assert.equal(usage.retainedBytes,0);assert.equal(usage.undo,0);
  s.close();
}
{
  // Prune the original insertion path, then remove the chart carrying
  // unsaved workbook edits. Undo must revive both its cache and the XLSX.
  const s=open(name,prepared,{maxUndoEntries:1});
  s.apply(change(s,3));
  s.apply({kind:'word.deleteDrawing',drawingId:chartId});
  const gone=()=>{
    const bytes=s.save(),entries=unzipSync(bytes),cold=open(name,bytes);
    assert.ok(!Object.keys(entries).some(k=>/^word\/(?:charts|embeddings)\//u.test(k)));
    assert.equal(chart(cold),undefined);assert.deepEqual(fontMap(cold),fonts);
    assert.deepEqual(Buffer.from(cold.readPreviewResource(image(cold).resourceId).bytes),images[3]);
    cold.close();
    return sha(bytes);
  };
  const removed=gone();
  assert.ok(s.undo());assert.equal(s.undo(),false);
  checkpoint(s,3,'workbook-restored',true);
  assert.ok(s.redo());
  report.chartRemoval={removed,redone:gone()};
  s.close();
}
assert.equal(sha(readFileSync(join(samples,name))),report.source);
assert.equal(sha(readFileSync(join(samples,donor))),report.donor);
writeFileSync(join(out,'history.json'),JSON.stringify(report,null,2)+'\n');
console.log('TX-09 mixed histories, cold reopens, shared references and workbook removal',report.operations.length);
