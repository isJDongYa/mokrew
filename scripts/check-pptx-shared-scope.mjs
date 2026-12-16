// Real PPTX owner checks for embedded WordprocessingDrawing payloads.
// Unsupported standalone declarations must not be substituted for bound fields.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {unzipSync} from 'fflate';
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const dir=resolve(process.argv[2]);
const sha=value=>createHash('sha256').update(value).digest('hex');
const read=name=>readFileSync(join(dir,name));
const editions=['ecma-2016','iso-2026'];
const plan=JSON.parse(read('scope.json'));
async function check(doc,record){
  const results=[];
  for(const [i,edition] of editions.entries()){
    const report=await doc.validateSchema({part:record.owner,edition,purpose:'source'});
    assert.equal(report.checkedParts,1);
    const issue=report.issues[0];
    assert.equal(report.invalidParts,record.valid[i]?0:1,record.name+edition+JSON.stringify(issue));
    if(!record.valid[i]){assert.equal(issue.part,record.owner);assert.ok(issue.xpath)}
    if(record.kind==='wgp'){
      const details=report.graphicData.samples.find(row=>row.name==='wgp');
      assert.equal(details.status,'payload-schema');
      if(issue)assert.ok(issue.xpath.includes('graphicData'));
    }
    results.push({edition,valid:record.valid[i],xpath:issue?.xpath,code:issue?.code});
  }
  return results;
}
for(const record of plan.files)test(record.name,async()=>{
  const {name,shape,owner,kind,payload}=record;
  const bytes=read(name+'.pptx');
  assert.equal(sha(bytes),record.sha256);
  const parts=unzipSync(bytes);
  const doc=open(join(dir,name+'.pptx'),bytes);
  const writes=[];
  try{
    const checks=await check(doc,record);
    // Misplaced or unknown fields remain diagnostics. For legal host
    // carriers, edit both the neighboring slide state and the shape.
    if(record.valid.includes(true)||payload){
      const page=doc.ast().presentation.slides[0];
      const commands=[{kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden}];
      if(kind==='wgp'||kind==='bullet')commands.push({kind:'presentation.setShapeName',slideId:page.id,shapeId:shape,name});
      for(const command of commands){
        const before=doc.ast();
        doc.preflight(command);assert.strictEqual(doc.ast(),before);
        assert.equal(doc.apply(command).changed,true);
        const edited=doc.ast();
        assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
        assert.ok(doc.redo());assert.strictEqual(doc.ast(),edited);
        assert.equal(doc.state().legacyFallbackCount,0);
        for(const archiveMode of ['incremental','full']){
          const file=name+'-'+command.kind.split('.')[1]+'-'+archiveMode+'.pptx',path=join(dir,file);
          writeFileSync(path,doc.serialize({archiveMode}));
          const data=read(file),after=unzipSync(data);
          assert.deepEqual(Object.keys(after).sort(),Object.keys(parts).sort());
          assert.deepEqual(Object.keys(after).filter(key=>!Buffer.from(after[key]).equals(parts[key])),[page.partPath]);
          const cold=open(path,data);
          try{
            const current=cold.ast().presentation.slides[0];
            if(command.kind==='presentation.setShapeName')assert.equal(current.elements.find(row=>row.id===shape).name,name);
            else assert.equal(current.hidden,command.hidden);
            writes.push({file,command,sha256:sha(data),checks:await check(cold,record)});
          }finally{cold.close()}
        }
        doc.undo();
      }
      if(kind==='wgp'){
        const anchor=name.slice(0,2)+(name.endsWith('-all')?'wp-empty':'wp-all')+'.pptx';
        const receiver=open(join(dir,anchor),read(anchor));
        try{
          const before=receiver.ast();
          const position=before.presentation.slides.length;
          const command={kind:'presentation.importSlides',position,theme:'source',slideNumbers:[1]};
          const action={...command,dataBase64:bytes.toString('base64')};
          receiver.preflight(action);
          assert.strictEqual(receiver.ast(),before);
          assert.equal(receiver.apply(action).changed,true);
          const edited=receiver.ast();
          assert.ok(receiver.undo());assert.strictEqual(receiver.ast(),before);
          assert.ok(receiver.redo());assert.strictEqual(receiver.ast(),edited);
          for(const archiveMode of ['incremental','full']){
            const file=name+'-import-'+archiveMode+'.pptx',path=join(dir,file);
            writeFileSync(path,receiver.serialize({archiveMode}));
            const data=read(file);
            assert.deepEqual(unzipSync(data)[owner],unzipSync(read(anchor))[owner]);
            const cold=open(path,data);
            try{
              const imported=cold.ast().presentation.slides[position].partPath;
              assert.notEqual(imported,owner);
              writes.push({file,command,sha256:sha(data),anchor,imported,checks:await check(cold,{...record,owner:imported})});
            }finally{cold.close()}
          }
        }finally{receiver.close()}
      }
    }
    writeFileSync(join(dir,name+'.json'),JSON.stringify({name,owner,checks,writes})+'\n');
  }finally{doc.close()}
});
