import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {basename,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';

const file='regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx';
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const fixture=resolve(process.argv[2],file),out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const source=readFileSync(fixture),original=unzipSync(source),path=join(out,basename(file));
const sha=data=>createHash('sha256').update(data).digest('hex');
const copies=[];
writeFileSync(path,source);
const doc=open(path,readFileSync(path));
const read=(doc,selector)=>doc.preview({view:'pptx-agent-ast',selector:{detail:true,...selector}}).pptx;
const scan=(doc,page)=>({
  show:read(doc,{scope:'slides'}).showProperties,
  lastView:read(doc,{scope:'overview'}).viewProperties.lastView,
  recording:read(doc,{scope:'timing',page}).showRecording,
});
const show=fields=>({kind:'presentation.setShowProperties',...fields});
const edit=command=>{
  const start=doc.ast();
  doc.preflight(command);
  assert.strictEqual(doc.ast(),start);
  const result=doc.apply(command);
  assert.equal(result.changed,true);
  const live=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),start);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),live);
  assert.equal(doc.state().legacyFallbackCount,0);
};
const properties='ppt/presProps.xml',slide='ppt/slides/slide1.xml';
async function verify(step,page=1){
  const expected=scan(doc,page);
  for(const archiveMode of ['full','incremental']){
    const output=join(out,step+'-'+archiveMode+'.pptx');
    writeFileSync(output,doc.serialize({archiveMode}));
    const data=readFileSync(output),entries=unzipSync(data);
    assert.deepEqual(entries[slide],original[slide]);
    assert.deepEqual(entries['ppt/viewProps.xml'],original['ppt/viewProps.xml']);
    if(page===1)assert.deepEqual(Object.keys(entries).filter(key=>!Buffer.from(entries[key]).equals(original[key])),[properties]);
    const cold=open(output,data);
    try{
      const actual=scan(cold,page);
      assert.deepEqual(actual,expected);
      assert.equal(read(cold,{scope:'timing',page:page===1?3:1}).showRecording,undefined);
      const xml=Buffer.from(entries[properties]).toString();
      assert.equal(xml.includes('showMediaCtrls'),expected.show.showMediaControls!==undefined);
      assert.equal(xml.includes('laserClr'),expected.show.laserColor!==undefined);
      const schema=[];
      for (const edition of process.env.MOKREW_OOXML_2026_SCHEMA_DIR?['ecma-2016','iso-2026']:['ecma-2016']){
        for(const part of [slide,properties]){
          const result=await cold.validateSchema({part,edition});
          assert.equal(result.invalidParts,0,JSON.stringify(result.issues.slice(0,2)));
          schema.push([edition,part]);
        }
      }
      copies.push({step,page,archiveMode,output:sha(data),slide:sha(entries[slide]),actual,schema});
    }finally{cold.close()}
  }
}
try{
  const start=scan(doc,1);
  assert.equal(start.show.showMediaControls,true);
  assert.equal(start.show.showBrowseStatus,false);
  assert.equal(start.show.laserColor,undefined);
  const {events,points,slideId}=start.recording;
  assert.equal(slideId,'256');
  assert.deepEqual(events.items.map(e=>[e.kind,e.timeMs,e.shapeId]),[
    ['triggerEvt',100,'2'],['playEvt',240,'90'],['seekEvt',820,'90'],['nullEvt',1000,'2'],['stopEvt',1200,'90']]);
  assert.equal(events.items[2].seekMs,420);
  assert.deepEqual(points.items.map(p=>[p.timeMs,p.x,p.y]),[[120,1219200,2255520],[360,1362000,2341000],[810,0,0]]);
  assert.deepEqual(read(doc,{scope:'timing',page:1,snapshot:doc.preview({view:'pptx-agent-ast'}).snapshot,offset:1,limit:1}).showRecording.events.items,[events.items[1]]);
  for(const values of [{showBrowseStatus:1},{showMediaControls:'false'},{laserColor:'bad'}]){
    assert.throws(()=>doc.apply(show(values)));
    assert.deepEqual(scan(doc,1),start);
  }
  edit(show({showMediaControls:false,showBrowseStatus:true,mode:'browse',laserColor:'#1b63ad'}));
  const active=scan(doc,1);
  assert.equal(active.lastView,start.lastView);
  assert.equal(active.show.laserColor,'#1B63AD');
  assert.equal(active.show.showMediaControls,false);
  assert.equal(active.show.showBrowseStatus,true);
  assert.deepEqual(active.recording,{...start.recording,laserColor:'#1B63AD'});
  await verify('explicit');
  edit(show({showBrowseStatus:null,showMediaControls:null,laserColor:null}));
  const absent=scan(doc,1);
  for(const key of ['laserColor','showMediaControls','showBrowseStatus'])assert.equal(Object.hasOwn(absent.show,key),false);
  await verify('omitted');
  edit(show({showBrowseStatus:false,showMediaControls:true,laserColor:'#2cd732'}));
  edit({kind:'presentation.moveSlide',slideId,position:2});
  const moved=scan(doc,3);
  assert.deepEqual(moved.recording,{...start.recording,laserColor:'#2CD732'});
  assert.equal(read(doc,{scope:'timing',page:1}).showRecording,undefined);
  await verify('reordered',3);
  assert.equal(sha(source),sha(readFileSync(path)));
  writeFileSync(join(out,'show-extensions.json'),JSON.stringify({build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
    file,input:sha(source),start,copies},null,2)+'\n');
  console.log('PPTX slide show extensions and page-bound event records',copies.length);
}finally{doc.close()}
