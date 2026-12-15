// Compare native camera/light fields and both model references without opening external URLs.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]),assets=resolve(process.argv[4]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive,writeOoxmlArchive,writeArchiveText}=await load('document/dist/opc/opc/package.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const records=JSON.parse(readFileSync(join(assets,'源包与编译.json'))).records;
mkdirSync(out,{recursive:true});

const snapshot=d=>JSON.parse(JSON.stringify(d.ast().presentation.slides.flatMap(page=>
  (page.models3d??[]).map(model=>({page:page.id,owner:page.partPath,...model})))));
const camera=(slideId,shapeId,fieldOfView)=>({kind:'presentation.setObject3d',slideId,shapeId,
  aspect:'modelCamera',settings:{fieldOfView}});

for(const id of ['P040','P126','P158','P256'])test(id+' native camera, geometry scale, lighting and poster',()=>{
  const record=records.find(r=>r.id===id);
  const path=join(fixtures,record.name);
  const bytes=readFileSync(path);
  assert.equal(sha(bytes),record.hash);
  const entries=readOoxmlArchive(bytes);
  const doc=open(path,bytes);
  try{
    const prior=snapshot(doc);
    assert.equal(prior.length,({P040:4,P126:2,P158:2,P256:1})[id]);
    const [target]=prior;
    for(const m of prior){
      assert.ok(m.pairedDrawing&&m.raster.resourceId);
      assert.equal(sha(doc.readPreviewResource(m.raster.resourceId).bytes),sha(entries.get(m.raster.partPath)));
      if(m.sources.embedded){
        assert.ok(m.sources.embedded.validRelationship);
        assert.equal(sha(doc.readPreviewResource(m.resourceId).bytes),sha(entries.get(m.partPath)));
      }
      if(m.sources.linked)assert.ok(m.sources.linked.validRelationship);
      if(!m.sources.embedded)assert.throws(()=>doc.apply(camera(m.page,m.drawingId,35)),/embedded perspective/u);
    }
    const fov=Number(target.display.camera.perspective.fov)===3795000?51:63.25;
    const before=doc.ast();
    const locked=id==='P256';
    if (locked) {
      assert.equal(target.display.lighting.filter(x=>x.kind==='ptLight').length,3);
      assert.throws(()=>doc.apply(camera(target.page,target.drawingId,fov)),/camera is locked/u);
    } else {
      assert.throws(()=>doc.apply(camera(target.page,target.drawingId,180)),/fieldOfView/u);
    }
    assert.strictEqual(doc.ast(),before);
    const command=locked ? {kind:'presentation.setSlideHidden',slideId:target.page,hidden:true} : camera(target.page,target.drawingId,fov);
    assert.ok(doc.apply(command).changed);
    const expected=structuredClone(prior);
    if(!locked)expected[0].display.camera.perspective.fov=String(fov*60000);
    const after=doc.ast();
    assert.deepEqual(snapshot(doc),expected);
    assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
    assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
    assert.equal(doc.state().legacyFallbackCount,0);
    const writes=[];
    for(const archiveMode of ['incremental','full']){
      const file=id+'-'+archiveMode+'.pptx',saved=join(out,file);
      writeFileSync(saved,doc.serialize({archiveMode}));
      const payload=readFileSync(saved),archive=readOoxmlArchive(payload);
      const cold=open(saved,payload);
      try{
        assert.deepEqual(snapshot(cold),expected);
        for(const [part,bytes] of entries)if(part!==target.owner)assert.deepEqual(archive.get(part),bytes,part);
        writes.push({file,sha256:sha(payload)});
      }finally{cold.close()}
    }
    writeFileSync(join(out,id+'.json'),JSON.stringify({id,name:record.name,sha256:record.hash,prior,command,writes})+'\n');
    assert.equal(sha(readFileSync(path)),record.hash);
  }finally{doc.close()}
});

test('orthographic ratios and point, spot and directional lighting remain distinct',()=>{
  const source=records.find(r=>r.id==='P126');
  const entries=readOoxmlArchive(readFileSync(join(fixtures,source.name)));
  const owner='ppt/slides/slide1.xml';
  const edited=Buffer.from(entries.get(owner)).toString()
    .replace(/<am3d:perspective[^>]+\/>/u,'<am3d:orthographic><am3d:sz n="4" d="5"/></am3d:orthographic>')
    .replace('</am3d:ambientLight>','</am3d:ambientLight>'+
      '<am3d:spotLight enabled="0" rad="6" spotAng="900000"><am3d:clr><a:srgbClr val="F1F2F3"/></am3d:clr>'+
      '<am3d:intensity n="9" d="4"/><am3d:pos x="7" y="3" z="4"/><am3d:lookAt x="0" y="0" z="1"/></am3d:spotLight>'+
      '<am3d:dirLight angularRad="400"><am3d:clr><a:schemeClr val="accent2"/></am3d:clr>'+
      '<am3d:illuminance n="2" d="3"/><am3d:pos x="1" y="2" z="3"/><am3d:lookAt x="0" y="2" z="1"/></am3d:dirLight>');
  writeArchiveText(entries,owner,edited);
  const doc=open(source.name,writeOoxmlArchive(entries));
  try{
    const [target]=snapshot(doc);
    const display=target.display;
    assert.deepEqual(display.camera.orthographic.size,{n:'4',d:'5'});
    assert.deepEqual(display.lighting[1],{kind:'spotLight',enabled:'0',rad:'6',spotAng:'900000',
      color:{kind:'srgbClr',val:'F1F2F3'},intensity:{n:'9',d:'4'},position:{x:'7',y:'3',z:'4'},lookAt:{x:'0',y:'0',z:'1'}});
    assert.deepEqual(display.lighting[2],{kind:'dirLight',angularRad:'400',color:{kind:'schemeClr',val:'accent2'},
      illuminance:{n:'2',d:'3'},position:{x:'1',y:'2',z:'3'},lookAt:{x:'0',y:'2',z:'1'}});
    assert.throws(()=>doc.apply(camera(target.page,target.drawingId,61)),/embedded perspective/u);
  }finally{doc.close()}
});
