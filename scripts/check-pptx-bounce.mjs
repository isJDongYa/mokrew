import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync} from 'fflate';
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const file='regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx';
const source=readFileSync(join(process.argv[2],file)),out=resolve(process.argv[3]);
const slide='ppt/slides/slide1.xml',parts=unzipSync(source),raw=Buffer.from(parts[slide]).toString();
const sha=data=>createHash('sha256').update(data).digest('hex');
const select=d=>d.preview({view:'pptx-agent-ast',selector:{scope:'timing',detail:true,page:1}}).pptx.animations.items.find(e=>e.id==='4');
const command=values=>({kind:'presentation.updateAnimation',slideId:'256',animationId:'4',...values});
const summary=d=>{
  const {bounceEnd,presetBounceEnd,bounceEndInvalid,presetBounceEndInvalid,targetShapeId,durationMs,mediaBookmarkTrigger}=select(d);
  return {bounceEnd,presetBounceEnd,bounceEndInvalid,presetBounceEndInvalid,targetShapeId,durationMs,mediaBookmarkTrigger};
};
mkdirSync(out,{recursive:true});
const inputs=[],outputs=[];
for(const [lexical,value] of [['0%',0],['100%',100],['100000',100],['30050',30.05],['101%'],['-1%'],['100001'],['15%oops'],[null]]){
  const text=raw.replace(/ p14:(?:presetBounceEnd|bounceEnd)="[^"]*"/gu,attribute=>
    lexical===null?'':attribute.replace(/"[^"]*"/u,'"'+lexical+'"'));
  const bytes=zipSync({...parts,[slide]:Buffer.from(text)});
  const doc=open(file,bytes);
  try{
    const record=summary(doc);
    for(const key of ['bounceEnd','presetBounceEnd']){
      assert.equal(record[key],value);
      assert.equal(record[key+'Invalid'],lexical!==null&&value===undefined?lexical:undefined);
    }
    assert.equal(sha(doc.serialize()),sha(bytes));
    inputs.push({lexical,input:sha(bytes),record});
  }finally{doc.close()}
}
const session=open(file,source);
try{
  const initial=summary(session);
  assert.equal(initial.bounceEnd,15);
  assert.equal(initial.presetBounceEnd,25);
  for(const key of ['bounceEnd','presetBounceEnd'])for(const value of [-1,100.01,true,Number.NaN]){
    assert.throws(()=>session.apply(command({[key]:value})));
    assert.deepEqual(summary(session),initial);
  }
  for(const [actual,preset] of [[15,100],[0,100],[100,0],[null,null],[33.375,8.5]]){
    const before=session.ast();
    const cmd=command({bounceEnd:actual,presetBounceEnd:preset});
    session.preflight(cmd);assert.strictEqual(session.ast(),before);
    assert.ok(session.apply(cmd).changed);
    const after=session.ast(),expected=summary(session);
    assert.equal(expected.bounceEnd,actual??undefined);
    assert.equal(expected.presetBounceEnd,preset??undefined);
    assert.ok(session.undo());assert.strictEqual(session.ast(),before);
    assert.ok(session.redo());assert.strictEqual(session.ast(),after);
    assert.equal(session.state().legacyFallbackCount,0);
    for(const archiveMode of ['full','incremental']){
      const path=join(out,'P237-'+outputs.length+'.pptx');
      writeFileSync(path,session.serialize({archiveMode}));
      const saved=readFileSync(path),zip=unzipSync(saved);
      assert.deepEqual(Object.keys(zip).filter(part=>!Buffer.from(zip[part]).equals(parts[part])),[slide]);
      const xml=Buffer.from(zip[slide]).toString();
      assert.equal(xml.split('<mc:Fallback>')[1].split('</mc:Fallback>')[0],raw.split('<mc:Fallback>')[1].split('</mc:Fallback>')[0]);
      const cold=open(path,saved);
      try{
        assert.deepEqual(summary(cold),expected);
        for(const edition of process.env.MOKREW_OOXML_2026_SCHEMA_DIR?['ecma-2016','iso-2026']:['ecma-2016']){
          const report=await cold.validateSchema({part:slide,edition});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues.slice(0,1)));
        }
        outputs.push({archiveMode,sha256:sha(saved),expected});
      }finally{cold.close()}
    }
  }
  writeFileSync(join(out,'bounce.json'),JSON.stringify({file,sha256:sha(source),
    build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),inputs,initial,outputs},null,2)+'\n');
  console.log('PPTX 9 bounce inputs, 8 rejected commands, 10 written copies');
}finally{session.close()}
