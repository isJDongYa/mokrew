import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {create} from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/format.js';

const name='arch07-input-b0d15b5a6861.pptx',root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
const out=resolve(process.argv[2]),input=readFileSync(join(root,name));
const sha=data=>createHash('sha256').update(data).digest('hex');
const evidence={name,original:sha(input),build:sha(readFileSync('dist/tree/tree-lock.json')),runs:[]};
mkdirSync(out,{recursive:true});
const target={product:'desktop-slides',platform:'macos',version:'12.1.29182',language:'zh-CN',fonts:'Courier New',purpose:'display'};
const standard={...target,product:'standard'},other={...target,version:'unmeasured'};
const open=async bytes=>{
  const format=create();
  await format.open({id:'deck',name,path:join(out,name),bytes,cursor:0,cleanCursor:0,history:[]});
  const doc=format.get('deck').native;
  const slide=()=>doc.ast().presentation.slides[0];
  const shape=()=>slide().elements.find(v=>v.name==='Shrink');
  const inspect=async profile=>{
    const request={view:'pptx-agent-ast',target:profile,selector:{scope:'layout',page:1,shapeId:shape().id,detail:true,characterLimit:16}};
    const {pptx,snapshot}=await format.project('deck',request);
    const box=pptx.boxes.items[0];
    assert.equal(box.fonts[0].family,'Courier New');
    return {snapshot,scale:box.scale,probes:box.fitProbes,attempts:box.fitAttempts,overflow:box.overflow,
      exhausted:box.fitExhausted,lines:box.lines.map(v=>[v.end,v.bounds,v.baseline]),outside:box.uncontainedRanges,
      size:box.fonts[0].size,first:box.characters.items[0],original:box.fonts[0].originalSize};
  };
  const pixels=async(profile,length,suffix)=>{
    const result=await format.project('deck',{view:'pptx-agent-page',target:profile,selector:{page:1,width:880}});
    assert.ok(result.bytes.length>1000);
    writeFileSync(join(out,'page-'+length+'-'+suffix+'.png'),result.bytes);
    return sha(result.bytes);
  };
  return {doc,slide,shape,inspect,pixels,close:()=>format.close('deck'),
    decide:target=>format.project('deck',{view:'document-policy',target})};
};
const session=await open(input);
const {doc,shape,slide,inspect,pixels}=session;
try {
  evidence.decisions=await Promise.all([standard,target,other].map(session.decide));
  assert.deepEqual(evidence.decisions.map(d=>d.decisions.find(v=>v.rule==='normal-autofit').basis),['standard','observed','standard']);
  evidence.frame=shape().bounds;
  evidence.properties=shape().textBody.properties;
  for(const [n,k,expected] of [[16,1,1],[17,1,.9],[40,1,.8],[41,1,.7],[80,1,.5],[8,1,1],[320,4,.25],[1280,16,.25]]){
    const text='1234567890'.repeat(n).slice(0,n/k);
    const paragraphs=Array.from({length:k},()=>({runs:[{text,fontSize:24,fontFamily:'Courier New'}]}));
    const original=shape().text;
    doc.apply({kind:'presentation.setShapeText',slideId:slide().id,shapeId:shape().id,paragraphs});
    assert.ok(doc.undo());
    assert.equal(shape().text,original);
    assert.ok(doc.redo());
    assert.equal(shape().textBody.paragraphs.length,k);
    const root=doc.ast(),state=doc.state(),saved=doc.serialize();
    const base=await inspect(standard),first=await pixels(standard,n,'base');
    const warmed=doc.pageCacheStats();
    const measured=await inspect(target),rendered=await pixels(target,n,'steps');
    const switched=doc.pageCacheStats();
    const restored=await inspect(standard),again=await pixels(standard,n,'restored');
    const returned=doc.pageCacheStats();
    assert.equal(doc.ast(),root);
    assert.deepEqual(doc.state(),state);
    assert.deepEqual(base,restored);
    assert.deepEqual(await inspect(other),base);
    assert.equal(first,again);
    assert.equal(measured.snapshot,base.snapshot);
    assert.equal(measured.scale,expected);
    assert.equal(measured.original,24);
    assert.equal(measured.exhausted,n>=320);
    assert.ok(measured.attempts.length===measured.probes.length);
    assert.equal(measured.attempts.at(-1).lineCount,measured.lines.length);
    assert.deepEqual(measured.attempts.map(p=>p.scale),measured.probes.map(p=>p.scale));
    const outside=measured.outside.reduce((a,r)=>a+r.end-r.start,0);
    if(n>=320)assert.ok(measured.overflow.y>0 && outside>0);
    else assert.equal(outside,0);
    assert.equal(sha(doc.serialize()),sha(saved));
    assert.equal(switched.misses,warmed.misses+1);
    assert.equal(returned.hits,switched.hits+1);
    assert.equal(returned.layoutHits,switched.layoutHits+1);
    if(n===17 || n===41) {
      assert.notEqual(measured.scale,base.scale);
      assert.notDeepEqual(measured.first.polygon,base.first.polygon);
      assert.notEqual(first,rendered);
    }
    const file='length-'+n+'.pptx';
    writeFileSync(join(out,file),saved);
    const xml=strFromU8(unzipSync(saved)['ppt/slides/slide1.xml']);
    const segment=xml.slice(xml.indexOf('name="Shrink"')).split('</p:sp>')[0];
    assert.equal([...segment.matchAll(/<a:rPr [^>]*sz="2400"/gu)].length,k);
    const cold=await open(readFileSync(join(out,file)));
    try{
      const readback=await cold.inspect(target);
      assert.deepEqual({...readback,snapshot:measured.snapshot},measured);
      assert.equal(cold.shape().textBody.paragraphs.length,k);
      const printed=await cold.doc.preview({view:'presentation-print-page',snapshot:readback.snapshot,slideId:cold.slide().id,
        target:{...target,purpose:'print'}});
      const output=Buffer.from(printed.base64,'base64');
      const deferred=await cold.doc.preview({view:'presentation-print-page',snapshot:readback.snapshot,
        slideId:cold.slide().id,target:{...target,purpose:'print'},deferred:true});
      assert.equal(deferred.base64,printed.base64);
      assert.ok(output.length>1000);
      writeFileSync(join(out,'print-'+n+'.png'),output);
      evidence.runs.push({n,k,expected,file,sha:sha(saved),base,measured,warmed,switched,returned,
        first,rendered,again,outside,print:sha(output),cold:readback.snapshot});
      console.log(n,measured.scale,measured.lines.length,outside,measured.overflow);
    } finally {cold.close()}
  }
  assert.equal(sha(readFileSync(join(root,name))),evidence.original);
  writeFileSync(join(out,'fit.json'),JSON.stringify(evidence,null,2)+'\n');
} finally {session.close()}
