import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,readdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const chart=slide=>slide.elements.find(shape=>shape.type==='chart');
const checks=(archive,plan,path=plan.part)=>validateOoxmlSchema(archive,[{path,contentType:'application/xml'}],
    plan.family==='S'?'strict':'transitional');

function check(slide,plan,variant){
  const shape=chart(slide);
  assert.equal(shape.chartType,plan.kind);
  const revision=variant?'B':'A';
  const {series}=shape;
  assert.equal(series.length,plan.kind==='stock'?4:['pie','pie-3d','of-pie','doughnut'].includes(plan.kind)?1:2);
  for(const [i,item] of series.entries()){
    assert.equal(item.name,'Audit '+revision+i);
    assert.deepEqual(item.categories,[revision+'1','',revision+'3']);
    assert.deepEqual(item.values,[0,1,2].map(j=>(i+1)*10+j+variant));
    const source=item.sources.categories;
    assert.equal(source.kind,'multiLvlStrRef');
    assert.equal(source.formula,'Sheet1!$A$2:$B$4');
    assert.deepEqual(source.cache.levels,[[{index:0,value:revision+'1'},{index:2,value:revision+'3'}],[{index:0,value:revision+'-group'}]]);
  }
  if(plan.kind==='doughnut')assert.equal(shape.plotOptions.holeSize,variant?90:1);
  if(!['pie','pie-3d','of-pie','doughnut'].includes(plan.kind)){
    const axis=shape.axes.find(a=>a.type==='value');
    assert.equal(axis.logBase,variant?1000:2);
    assert.equal(axis.majorUnit,variant?1e-5:2.5);
    assert.deepEqual(axis.displayUnits,{builtIn:variant?'thousands':'millions',label:'Field '+revision});
    if(plan.kind.endsWith('-3d')){
      const third=shape.axes.find(a=>a.type==='series');
      assert.equal(third.tickLabelSkip,variant+1);
      assert.equal(third.tickMarkSkip,variant+2);
    }
  }
  return {owner:slide.partPath,shape:shape.id,part:shape.partPath};
}

function edit(doc,command){
  const before=doc.ast();
  assert.ok(doc.apply(command).changed);
  const after=doc.ast();
  assert.ok(doc.undo()); assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo()); assert.strictEqual(doc.ast(),after);
  assert.equal(doc.state().legacyFallbackCount,0);
}
function save(doc,plan,label,expectations){
  const writes=[];
  for(const archiveMode of ['full','incremental']){
    const file=plan.id+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path);
    const cold=open(path,bytes);
    try {
      const archive=readOoxmlArchive(bytes);
      const slides=cold.ast().presentation.slides;
      const targets=expectations.map(({index,variant,partBytes})=>{
        const item=check(slides[index],plan,variant);
        assert.deepEqual(archive.get(item.part),partBytes);
        const result=checks(archive,plan,item.part);
        assert.equal(result.checkedParts,1);
        assert.equal(result.invalidParts,0);
        return {...item,variant};
      });
      assert.equal(new Set(targets.map(i=>i.part)).size,targets.length);
      if(label==='adjacent')assert.equal(slides[0].hidden,doc.ast().presentation.slides[0].hidden);
      writes.push({file,sha256:sha(bytes),targets});
    } finally {cold.close()}
  }
  return writes;
}

for(const file of readdirSync(out).filter(file=>file.endsWith('-plan.json')).sort()){
  const plan=JSON.parse(readFileSync(join(out,file)));
  test(plan.id+' '+plan.kind+' chart hosts and paired imports',()=>{
    assert.equal(sha(readFileSync(join(fixtures,plan.name))),plan.original);
    const input=plan.donors.map(({file,sha256})=>{
      const bytes=readFileSync(join(out,file));
      assert.equal(sha(bytes),sha256);
      return bytes;
    });
    const [control,source]=input.map(bytes=>open(plan.name,bytes));
    const [original,entries]=input.map(bytes=>readOoxmlArchive(bytes));
    try{
      const sourceSlides=source.ast().presentation.slides;
      const index=sourceSlides.findIndex(s=>s.partPath===plan.owner);
      assert.ok(index>0);
      const position=sourceSlides.length;
      const a=check(control.ast().presentation.slides[index],plan,0);
      const b=check(sourceSlides[index],plan,1);
      assert.deepEqual(a,b);
      assert.equal(a.part,plan.part);
      const summary={id:plan.id,cases:{}};
      const scenarios=JSON.parse(readFileSync(join(out,plan.id+'-probes.json')));
      const archive=new Map(entries);
      for(const [carrier,probes] of Object.entries(scenarios)){
        summary.cases[carrier]=probes.map(({xml,valid},caseIndex)=>{
          archive.set(plan.part,Buffer.from(xml));
          const result=checks(archive,plan);
          assert.equal(result.checkedParts,1);
          assert.equal(result.invalidParts,valid?0:1,carrier+' #'+caseIndex+': '+JSON.stringify(result.issues.slice(0,1)));
          if(!valid)assert.ok(result.issues.some(i=>i.part===plan.part&&i.xpath));
          return {hash:sha(xml),valid,...(!valid?{xpath:result.issues[0].xpath}:{})};
        });
      }
      edit(source,{kind:'presentation.setSlideHidden',slideId:sourceSlides[0].id,hidden:!sourceSlides[0].hidden});
      const donor=entries.get(plan.part);
      summary.adjacent=save(source,plan,'adjacent',[{index,variant:1,partBytes:donor}]);
      edit(control,{kind:'presentation.importSlides',theme:'source',position,slideNumbers:[index+1],dataBase64:input[1].toString('base64')});
      const projected=check(control.ast().presentation.slides[position],plan,1);
      assert.notEqual(projected.part,a.part);
      summary.imports=save(control,plan,'import',[{index,variant:0,partBytes:original.get(plan.part)},
        {index:position,variant:1,partBytes:donor}]);
      writeFileSync(join(out,plan.id+'-result.json'),JSON.stringify(summary)+'\n');
    } finally {control.close();source.close()}
  });
}
