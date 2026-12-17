import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive,writeOoxmlArchive,writeArchiveText}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

function check(slide,variant,ordinal,graphic){
  if(graphic)return checkGraphic(slide,variant);
  for(const base of [700,800]){
    const v=base===700?variant:1;
    const [text,picture,connector,group]=[0,1,2,3].map(i=>slide.elements.find(s=>s.id===String(base+i)));
    assert.equal(text.text,'Revision '+v+'\n'+(ordinal??(v?7:3))+'\nOther');
    assert.equal(text.geometry.kind,'custom');
    assert.equal(text.fill.kind,'gradient');
    assert.equal(text.line.join,v?'bevel':'miter');
    assert.equal(text.textBody.properties.overflow,v?'shape-autofit':'text-autofit');
    assert.equal(Math.sign(text.textBody.properties.leftInset),v?1:-1);
    assert.equal(picture.line.join,v?'round':'miter');
    assert.equal(picture.fill.mode,v?'stretch':'tile');
    assert.equal(picture.fill.relationshipId,'rIdPicture');
    assert.deepEqual(connector.startConnection,{shapeId:String(base+v),index:v});
    assert.deepEqual(connector.endConnection,{shapeId:String(base+1-v),index:3-v});
    assert.equal(Object.keys(connector.locks).length,10);
    assert.ok(Object.values(connector.locks).every(value=>value===Boolean(v)));
    assert.equal(group.children[0].fill.kind,v?'group':'none');
  }
  return {part:slide.partPath,variant};
}

function edit(doc,command){
  const before=doc.ast();
  assert.ok(doc.apply(command).changed);
  const after=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
  assert.equal(doc.state().legacyFallbackCount,0);
}

function save(doc,plan,label,expectations){
  const writes=[];
  for(const archiveMode of ['full','incremental']){
    const file=plan.id+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path),archive=readOoxmlArchive(bytes);
    const cold=open(path,bytes);
    try{
      const slides=cold.ast().presentation.slides;
      const targets=expectations.map(({index,variant,ordinal})=>check(slides[index],variant,ordinal,plan.graphic));
      assert.equal(new Set(targets.map(x=>x.part)).size,targets.length);
      if(label==='adjacent')assert.equal(slides[0].hidden,doc.ast().presentation.slides[0].hidden);
      const response=validateOoxmlSchema(archive,targets.map(item=>({path:item.part,contentType:'application/xml'})),
        plan.family==='S'?'strict':'transitional');
      assert.equal(response.checkedParts,targets.length);
      assert.equal(response.invalidParts,0,JSON.stringify(response.issues.slice(0,2)));
      writes.push({file,sha256:sha(bytes),targets});
    }finally{cold.close()}
  }
  return writes;
}

for(const id of ['P225','P227']){
  const plan=JSON.parse(readFileSync(join(out,id+'-plan.json')));
  const input=plan.donors.map(({file,sha256})=>{
    const bytes=readFileSync(join(out,file));
    assert.equal(sha(bytes),sha256);
    return bytes;
  });
  test(plan.id+' paired drawing and text imports',async()=>{
    assert.equal(sha(readFileSync(join(fixtures,plan.name))),plan.original);
    const [control,source]=input.map(bytes=>open(plan.name,bytes));
    try{
      const slides=source.ast().presentation.slides;
      const index=slides.findIndex(s=>s.partPath===plan.part);
      assert.ok(index>0);
      const position=slides.length;
      check(control.ast().presentation.slides[index],0,undefined,plan.graphic);
      check(slides[index],1,undefined,plan.graphic);
      const result={id};
      if(plan.graphic){
        result.reports=[...await graphicReport(control,plan,0),...await graphicReport(source,plan,1)];
        result.unknown=await nestedUnknown(input[1],plan);
      }
      edit(source,{kind:'presentation.setSlideHidden',slideId:slides[0].id,hidden:!slides[0].hidden});
      result.adjacent=save(source,plan,'adjacent',[{index,variant:1}]);
      edit(control,{kind:'presentation.importSlides',theme:'source',position,slideNumbers:[index+1],
        dataBase64:input[1].toString('base64')});
      const ordinal=position+(control.ast().presentation.properties.firstSlideNumber??1);
      check(control.ast().presentation.slides[position],1,ordinal,plan.graphic);
      result.imports=save(control,plan,'import',[{index,variant:0},{index:position,variant:1,ordinal}]);
      writeFileSync(join(out,id+'-result.json'),JSON.stringify(result)+'\n');
    }finally{control.close();source.close()}
  });
  test(plan.id+' validate the same native declaration context in both editions',()=>{
    const family=plan.family==='S'?'strict':'transitional';
    const label=plan.family==='S'?'Strict':'Transitional';
    const iso2026=readFileSync(join(process.env.MOKREW_OOXML_2026_SCHEMA_DIR,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
    const entries=readOoxmlArchive(input[1]);
    const scenarios=JSON.parse(readFileSync(join(out,id+'-probes.json')));
    const evidence={};
    for(const [carrier,probes] of Object.entries(scenarios)){
      evidence[carrier]=probes.map(({xml,valid},caseIndex)=>{
        entries.set(plan.part,Buffer.from(xml));
        const path=plan.part;
        const diagnostics=[{}, {iso2026}].map((options,i)=>{
          const result=validateOoxmlSchema(entries,[{path,contentType:'application/xml'}],family,undefined,options);
          assert.equal(result.checkedParts,1);
          assert.equal(result.invalidParts,valid[i]?0:1,carrier+' #'+caseIndex+' edition '+i+' '+JSON.stringify(result.issues.slice(0,1)));
          if(!valid[i])assert.ok(result.issues.some(issue=>issue.part===path&&issue.xpath));
          return result.issues[0]?.xpath??null;
        });
        return {hash:sha(xml),diagnostics};
      });
    }
    writeFileSync(join(out,id+'-results-schema.json'),JSON.stringify(evidence)+'\n');
  });
}

async function graphicReport(doc,plan,variant){
  const reports=[];
  for(const edition of ['ecma-2016','iso-2026']){
    const report=await doc.validateSchema({edition,part:plan.part,purpose:'source'});
    assert.equal(report.invalidParts,0);
    const info=report.graphicData;
    assert.equal(info.inspected,24);
    assert.equal(info.skipped,edition==='iso-2026'?13+variant:0);
    const nested=info.samples.filter(s=>s.xpath.includes(':lockedCanvas')&&s.name==='pic');
    assert.equal(nested.length,2);
    assert.ok(nested.every(s=>s.status==='host-schema'&&s.namespace.endsWith('/picture')));
    reports.push({edition,inspected:info.inspected,skipped:info.skipped,nested:nested.map(s=>s.xpath)});
  }
  return reports;
}
async function nestedUnknown(input,plan){
  const entries=readOoxmlArchive(input);
  const xml=Buffer.from(entries.get(plan.part)).toString();
  const start=xml.indexOf(':lockedCanvas');
  assert.ok(start>0);
  const nested=xml.indexOf('<a:graphicData',start);
  const end=xml.indexOf('</a:graphicData>',nested);
  assert.ok(nested>start&&end>nested);
  writeArchiveText(entries,plan.part,xml.slice(0,xml.indexOf('>',nested)+1)
    +'<v:custom xmlns:v="urn:locked-test"/>'+xml.slice(end));
  const doc=open(plan.name,writeOoxmlArchive(entries));
  try{
    const results=[];
    for(const edition of ['ecma-2016','iso-2026']){
      const report=await doc.validateSchema({edition,part:plan.part,purpose:'source'});
      const hit=report.graphicData.samples.find(s=>s.namespace==='urn:locked-test');
      assert.ok(hit.xpath.includes(':lockedCanvas'));
      assert.equal(hit.status,edition==='iso-2026'?'skipped':'undeclared');
      assert.equal(report.invalidParts,edition==='iso-2026'?0:1);
      results.push({edition,status:hit.status,xpath:hit.xpath});
    }
    return results;
  }finally{doc.close()}
}

function checkGraphic(slide,variant){
  for(const base of [700,800]){
    const revision=base===700&&!variant?'Prior':'New';
    for(let i=0;i<11;i++){
      const frame=slide.elements.find(s=>s.id===String(base+i));
      assert.equal(frame.name,revision+' '+(base+i));
      if(i<3)assert.deepEqual(frame.relationshipIds,['rIdPicture']);
      if(i===10)assert.equal(frame.rows[1].cells[0].text,revision+'1');
    }
  }
  return {part:slide.partPath,variant};
}
