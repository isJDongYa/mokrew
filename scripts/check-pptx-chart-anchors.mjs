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
const {readOoxmlArchive,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const chart=slide=>slide.elements.find(s=>s.type==='chart');

function check(slide,variant){
  const shape=chart(slide);
  const {partPath:part,relationshipId,anchors}=shape.userShapes;
  assert.equal(relationshipId,'rChartDrawing');
  assert.equal(anchors.length,6);
  assert.deepEqual(anchors.slice(0,4).map(a=>a.element.kind),['sp','cxnSp','pic','graphicFrame']);
  assert.deepEqual(anchors[0].from,{x:0.1,y:0.12});
  assert.deepEqual(anchors[0].to,{x:0.35,y:0.23});
  for(const [index,v] of [variant,1].entries()){
    const {kind,from,width,height,element}=anchors[4+index];
    const base=100*(1+index);
    assert.equal(kind,'absSizeAnchor');
    assert.deepEqual(from,{x:v,y:1-v});
    assert.equal(width,350000+v*50000);
    assert.equal(height,450000-v*50000);
    assert.equal(element.kind,'grpSp');
    assert.equal(element.id,String(base));
    assert.equal(element.name,'Anchor '+(base+v));
    assert.deepEqual(element.members.map(m=>m.kind),['sp','cxnSp','pic','graphicFrame','grpSp']);
    assert.deepEqual(element.members.map(m=>m.id),[1,2,3,4,5].map(i=>String(i+base)));
    assert.equal(element.members.at(-1).members[0].id,String(base+6));
  }
  return {owner:slide.partPath,chart:shape.partPath,part,variant};
}

function change(doc,command){
  const before=doc.ast();
  assert.ok(doc.apply(command).changed);
  const next=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),next);
  assert.equal(doc.state().legacyFallbackCount,0);
}

function save(doc,id,label,expected){
  const writes=[];
  for(const archiveMode of ['full','incremental']){
    const file=id+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path);
    const cold=open(path,bytes);
    try{
      const slides=cold.ast().presentation.slides;
      const targets=expected.map(([index,v])=>check(slides[index],v));
      if(label==='adjacent')assert.equal(slides[1].hidden,doc.ast().presentation.slides[1].hidden);
      assert.equal(new Set(targets.map(t=>t.part)).size,targets.length);
      writes.push({file,sha256:sha(bytes),targets});
    }finally{cold.close()}
  }
  return writes;
}

function probes(plan,entries){
  const family=plan.family==='S'?'strict':'transitional';
  const label=plan.family==='S'?'Strict':'Transitional';
  const iso2026=readFileSync(join(process.env.MOKREW_OOXML_2026_SCHEMA_DIR,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
  const scenarios=JSON.parse(readFileSync(join(out,plan.id+'-probes.json')));
  const evidence={};
  const path=plan.part;
  for(const [carrier,tests] of Object.entries(scenarios)){
    evidence[carrier]=tests.map(({xml,valid},caseIndex)=>{
      entries.set(path,Buffer.from(xml));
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
  return evidence;
}

for(const id of ['P192','P193'])test(id+' chart drawing group, marker and anchors',()=>{
  const plan=JSON.parse(readFileSync(join(out,id+'-plan.json')));
  assert.equal(sha(readFileSync(join(fixtures,plan.name))),plan.original);
  const input=plan.donors.map(({file,sha256})=>{
    const bytes=readFileSync(join(out,file));
    assert.equal(sha(bytes),sha256);
    return bytes;
  });
  const [control,source]=input.map(b=>open(plan.name,b));
  try{
    const slides=source.ast().presentation.slides;
    const first=check(slides[0],1);
    assert.equal(first.part,plan.part);
    check(control.ast().presentation.slides[0],0);
    const bad=[
      [first.chart,'rChartDrawing','other'],
      [first.part,'<cdr:x>1</cdr:x>','<cdr:x>-0.0001</cdr:x>'],
      [first.part,'<cdr:x>1</cdr:x>','<cdr:x>1.0001</cdr:x>'],
      [first.part,'cy="400000"','cy="27273042316901"'],
      [first.part,'cy="400000"','cy="0x1"'],
      [first.part,'/chartDrawing','/unknownDrawing'],
      ['[Content_Types].xml','chartshapes+xml','shape+xml'],
      ['ppt/charts/relationship/_rels/chart.xml.rels','/chartUserShapes','/unrelatedDrawing'],
    ];
    for(const [path,key,replacement] of bad){
      const entries=readOoxmlArchive(input[1]);
      const orig=Buffer.from(entries.get(path)).toString();
      const mutated=orig.replace(key,replacement);
      assert.notEqual(orig,mutated,key);
      entries.set(path,Buffer.from(mutated));
      const broken=open(plan.name,writeOoxmlArchive(entries));
      try{
        const actual=chart(broken.ast().presentation.slides[0]).userShapes;
        if(key==='cy="400000"'||key.startsWith('<cdr:x>')){
          assert.equal(actual.anchors.length,5);
          assert.equal(actual.anchors.at(-1).element.id,'200');
        }else if(key==='/chartDrawing')assert.equal(actual.anchors.length,0);
        else assert.equal(actual,undefined);
      }finally{broken.close()}
    }
    const results={id,negative:bad,probes:probes(plan,readOoxmlArchive(input[1]))};
    change(source,{kind:'presentation.setSlideHidden',slideId:slides[1].id,hidden:!slides[1].hidden});
    results.adjacent=save(source,id,'adjacent',[[0,1]]);
    change(control,{kind:'presentation.importSlides',theme:'source',position:slides.length,
      slideNumbers:[1],dataBase64:input[1].toString('base64')});
    check(control.ast().presentation.slides[slides.length],1);
    results.imports=save(control,id,'import',[[0,0],[slides.length,1]]);
    writeFileSync(join(out,id+'-result.json'),JSON.stringify(results)+'\n');
  }finally{control.close();source.close()}
});
