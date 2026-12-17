import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const iterator={axis:'none',ptType:'all',hideLastTrans:'true',st:'1',cnt:'0',step:'1'};
const base={type:'h',for:'self',forName:'',ptType:'all'};
const ref={refType:'none',refFor:'self',refForName:'',refPtType:'all'};
const model=slide=>slide.elements.find(s=>s.diagram).diagram;

function check(diagram,plan){
  const tree=diagram.layout.tree;
  const byName=new Map(tree.children.map(node=>[node.name,node]));
  for(const {tag,algorithm,name,value,unknown} of plan.params){
    const node=byName.get(tag);
    assert.equal(node.algorithms.length,1,tag);
    assert.deepEqual(node.algorithms[0],{type:algorithm,parameters:[{type:name,value,
      ...(unknown?{diagnostic:'unknown-diagram-parameter-value'}:{})}]});
  }
  const group=byName.get('groups');
  const loops=group.children.filter(n=>n.kind==='forEach').map(n=>n.iterator);
  assert.deepEqual(loops.slice(0,2),[iterator,plan.iterator]);
  assert.deepEqual(loops.slice(2).map(loop=>loop.axis),plan.values['DS-089']);
  const condition={func:'cnt',op:'gt',val:'0'};
  assert.deepEqual(group.children.filter(n=>n.kind==='choose').map(n=>n.children[0].iterator),
    [{...condition,...iterator},{...condition,...plan.iterator}]);
  assert.deepEqual(group.presentationOf,[iterator,plan.iterator]);
  assert.deepEqual(group.rules,[base,plan.constraint]);
  assert.deepEqual(group.constraints,[{...base,...ref},{...plan.constraint,...plan.reference}]);
  const values=[{idx:'1',val:'0'},{idx:'2',val:'1.25'},{idx:'3',val:'-0.5'}];
  assert.deepEqual(group.shapes.map(shape=>shape.adjustments),[[],values.slice(0,1),values]);
  const ids=new Set([...diagram.nodes,...diagram.connections].map(node=>node.id));
  for(const [before,after] of Object.entries(plan.replacements)){
    assert.ok(ids.has(after),after);
    assert.ok(!ids.has(before),before);
  }
  assert.ok(diagram.connections.every(item=>ids.has(item.sourceId)&&ids.has(item.destinationId)));
  return {data:diagram.parts.data,layout:diagram.parts.layout,drawing:diagram.parts.drawing};
}

function edit(doc,command){
  const before=doc.ast();
  assert.ok(doc.apply(command).changed);
  const after=doc.ast();
  assert.ok(doc.undo()); assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo()); assert.strictEqual(doc.ast(),after);
  assert.equal(doc.state().legacyFallbackCount,0);
}

function save(doc,plan,label,source,position){
  const result=[];
  for(const archiveMode of ['incremental','full']){
    const file=plan.id+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path);
    const cold=open(path,bytes);
    try{
      const archive=readOoxmlArchive(bytes);
      const slides=cold.ast().presentation.slides;
      const target=check(model(slides[position]),plan);
      const origin=model(slides[plan.page-1]);
      if(label==='import'){
        assert.notEqual(target.layout,origin.parts.layout);
        assert.notEqual(target.data,origin.parts.data);
        assert.ok(!origin.layout.tree.children.some(x=>x.name==='groups'));
      } else assert.equal(slides.at(-1).hidden,doc.ast().presentation.slides.at(-1).hidden);
      for(const path of Object.values(plan.parts))assert.deepEqual(archive.get(path),source.get(path),path);
      const parts=[{path:target.layout,contentType:'application/xml'},{path:target.data,contentType:'application/xml'}];
      const checkSchema=validateOoxmlSchema(archive,parts,plan.family==='S'?'strict':'transitional');
      assert.equal(checkSchema.checkedParts,2);
      assert.equal(checkSchema.invalidParts,0,JSON.stringify(checkSchema.issues.slice(0,2)));
      result.push({file,sha256:sha(bytes),target,page:slides[position].partPath});
    }finally{cold.close()}
  }
  return result;
}

for(const id of ['P192','P106'])test(id+' diagram layout member roles, defaults, model IDs and retained imported copy',()=>{
  const plan=JSON.parse(readFileSync(join(out,id+'-plan.json')));
  const original=readFileSync(join(fixtures,plan.name)),donor=readFileSync(join(out,id+'.pptx'));
  assert.equal(sha(original),plan.source);
  assert.equal(sha(donor),plan.donor);
  const entries=readOoxmlArchive(donor);
  const source=open(plan.name,donor),destination=open(plan.name,original);
  const summary={id,probes:[],adjacent:[],imports:[]};
  try{
    const slides=source.ast().presentation.slides,other=slides.at(-1);
    assert.notEqual(other.id,slides[plan.page-1].id);
    assert.deepEqual(check(model(slides[plan.page-1]),plan),plan.parts);
    for(const {part,file,case:name} of plan.probes){
      const archive=new Map(entries);
      archive.set(part,readFileSync(join(out,file)));
      const result=validateOoxmlSchema(archive,[{path:part,contentType:'application/xml'}],plan.family==='S'?'strict':'transitional');
      assert.equal(result.invalidParts,1,name);
      assert.ok(result.issues.some(issue=>issue.part===part&&issue.xpath),name);
      summary.probes.push({name,part,xpath:result.issues[0].xpath});
    }
    edit(source,{kind:'presentation.setSlideHidden',slideId:other.id,hidden:!other.hidden});
    summary.adjacent=save(source,plan,'adjacent',entries,plan.page-1);
    const position=destination.ast().presentation.slides.length;
    edit(destination,{kind:'presentation.importSlides',theme:'source',position,slideNumbers:[plan.page],
      dataBase64:donor.toString('base64')});
    check(model(destination.ast().presentation.slides[position]),plan);
    summary.imports=save(destination,plan,'import',readOoxmlArchive(original),position);
    writeFileSync(join(out,id+'-result.json'),JSON.stringify(summary)+'\n');
  }finally{source.close();destination.close()}
});
