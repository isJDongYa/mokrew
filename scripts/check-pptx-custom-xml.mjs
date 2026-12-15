import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const runtime='growth.document.pptx/dist/engine/pptxRuntime/';
const {createPptxDocumentSession}=await load(runtime+'session.js');
const {validatePptxSchema}=await load(runtime+'presentation/packageInspection.js');
const {readOoxmlArchive,writeArchiveText}=await load('document/dist/opc/opc/package.js');
const fixtures=resolve(process.argv[2]??join(process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1','__echoink_document_fixtures__/pptx'));
const out=resolve(process.argv[3]??'dist/test-results/pptx-custom-xml');
const bytes=file=>readFileSync(join(out,file+'.pptx'));
const doc=file=>createPptxDocumentSession(file+'.pptx',bytes(file));
const sha=data=>createHash('sha256').update(data).digest('hex');
const editions=['ecma-2016','iso-2026'];
const deck=d=>d.ast().presentation;
const items=d=>deck(d).package.customXml;
const imported=d=>items(d).filter(item=>item.partPath.includes('-import'));
const command=(item,role,index,field,value)=>({kind:'presentation.setCustomXmlMetadata',partPath:item.partPath,role,index,field,value});
const prefix='customXml/';
function assertLinks(d,number,changed=false) {
  const extra=imported(d);
  if (!number) return assert.equal(extra.length,0);
  const entry=extra.find(item=>item.itemId);
  assert.ok(entry.propertiesPart.includes('-import'));
  assert.equal(entry.schemas[1],changed?'urn:after&two':'urn:metadata');
  const library=extra.find(item=>item.library).library;
  assert.equal(library[1].uri,changed?'urn:local':'');
  assert.equal(library[2].schemaLocation,'https://example.invalid/data.xsd');
  assert.equal(library[2].uri,changed?'urn:after&two':'urn:metadata');
  assert.match(library[0].manifestLocation,/-import\d+\.xml$/u);
  assert.match(library[0].schemaLocation,/-import\d+\.xsd$/u);
  const metrics=extra.find(item=>item.characteristics).characteristics;
  assert.deepEqual(metrics.map(item=>item.relation),changed?['le','gt','lt','eq','ge']:['ge','le','gt','lt','eq']);
  const over=d.preview({view:'pptx-agent-ast',selector:{scope:'overview',detail:true,limit:100}}).pptx.customXmlMetadata;
  assert.ok(!JSON.stringify(over).includes('urn:after'));
  assert.deepEqual(over.items.find(item=>item.partPath===extra.find(e=>e.characteristics).partPath).relations,metrics.map(m=>m.relation));
  for (const page of deck(d).slides.slice(0,number)) {
    assert.deepEqual(page.customerData.slice(0,6),Array.from({length:6},(_,i)=>'rAuxiliary'+i));
    assert.ok(entry.owners.includes(page.partPath));
  }
}
for (const tag of ['P222','P223']) {
  const {metadata,probes}=JSON.parse(readFileSync(join(out,tag+'-plan.json')));
  const source=bytes(tag+'-source'),target=bytes(tag+'-target');
  const transfer={kind:'presentation.importSlides',theme:'destination',slideNumbers:[1,2],position:0,dataBase64:source.toString('base64')};
  test('CX/CS/AC '+tag+' original relationship hosts, default fields, malformed probes',async()=>{
    const original=readOoxmlArchive(source);
    const evidence=[];
    for (const {xml,...probe} of probes) {
      const edited=new Map(original);
      writeArchiveText(edited,probe.part,xml);
      const checks=[];
      for (const edition of editions) {
        const report=await validatePptxSchema(edited,{part:probe.part,edition},undefined,original);
        assert.equal(report.invalidParts===0,probe.valid,probe.id+' '+probe.label+' '+JSON.stringify(report.issues.slice(0,1)));
        assert.equal(report.checkedParts,1);
        assert.equal(report.origins.inherited,0);
        assert.equal(report.origins.introduced,report.issueCount);
        checks.push({edition,checked:report.schemas[probe.part],issues:report.issueCount,location:report.issues[0]?.xpath});
      }
      evidence.push({...probe,checks});
    }
    writeFileSync(join(out,tag+'-checked.json'),JSON.stringify(evidence));
  });
  test('DR-16 '+tag+' preserve two owners, remap library, reject conflicts, collect orphans',async()=>{
    const d=doc(tag+'-target'), conflict=doc(tag+'-conflict'), donor=doc(tag+'-source');
    const base=readOoxmlArchive(target);
    const trace=[];
    const reject=(subject,command,message)=>{
      const ast=subject.ast(),state=subject.state();
      assert.throws(()=>subject.preflight(command),message);
      assert.throws(()=>subject.apply(command),message);
      assert.equal(subject.ast(),ast);
      assert.deepEqual(subject.state(),state);
    };
    async function step(label,command,number,changed) {
      const before=d.ast();
      assert.ok(d.preflight(command).changed);
      assert.equal(d.ast(),before);
      const receipt=d.apply(command);
      const after=d.ast();
      assert.ok(receipt.changed);
      assert.ok(d.undo());
      assert.equal(d.ast(),before);
      assert.ok(d.redo());
      assert.equal(d.ast(),after);
      assertLinks(d,number,changed);
      const touched=receipt.changedParts.filter(p=>p.startsWith(prefix));
      if (label==='adjacent') assert.equal(touched.length,0);
      if (label==='metadata') assert.equal(touched.length,3);
      for (const archiveMode of ['incremental','full']) {
        const name=tag+'-'+label+'-'+archiveMode;
        const checks=[];
        for (const edition of editions) {
          const report=await d.validateSchema({purpose:'delivery',edition,archiveMode});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues.slice(0,3)));
          checks.push({edition,parts:report.checkedParts,sha256:report.sha256});
        }
        const output=d.serialize({archiveMode});
        assert.ok(checks.every(item=>item.sha256===sha(output)));
        writeFileSync(join(out,name+'.pptx'),output);
        const reopened=doc(name);
        const copy=readOoxmlArchive(bytes(name));
        try {
          assertLinks(reopened,number,changed);
          if (label!=='duplicate') assert.deepEqual(items(reopened),items(d));
          for(const [p,content] of base) if (p.startsWith(prefix)) assert.deepEqual(copy.get(p),content);
          if (!number) assert.ok(!Array.from(copy.keys()).some(p=>p.startsWith(prefix)&&p.includes('-import')));
        } finally {reopened.close()}
        trace.push({name,label,archiveMode,owners:number,metadataEdited:changed,sha256:sha(output),checks,touched});
      }
    }
    try {
      reject(conflict,transfer,/ID 冲突/u);
      assert.equal(sha(conflict.serialize()),sha(bytes(tag+'-conflict')));
      assert.equal((await donor.validateSchema({purpose:'delivery'})).invalidParts,0);
      await step('import',transfer,2,false);
      reject(d,transfer,/ID 冲突/u);
      const [first]=deck(d).slides;
      const current=imported(d);
      const store=current.find(item=>item.itemId);
      const library=current.find(item=>item.library);
      const metrics=current.find(item=>item.characteristics);
      const commands=[
        command(store,'schemaReference',1,'uri','urn:after&two'),
        command(library,'schemaLibrary',1,'uri','urn:local'),
        command(library,'schemaLibrary',2,'uri','urn:after&two'),
        ...['le','gt','lt','eq','ge'].map((op,index)=>command(metrics,'characteristic',index,'relation',op)),
      ];
      for(const bad of [command(library,'schemaLibrary',0,'manifestLocation','../file'),command(store,'schemaReference',0,'itemID','new'),
        command(metrics,'characteristic',0,'relation','ne'),command(store,'schemaReference',500,'uri','bad')]) reject(d,bad,/无效/u);
      await step('metadata',{kind:'document.batch',commands},2,true);
      await step('adjacent',{kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden},2,true);
      await step('duplicate',{kind:'presentation.duplicateSlide',slideId:first.id,position:0},3,true);
      for(const [i,label] of ['unduplicate','shared','removed'].entries()){
        await step(label,{kind:'presentation.deleteSlide',slideId:deck(d).slides[0].id},2-i,true);
      }
      assert.equal(sha(source),sha(bytes(tag+'-source')));
      writeFileSync(join(out,tag+'-trace.json'),JSON.stringify({metadata,source:sha(source),target:sha(target),trace}));
    } finally { d.close();conflict.close();donor.close() }
  });
}
