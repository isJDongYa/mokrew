import { strict as assert } from 'node:assert';
import { createHash } from 'node:crypto';
import { readFileSync, mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
const out=resolve(process.argv[2]??'dist/test-results/pptx-ownership');
mkdirSync(out,{recursive:true});
const load=name=>import(pathToFileURL(join(tree,'node_modules/@mokrew',name)));
const {readOoxmlArchive,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {parseOoxmlPackageModel}=await load('document/dist/opc/ooxml/packageModel.js');
const {OOXML_NAMESPACE:ns}=await load('document/dist/opc/ooxml/namespaces.js');
const runtime='growth.document.pptx/dist/engine/pptxRuntime/';
const {createPptxDocumentSession:open}=await load(runtime+'session.js');
const {inspectPptxRelationshipRules}=await load(runtime+'presentation/relationshipPolicy.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const notes='ppt/notesMasters/notesMaster1.xml';
const notesLink='ppt/notesSlides/_rels/notesSlide1.xml.rels';
function inspect(entry) {
  const state=entry.ast();
  const rows=[];
  for(let offset=0;;) {
    const result=entry.inspectPackage({section:'relationship-rules',offset});
    rows.push(...result.rows);
    if(rows.length===result.total)break;
    assert.ok(result.rows.length);offset+=result.rows.length;
  }
  assert.strictEqual(entry.ast(),state);
  return rows.filter(row=>row.detail.type?.endsWith('/notesMaster'));
}
for (const [family,name,namespace] of [
  ['strict','pptx-37-strict-channel-survey.pptx',ns.strictPresentationml],
  ['transitional','pptx-49-native-office-math-and-subexpressions.pptx',ns.presentationml],
]) {
  const original=readFileSync(join(fixtures,name));
  test(family+' presentation and notes may share one master across edits and both archives',async()=>{
    const entry=open(name,original);
    const before=entry.ast();
    const slide=before.presentation.slides[0];
    const references=inspect(entry);
    assert.ok(references.length>=3);
    assert.ok(references.every(row=>row.detail.ruleResult==='role-matched'));
    const change={kind:'presentation.setSlideHidden',slideId:slide.id,hidden:!slide.hidden};
    assert.ok(entry.apply(change).changed);
    assert.ok(entry.undo());assert.strictEqual(entry.ast(),before);
    assert.ok(entry.redo());
    for(const archiveMode of ['full','incremental']) {
      const path=join(out,family+'-'+archiveMode+'.pptx');
      writeFileSync(path,entry.serialize({archiveMode}));
      const result=readFileSync(path);
      const reopened=open(name,result);
      assert.equal(reopened.ast().presentation.slides[0].hidden,!slide.hidden);
      assert.deepEqual(inspect(reopened),references);
      const schema=await reopened.validateSchema({});
      assert.equal(schema.invalidParts,0);
      console.log(family,archiveMode,references.length,schema.checkedParts,sha(result));
    }
    assert.equal(sha(original),sha(readFileSync(join(fixtures,name))));
  });
  function diagnostic(mutator) {
    const entries=readOoxmlArchive(original);
    const replace=(part,from,to)=>{
      const text=Buffer.from(entries.get(part)).toString();
      assert.ok(text.includes(from),part);
      entries.set(part,Buffer.from(text.replaceAll(from,to)));
    };
    mutator(entries,replace);
    const archived=readOoxmlArchive(writeOoxmlArchive(entries));
    const model=parseOoxmlPackageModel(archived);
    return inspectPptxRelationshipRules(archived,model).filter(row=>row.detail.type?.endsWith('/notesMaster'));
  }
  test(family+' matching local names cannot stand in for the expected namespace',()=>{
    const rows=diagnostic((_,replace)=>replace(notes,namespace,'urn:unrelated:presentation'));
    assert.ok(rows.length>=3);
    for(const {detail} of rows) {
      assert.match(detail.roleIssues,/target-namespace/u);
      assert.equal(detail.expectedNamespace,namespace);
      assert.equal(detail.targetNamespace,'urn:unrelated:presentation');
    }
  });
  test(family+' two distinct masters cannot pass just because each owner references one',()=>{
    const rows=diagnostic((entries,replace)=>{
      entries.set('ppt/notesMasters/other.xml',entries.get(notes));
      const types=Buffer.from(entries.get('[Content_Types].xml')).toString();
      const declaration=types.match(/<Override\b[^>]+notesMaster1\.xml[^>]*\/>/u)?.[0];
      assert.ok(declaration);
      replace('[Content_Types].xml',declaration,declaration+declaration.replace('notesMaster1.xml','other.xml'));
      replace(notesLink,'notesMaster1.xml','other.xml');
    });
    assert.ok(rows.length>=3);
    for(const {detail} of rows) {
      assert.equal(detail.roleCount,1);
      assert.equal(detail.packagePartCount,2);
      assert.match(detail.roleIssues,/package-cardinality/u);
      if(detail.part===notesLink)assert.match(detail.roleIssues,/missing-primary-owner/u);
    }
  });
}

test('a presentation relationship without a notesMasterId reference remains a separate diagnostic',()=>{
  const file='pptx-71-transitional-survey-panel.pptx';
  const doc=open(file,readFileSync(join(fixtures,file)));
  const refs=inspect(doc);
  assert.ok(refs.length>=3);
  const owner=refs.find(row=>row.detail.sourceKind==='presentation');
  assert.equal(owner.detail.roleIssues,'reference');
  assert.equal(owner.detail.referenceCount,0);
  assert.ok(refs.filter(row=>row!==owner).every(row=>row.detail.ruleResult==='role-matched'));
});

test('an unrelated schema error must not be classified as a relationship failure',async()=>{
  const file='pptx-45-native-text-flow-and-fit.pptx';
  const doc=open(file,readFileSync(join(fixtures,file)));
  const original=await doc.validateSchema({});
  assert.equal(original.invalidParts,2);
  assert.ok(original.issues.some(issue=>issue.detail.includes('}space')));
  const refs=inspect(doc);
  assert.ok(refs.length>=3 && refs.every(row=>row.detail.ruleResult==='role-matched'));
  const slide=doc.ast().presentation.slides[0];
  assert.ok(doc.apply({kind:'presentation.setSlideHidden',slideId:slide.id,hidden:!slide.hidden}).changed);
  const signatures=report=>report.issues.map(({part,detail,xpath})=>[part,detail,xpath]);
  for(const archiveMode of ['full','incremental']) {
    const path=join(out,'preserved-'+archiveMode+'.pptx');
    writeFileSync(path,doc.serialize({archiveMode}));
    const reopened=open(file,readFileSync(path));
    assert.deepEqual(inspect(reopened),refs);
    assert.deepEqual(signatures(await reopened.validateSchema({})),signatures(original));
  }
});
