import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-profiles');
const compiled = resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const mod = name => import(pathToFileURL(join(compiled, 'dist/engine/pdfRuntime', name)).href);
const { createPdf2DocumentSession } = await mod('editing/pdfDocumentSession.js');
const { readPdfDocumentModel } = await mod('pdfEngine.js');
const { inspectSelectedPdfProfile } = await mod('document/pdfSelectedProfileInspection.js');
const vera = process.env.MOKREW_VERAPDF_JAR;
const java = process.env.MOKREW_VERAPDF_JAVA ?? 'java';
assert.ok(vera,'Set MOKREW_VERAPDF_JAR to the standalone veraPDF CLI Jar from the official installation');
mkdirSync(output,{recursive:true});

async function render(file,stem) {
  const bitmap = join(output,stem);
  const result = spawnSync('pdftoppm',['-r','40','-f','1','-l','1','-singlefile','-png',file,bitmap]);
  assert.equal(result.status,0,String(result.stderr));
  const image = await loadImage(bitmap + '.png');
  const canvas = createCanvas(image.width, image.height);
  const context = canvas.getContext('2d');
  context.drawImage(image,0,0);
  return context.getImageData(0,0,image.width,image.height).data;
}

function independent(file,stem,profile,controls) {
  const check = spawnSync(java,['-Djava.awt.headless=true','-jar',vera,'--format','json',file], { maxBuffer:16*1024*1024, timeout:45_000 });
  assert.ok(check.stdout?.byteLength, String(check.stderr ?? check.error?.message));
  writeFileSync(join(output,stem+'.json'),check.stdout);
  const results = JSON.parse(String(check.stdout)).report.jobs[0].validationResult;
  const found = results.find(result=>result.profileName.startsWith(profile));
  assert.ok(found, 'veraPDF auto-detected the same expected profile ' + profile);
  assert.equal(found.compliant,controls.length === 0);
  if (controls.length) for (const [clause,number] of controls) assert.ok(
    found.details.ruleSummaries.some(rule=>rule.clause === clause && rule.testNumber === number && rule.ruleStatus === 'FAILED'),
    'veraPDF independently flags the expected control ' + clause + ' · ' + number,
  );
}

const cases = [
  { id:'4f-embedded', label:'PDF/A-4f', rule:'pdfa4f-embedded-file-tree', failed:['6.9',5], preserve(value,passed) {
    assert.equal(value.attachments[0].filename,'File3');
    assert.equal(value.nameTrees.some(tree=>tree.name==='EmbeddedFiles'),passed);
  } },
  { id:'4e-annotation', label:'PDF/A-4e', rule:'pdfa4e-engineering-appearance', failed:['6.3.3',1], preserve(value,passed) {
    const engineering = value.pages[0].annotations.find(annotation=>annotation.subtype==='3D');
    assert.ok(engineering);
    assert.equal(!!engineering.appearance?.normal?.length,passed);
  } },
  { id:'ua2-heading', label:'PDF/UA-2', rule:'pdfua2-numbered-headings', failed:['8.2.5.12',1], preserve(value,passed) {
    assert.deepEqual(value.logicalStructure.elements.map(tag=>tag.effectiveRole.role),['Document',passed?'H1':'H']);
    assert.match(value.pages[0].text,/Rolemap/u);
  } },
  { id:'ua2-structures', label:'PDF/UA-2', rule:'pdfua2-structure-types', failed:['8.2.4',1], preserve(value,passed) {
    assert.deepEqual(value.logicalStructure.elements.map(tag=>tag.effectiveRole.role).slice(0,11),[
      'Document','H1',passed?'P':'p','L','LI','Lbl','LBody','LI','Lbl','LBody','BlockQuote',
    ]);
    assert.ok(value.pages[0].markedContent.some(operation=>operation.elementIds?.length === 1));
    assert.match(value.pages[0].text,/Tagged PDF/u);
  } },
];

for (const profile of cases) {
  test(profile.label + ' ' + profile.id + ' renders, matches the official controls, and preserves the declared structure on native save and reopen', async () => {
    for (const passed of [true,false]) {
      const stem = 'comparison-53-verapdf-'+profile.id+'-'+(passed?'pass':'fail');
      const path = join(fixtures,stem+'.pdf');
      independent(path,stem,profile.label,passed?[]:[profile.failed]);
      const original = readFileSync(path);
      const session = createPdf2DocumentSession(path,original);
      const before = await readPdfDocumentModel(path,session.ast().model,{pageLimit:1});
      assert.ok(before.profileDeclarations.some(item=>item.label===profile.label));
      assert.strictEqual(before.profileChecks.find(item=>item.code===profile.rule)?.passed,passed);
      profile.preserve(before,passed);
      session.apply({ kind:'pdf.setCatalogMetadata', language:'en-US' });
      const saved = session.save();
      assert.deepEqual(saved.subarray(0,original.length),original);
      const persisted = join(output,stem+'-native-reopened.pdf');
      writeFileSync(persisted,saved);
      const reopened = createPdf2DocumentSession(persisted,readFileSync(persisted));
      const after = await readPdfDocumentModel(persisted,reopened.ast().model,{pageLimit:1});
      assert.equal(after.documentLanguage,'en-US');
      assert.deepEqual(after.profileDeclarations,before.profileDeclarations);
      assert.deepEqual(after.profileChecks,before.profileChecks);
      profile.preserve(after,passed);
      assert.deepEqual(await render(persisted,stem+'-after'),await render(path,stem+'-before'));
      reopened.close();
      session.close();
    }
  });
}

test('PDF-E265 inspects the selected PDF/A level for used font program embedding and the invisible-text exception', async () => {
  for (const [kind,pass,count,control] of [
    ['embedded',true,2,[]], ['missing',false,1,[['6.2.10.4.1',1]]], ['invisible',true,0,[]],
  ]) {
    const stem = 'comparison-53-verapdf-a4-font-' + kind;
    const file = join(fixtures,stem+'.pdf');
    independent(file,stem,'PDF/A-4',control);
    const original = readFileSync(file);
    const session = createPdf2DocumentSession(file,original);
    const report = await inspectSelectedPdfProfile(session.ast().model,'PDF/A-4');
    assert.equal(report.checks[0].passed,pass);
    assert.equal(report.fonts.length,count);
    assert.ok(report.fonts.every(font=>font.embedded===pass && font.pages.length === 1));
    assert.deepEqual(report.pagesWithUnreadableContent,[]);
    assert.equal((await inspectSelectedPdfProfile(session.ast().model,'PDF/A-2u')).label,'PDF/A-2u');
    session.apply({kind:'pdf.setCatalogMetadata',language:'en-GB'});
    const path = join(output,stem+'-native-reopened.pdf');
    writeFileSync(path,session.save());
    const reopened = createPdf2DocumentSession(path,readFileSync(path));
    assert.deepEqual(await inspectSelectedPdfProfile(reopened.ast().model,'PDF/A-4'),report);
    assert.deepEqual(await render(path,stem+'-after'),await render(file,stem+'-before'));
    reopened.close();
    session.close();
  }
});

test('PDF-E266 chooses the accessibility edition, identifies the heading violation, and rechecks the native structure correction', async () => {
  const stem='comparison-53-verapdf-ua2-heading-fail';
  const file=join(fixtures,stem+'.pdf');
  const original=readFileSync(file);
  const session=createPdf2DocumentSession(file,original);
  const model=session.ast().model;
  const legacy=await inspectSelectedPdfProfile(model,'PDF/UA-1');
  assert.equal(legacy.checks.find(item=>item.code==='pdfua1-heading-style').passed,true);
  assert.equal(legacy.checks.find(item=>item.code==='pdfua2-structure-types').passed,false);
  const current=await inspectSelectedPdfProfile(model,'PDF/UA-2');
  const issue=current.checks.find(item=>item.code==='pdfua2-numbered-headings');
  assert.equal(issue.passed,false);
  assert.deepEqual(issue.objects,['struct:17:0']);
  assert.ok(!current.checks.some(item=>item.code==='pdfua1-heading-style'));
  session.apply({ kind:'pdf.setStructureElement',elementId:issue.objects[0],role:'H1' });
  const path=join(output,stem+'-repaired-native-reopened.pdf');
  writeFileSync(path,session.save());
  const reopen=createPdf2DocumentSession(path,readFileSync(path));
  assert.ok((await inspectSelectedPdfProfile(reopen.ast().model,'PDF/UA-2')).checks.every(item=>item.passed));
  assert.deepEqual(await render(path,stem+'-repaired'),await render(file,stem+'-before-repair'));
  independent(path,stem+'-repaired','PDF/UA-2',[]);
  reopen.close();
  session.close();
});

test('PDF-E267/PDF-V042 select distinct embedded, external, and n-colorant print output intent rules', async () => {
  const specimens = [
    { name:'comparison-53-pdfx4-embedded-output-intent.pdf', expectations:[
      ['PDF/X-4',[true,true,true]],['PDF/X-4p',[true,false,true]], ['PDF/X-1a',[true,true,false]],
    ], sources:[['embedded','RGB',[1,2]]] },
    { name:'comparison-43-external-press-identifiers.pdf', expectations:[
      ['PDF/X-4p',[true,true,true,null]],['PDF/X-4',[true,false,true,null]],
    ], sources:[['external','RGB',[1,2]]] },
    { name:'comparison-53-pdfx6n-page-output-intents.pdf', expectations:[
      ['PDF/X-6n',[true,true,true,null]],['PDF/X-6p',[true,true,false,null]],
      ['PDF/X-6',[true,false,false,null]],['PDF/X-5n',[false,true,false]],
    ], sources:[['embedded','RGB',[1]],['external','6CLR',[2]]] },
  ];
  for (const sample of specimens) {
    const filename=join(fixtures,sample.name);
    const original=readFileSync(filename);
    const opened=createPdf2DocumentSession(filename,original);
    const before = [];
    for (const [label, expected] of sample.expectations) {
      const report = await inspectSelectedPdfProfile(opened.ast().model,label);
      assert.deepEqual(report.checks.map(check=>check.passed),expected,sample.name+' '+label);
      if (!report.label.startsWith('PDF/X-5')) assert.deepEqual(report.profiles.map(item=>[item.source,item.color,item.pages]),sample.sources);
      before.push(report);
    }
    opened.apply({kind:'pdf.setCatalogMetadata',language:'en-GB'});
    const stem=sample.name.replace('.pdf','');
    const path=join(output,stem+'-print-intents-native-reopened.pdf');
    const saved=opened.save();
    assert.deepEqual(saved.subarray(0,original.length),original);
    writeFileSync(path,saved);
    const reopened=createPdf2DocumentSession(path,readFileSync(path));
    for (const [index, [label]] of sample.expectations.entries()) {
      assert.deepEqual(await inspectSelectedPdfProfile(reopened.ast().model,label),before[index]);
    }
    assert.deepEqual(await render(path,stem+'-print-after'),await render(filename,stem+'-print-before'));
    reopened.close();
    opened.close();
  }
});

test('PDF-V035 checks the Annex L structure hierarchy, flags a wrong child, and accepts the native repair when reopened', async () => {
  const stem='comparison-53-verapdf-ua2-structures-pass';
  const source=join(fixtures,stem+'.pdf');
  const open=(file)=>createPdf2DocumentSession(file,readFileSync(file));
  const inspect=(session)=>inspectSelectedPdfProfile(session.ast().model,'PDF/UA-2');
  const original=open(source);
  assert.deepEqual((await inspect(original)).hierarchy,{ passed:true, issues:[], manual:[] });
  original.apply({ kind:'pdf.setStructureElement', elementId:'struct:48:0', role:'P' });
  const broken=join(output,stem+'-invalid-child-native.pdf');
  writeFileSync(broken,original.save());
  original.close();
  const repaired=open(broken);
  const defect=(await inspect(repaired)).hierarchy;
  assert.equal(defect.passed,false);
  assert.ok(defect.issues.some(issue=>issue.parent==='L' && issue.child==='P' && issue.childId==='struct:48:0'));
  independent(broken,stem+'-invalid-child','PDF/UA-2',[['Table 5. L-P',1]]);
  repaired.apply({ kind:'pdf.setStructureElement', elementId:'struct:48:0', role:'LI' });
  const target=join(output,stem+'-repaired-child-native.pdf');
  writeFileSync(target,repaired.save());
  repaired.close();
  const reopened=open(target);
  assert.deepEqual((await inspect(reopened)).hierarchy,{ passed:true, issues:[], manual:[] });
  const before=await render(source,stem+'-hierarchy-before');
  assert.deepEqual(await render(broken,stem+'-hierarchy-during'),before);
  assert.deepEqual(await render(target,stem+'-hierarchy-after'),before);
  independent(target,stem+'-repaired-child','PDF/UA-2',[]);
  reopened.close();
});
