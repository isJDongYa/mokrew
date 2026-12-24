/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from '../document-check.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('notes-master-ownership');
const { createPptxDocumentSession: open } = await runtime();
const {readOoxmlArchive,writeOoxmlArchive}=await installed('document/dist/opc/opc/package.js');
const {parseOoxmlPackageModel}=await installed('document/dist/opc/ooxml/packageModel.js');
const {OOXML_NAMESPACE:ns}=await installed('document/dist/opc/ooxml/namespaces.js');
const {inspectPptxRelationshipRules}=await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/relationshipPolicy.js');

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
  const original=sample(name);
  test(family+' presentation and notes may share one master across edits and both archives',async()=>{
    const entry=open(name,original);
    try {
      const before=entry.ast();
      const slide=before.presentation.slides[0];
      const references=inspect(entry);
      assert.ok(references.length>=3);
      assert.ok(references.every(row=>row.detail.ruleResult==='role-matched'));
      const change={kind:'presentation.setSlideHidden',slideId:slide.id,hidden:!slide.hidden};
      applyWithHistory(entry,change);
      for (const archiveMode of archiveModes) {
        const path=join(out,family+'-'+archiveMode+'.pptx');
        const result=writeCopy(entry,path,archiveMode,slide.partPath);
        const reopened=open(name,result);
        try {
          assert.equal(reopened.ast().presentation.slides[0].hidden,!slide.hidden);
          assert.deepEqual(inspect(reopened),references);
          const schema=await reopened.validateSchema({});
          assert.equal(schema.invalidParts,0);
          console.log(family,archiveMode,references.length,schema.checkedParts,sha(result));
        } finally { reopened.close(); }
      }
      assert.equal(sha(original),sha(sample(name)));
    } finally { entry.close(); }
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
  const doc=open(file,sample(file));
  try {
    const refs=inspect(doc);
    assert.ok(refs.length>=3);
    const owner=refs.find(row=>row.detail.sourceKind==='presentation');
    assert.equal(owner.detail.roleIssues,'reference');
    assert.equal(owner.detail.referenceCount,0);
    assert.ok(refs.filter(row=>row!==owner).every(row=>row.detail.ruleResult==='role-matched'));
  } finally { doc.close(); }
});

test('an unrelated schema error must not be classified as a relationship failure',async()=>{
  const file='pptx-45-native-text-flow-and-fit.pptx';
  const doc=open(file,sample(file));
  try {
    const original=await doc.validateSchema({});
    const copies=[];
    assert.equal(original.invalidParts,2);
    assert.ok(original.issues.some(issue=>issue.detail.includes('}space')));
    const refs=inspect(doc);
    assert.ok(refs.length>=3 && refs.every(row=>row.detail.ruleResult==='role-matched'));
    const slide=doc.ast().presentation.slides[0];
    applyWithHistory(doc,{kind:'presentation.setSlideHidden',slideId:slide.id,hidden:!slide.hidden});
    const signatures=report=>report.issues.map(({part,detail,xpath})=>[part,detail,xpath]);
    for (const archiveMode of archiveModes) {
      const path=join(out,'preserved-'+archiveMode+'.pptx');
      const saved=writeCopy(doc,path,archiveMode,slide.partPath);
      const reopened=open(file,saved);
      try {
        assert.deepEqual(inspect(reopened),refs);
        assert.deepEqual(signatures(await reopened.validateSchema({})),signatures(original));
        copies.push({archiveMode,sha256:sha(saved)});
      } finally { reopened.close(); }
    }
    writeFileSync(join(out,'preserved.json'),JSON.stringify({build,file,copies,issues:signatures(original)}));
  } finally { doc.close(); }

});
