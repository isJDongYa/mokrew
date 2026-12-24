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
// MS-PPTX 2.2.8 and MS-ODRAWXML 2.2.5: validate fallback and active content independently.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { buildId, documentSamples, installed, packageFile } from './document-check.mjs';
import { assertSlideCompilation, session } from './pptx-checks/support/deck.mjs';

// MOKREW_PPTX_PYTHON selects the interpreter with lxml. Pass the declaration
// catalog JSON as the first argument to verify the OM entries with xmlschema.
// These checks use lxml 6.1.0 and xmlschema 4.3.2 for the independent pass.
const catalog = process.argv[2];
const iso = process.env.MOKREW_OOXML_2026_SCHEMA_DIR;
assert.ok(iso, 'Set MOKREW_OOXML_2026_SCHEMA_DIR to the directory containing both published archives');
const { fixtures, output: directory, sample } = documentSamples('pptx', 'math-schema');
const output = mkdtempSync(join(directory, 'run-'));
const { createPptxDocumentSession } = await session();
const { validatePptxSchema } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { readArchiveText, writeArchiveText, readOoxmlArchive, writeOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { OOXML_NAMESPACE: ns } = await installed('document/dist/opc/ooxml/namespaces.js');
const names={
  P096:'pptx-49-native-office-math-and-subexpressions.pptx', P084:'pptx-37-strict-channel-survey.pptx',
  P132:'pptx-mokrew-113-adjacent-inline-equation.pptx', P133:'pptx-mokrew-113-protected-inline-table-cell.pptx',
};
const slide='ppt/slides/slide1.xml', props='ppt/presProps.xml';
const editions=['ecma-2016','iso-2026'];
const source = id => sample(names[id]);
const sha=data=>createHash('sha256').update(data).digest('hex');
const formulas=xml=>xml.match(/<a14:m\b[\s\S]*?<\/a14:m>/gu);
const summary=({edition,invalidParts,origins,issues,math})=>({edition,invalidParts,origins,issues,math});
async function check(id,part,doc,count,unprotected=0) {
  const reports=[];
  for (const edition of editions) {
    const result=await doc.validateSchema({part,purpose:'source',edition});
    assert.equal(result.math.inspected,count);
    assert.equal(result.math.invalidContent,0,JSON.stringify(result.issues));
    assert.equal(result.math.unprotected,unprotected);
    assert.equal(result.invalidParts,unprotected?1:0,JSON.stringify(result.issues));
    assert.equal(result.origins.introduced,0);
    for (const entry of result.math.samples) {
      assert.equal(entry.host,'paragraph');
      assert.equal(entry.namespace,id==='P084'?ns.strictMath:ns.math);
      assert.ok(entry.xpath.includes('/a:p['));
      assert.equal(entry.fallback,unprotected?'unprotected':id==='P133'?'graphicFrame':'sp');
    }
    reports.push(summary(result));
  }
  return reports;
}

function protect(input,cell) {
  const data=readOoxmlArchive(input), original=readArchiveText(data,slide);
  const host=cell ? /<p:graphicFrame\b[\s\S]*?<\/p:graphicFrame>/u : /<p:sp\b[\s\S]*?<\/p:sp>/u;
  const xml=original.replace(host,shape=>{
    const fallback=shape.replace(/<a14:m\b[\s\S]*?<\/a14:m>/u,'<a:r><a:t>x²</a:t></a:r>');
    assert.notEqual(shape,fallback);
    return '<mc:AlternateContent xmlns:mc="'+ns.markupCompatibility+'" xmlns:a14="'+ns.drawing2010+'">'
      +'<mc:Choice Requires="a14">'+shape+'</mc:Choice><mc:Fallback>'+fallback+'</mc:Fallback></mc:AlternateContent>';
  });
  assert.notEqual(xml,original);
  writeArchiveText(data,slide,xml);
  return writeOoxmlArchive(data);
}

for (const label of [...Object.keys(names),'P132-guard','P133-guard']) test('Math '+label,async()=>{
  const id=label.split('-')[0], guarded=label!==id;
  const adjacent=id==='P132'||id==='P133', cell=id==='P133';
  const unprotected=adjacent&&!guarded?1:0;
  const sourceName=guarded?label+'.pptx':names[id];
  if (guarded) writeFileSync(join(output,sourceName),protect(source(id),cell));
  const input=guarded?readFileSync(join(output,sourceName)):source(id);
  const doc=createPptxDocumentSession(sourceName,input);
  const page=s=>s.ast().presentation.slides[0];
  const runs=s=>{
    const shape=page(s).elements.find(e=>e.id==='2');
    return (cell?shape.rows[0].cells[0]:shape).textBody.paragraphs[0].runs;
  };
  const record={build:buildId(),id,label,source:sourceName,sha256:sha(input),writes:[]};
  function apply(command) {
    const initial=doc.ast();
    assert.equal(doc.apply(command).changed,true);
    const changed=doc.ast();
    assert.ok(doc.undo());assert.equal(doc.ast(),initial);
    assert.ok(doc.redo());assert.equal(doc.ast(),changed);
    (record.commands??=[]).push(command);
  }
  try {
    record.initial=await check(id,slide,doc,id==='P084'?0:1,unprotected);
    if (id==='P096') record.second=await check(id,'ppt/slides/slide2.xml',doc,2);
    const slideId=page(doc).id;
    const before=readArchiveText(readOoxmlArchive(input),slide);
    let verify;
    if (adjacent) {
      const original=runs(doc);
      const position=original.findIndex(r=>r.math);
      assert.ok(position>0&&position<original.length-1);
      const target={slideId,shapeId:'2',...(cell?{cellId:'2:cell:0:0'}:{})};
      const replacements=[position-1,position+1].map(i=>({paragraphIndex:0,runIndex:i>position?i-1:i,
        expected:original[i].text,text:'核'+original[i].text}));
      apply({kind:cell?'presentation.setTableCellCharacters':'presentation.setShapeTextCharacters',...target,replacements});
      verify=(session,xml)=>{
        for (const [i,run] of runs(session).entries()) {
          if (Math.abs(i-position)===1) assert.equal(run.text,'核'+original[i].text);
          else assert.deepEqual(run,original[i]);
        }
        assert.deepEqual(formulas(xml),formulas(before));
        if (guarded) assert.ok(xml.includes(before.match(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/u)[0]));
        const text=runs(session).map(r=>r.text).join('');
        assert.equal(session.preview({view:'pptx-agent-ast',selector:{scope:'text',...target}}).pptx.paragraphs.items[0].text,text);
      };
    } else {
      apply({kind:'presentation.insertMath',slideId,text:'\\sqrt(y)/8'});
      const shapeId=page(doc).elements.at(-1).id;
      apply({kind:'presentation.setMathSlot',slideId,shapeId,paragraph:0,equation:0,address:'0.1',expected:'8',text:'9'});
      verify=(session,xml)=>{
        const live=session.preview({view:'pptx-agent-ast',selector:{scope:'math',slideId,shapeId,paragraph:0,equation:0,address:'0.1'}}).pptx;
        assert.equal(live.node.expected,'9');
        assert.match(xml,/<a:t>\(√\(y\)\)\/9<\/a:t>/u);
        if (id==='P096') assert.ok(xml.includes(before.match(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/u)[0]));
      };
    }
    for (const archiveMode of ['incremental','full']) {
      const file=label+'-'+archiveMode+'.pptx';
      const path=join(output,file);
      writeFileSync(path,doc.serialize({archiveMode}));
      assertSlideCompilation(doc, archiveMode, slide);
      const bytes=readFileSync(path), xml=readArchiveText(readOoxmlArchive(bytes),slide);
      const cold=createPptxDocumentSession(path,bytes);
      try {
        verify(cold,xml);
        const reports=await check(id,slide,cold,id==='P096'?2:1,unprotected);
        record.writes.push({file,sha256:sha(bytes),reports});
      } finally { cold.close() }
    }
  } finally {doc.close()}
  writeFileSync(join(output,label+'.json'),JSON.stringify(record)+'\n');
});

async function variant(id,label,part,alter,expected) {
  const data=readOoxmlArchive(source(id));
  const original=readArchiveText(data,part);
  const changed=alter(original);
  assert.notEqual(changed,original);
  writeArchiveText(data,part,changed);
  const bytes=writeOoxmlArchive(data);
  const path=join(output,label+'.pptx');
  writeFileSync(path,bytes);
  const reports=[];
  for (const edition of editions) {
    const report=await validatePptxSchema(readFileSync(path),{part,edition});
    assert.equal(report.invalidParts,expected.invalid,JSON.stringify(summary(report)));
    assert.equal(report.math.inspected,expected.count??1);
    assert.equal(report.math.invalidContent,expected.content);
    if (expected.host) assert.equal(report.math.samples[0].host,expected.host);
    if (expected.fallback) assert.equal(report.math.samples[0].fallback,expected.fallback);
    if (expected.invalid) assert.ok(report.issues.some(i=>i.xpath?.includes('/a14:')),JSON.stringify(report.issues));
    reports.push(summary(report));
  }
  writeFileSync(join(output,label+'.json'),JSON.stringify({build:buildId(),id,label,part,sha256:sha(bytes),reports})+'\n');
}

for (const [label,mutate] of [
  ['missing-text',s=>s.replace('<m:t>x</m:t>','')],
  ['missing-denominator',s=>s.replace(/<m:den>.*?<\/m:den>/u,'')],
  ['word-run',s=>s.replace('<m:t>x</m:t>','<w:t xmlns:w="'+ns.wordprocessingml+'">x</w:t>')],
  ['spacing',s=>s.replace('<m:r><m:t>x','<m:r><m:rSp/><m:t>x')],
  ['bad-run-style',s=>s.replace('sz="2800"','sz="1"')],
  ['wrong-namespace',s=>s.replace('xmlns:m="'+ns.math+'"','xmlns:m="urn:wrong-math"')],
  ['two-roots',s=>s.replace('</a14:m>','<m:oMath/></a14:m>')],
]) test('Reject '+label,()=>variant('P096',label,slide,xml=>xml.replace(/<a14:m\b[\s\S]*?<\/a14:m>/u,mutate),
  {invalid:1,content:1,host:'paragraph'}));
test('Missing drawing fallback',()=>variant('P096','no-fallback',slide,
  s=>s.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/u,''),{invalid:1,content:0,fallback:'missing'}));
test('Unknown a14 elements are not equations',()=>variant('P132','other-a14',slide,
  s=>s.replaceAll('a14:m','a14:unrelated'),{invalid:1,content:0,count:0}));
for (const [label,uri,body,valid] of [
  ['math-properties','{4599F94E-CEE6-441E-89CC-EB005ECD8F06}','<m:brkBin m:val="before"/>',true],
  ['wrong-extension','{4599F94E-CEE6-441E-89CC-EB005ECD8F07}','<m:brkBin m:val="before"/>',false],
  ['wrong-setting','{4599F94E-CEE6-441E-89CC-EB005ECD8F06}','<m:mathFont m:val="Arial"/>',false],
]) test(label,()=>variant('P084',label,props,s=>s.replace('</p:extLst>',
  '<p:ext uri="'+uri+'"><a14:m xmlns:a14="'+ns.drawing2010+'" xmlns:m="'+ns.strictMath+'"><m:mathPr>'+body+
  '</m:mathPr></a14:m></p:ext></p:extLst>'),{invalid:valid?0:1,content:valid?0:1,host:label==='wrong-extension'?'unsupported':'properties'}));

test('Validate all saved equation parts against the published schemas', () => {
  const extras = catalog ? ['strict', 'transitional'].map(family =>
    'regressions/xsd-office-math/pptx-' + family + '-native-office-math-declarations.pptx') : [];
  for (const file of extras) sample(file);
  const verifier = fileURLToPath(new URL('./pptx-checks/support/math-parts.py', import.meta.url));
  execFileSync(process.env.MOKREW_PPTX_PYTHON ?? 'python3',
    ['-I', '-B', verifier, output, fixtures, packageFile('document/assets/ooxml-schemas'),
      iso, process.execPath, ...(catalog ? [catalog] : [])], { stdio: 'inherit' });
  for (const file of extras) sample(file);
  for (const id of Object.keys(names)) source(id);
  writeFileSync(join(output, 'build.sha256'), buildId() + '\n');
  console.log('Verified math output', output);
});
