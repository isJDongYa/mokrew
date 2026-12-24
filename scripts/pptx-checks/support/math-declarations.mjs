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
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from '../../document-check.mjs';
import { session } from './deck.mjs';

const { createPptxDocumentSession } = await session();
const { readOoxmlArchive, readArchiveText, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const { validatePptxSchema } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const output = process.argv[2];
const editions=['ecma-2016','iso-2026'];
const slide='ppt/slides/slide1.xml';
const sha=value=>createHash('sha256').update(value).digest('hex');
const qname=({name,namespaceUri})=>namespaceUri?'{'+namespaceUri+'}'+name:name;
const attributes=node=>node.attributes.filter(a=>a.namespaceUri!=='http://www.w3.org/2000/xmlns/')
  .map(a=>[qname(a),a.value]).sort();
function read(label) {return readFileSync(join(output,label+'.pptx'));}
function json(label,data) {writeFileSync(join(output,label+'.json'),JSON.stringify(data)+'\n');}

function inspect(session,item,index) {
  const page=session.ast().presentation.slides[index];
  const shape=page.elements.find(e=>e.name==='Equation');
  const formula=shape.textBody.paragraphs[0].runs.find(r=>r.math).math.ast;
  let nodes=0,fields=0;
  const visit=(node,address)=>{
    nodes++;
    const text=node.children.filter(n=>n.kind==='text').map(n=>n.text).join('');
    const element=node.children.filter(n=>n.kind==='element');
    const attrs=attributes(node);
    if (attrs.length || !address || text) {
      const selector={scope:'math',slideId:page.id,shapeId:shape.id,paragraph:0,equation:0,address};
      const projection=session.preview({view:'pptx-agent-ast',selector}).pptx.node;
      assert.equal(qname(projection),qname(node));
      assert.deepEqual(attributes(projection),attrs);
      assert.equal(projection.childCount,element.length);
      if (text) assert.equal(projection.expected,text);
      fields+=attrs.length;
    }
    return [qname(node),attrs,text,element.map((n,i)=>visit(n,address?address+'.'+i:String(i)))];
  };
  const data=visit(formula,'');
  assert.deepEqual(data,item.ast,item.label);
  return {part:page.partPath,shapeId:shape.id,nodes,fields,digest:sha(JSON.stringify(data))};
}

async function validate(session,part) {
  const reports=[];
  for (const edition of editions) {
    const report=await session.validateSchema({part,edition,purpose:'source'});
    assert.equal(report.invalidParts,0,JSON.stringify(report.issues.slice(0,2)));
    assert.ok(report.math.inspected>0);
    assert.equal(report.math.invalidContent,0);
    assert.equal(report.math.unprotected,0);
    reports.push({edition,inspected:report.math.inspected});
  }
  return reports;
}

for (const family of ['S','T']) {
  const plan=JSON.parse(readFileSync(join(output,family+'.json')));
  const baseline=plan.items[0];
  test(family+' active Office Math probes',async()=>{
    const donor=read(family+'1');
    const entries=readOoxmlArchive(donor);
    const source=readArchiveText(entries,slide);
    const start=source.indexOf('>',source.lastIndexOf('<a14:m'))+1;
    const end=source.lastIndexOf('</a14:m>');
    assert.ok(start>0&&end>start);
    const checks=[];
    for (const {xml,...probe} of plan.probes) {
      assert.equal(sha(xml),probe.sha256);
      writeArchiveText(entries,slide,source.slice(0,start)+xml+source.slice(end));
      const results=[];
      for (const edition of editions) {
        const report=await validatePptxSchema(entries,{part:slide,edition});
        const valid=report.invalidParts===0;
        const issues=report.issues.filter(row=>row.xpath?.includes('/a14:m'));
        results.push({edition,valid,issues:issues.slice(0,2).map(({xpath,detail})=>({xpath,detail}))});
        assert.equal(valid,probe.valid,JSON.stringify({probe,results}));
        if (!valid) {
          assert.equal(report.math.invalidContent,1);
          assert.ok(issues.length);
        }
      }
      checks.push({...probe,results});
    }
    json(family+'-probes',checks);
  });
  for (const [index,item] of plan.items.entries()) test('Active equation '+item.label,async()=>{
    const data=read(item.label);
    assert.equal(sha(data),item.digest);
    const source=createPptxDocumentSession(item.label+'.pptx',data);
    const report={label:item.label,input:item.digest,source:inspect(source,item,0),writes:[]};
    try {
      report.reports=await validate(source,slide);
      const page=source.ast().presentation.slides[0];
      const adjacent={kind:'presentation.setShapeName',slideId:page.id,shapeId:'2',name:'旁邻标题 '+item.label};
      const destinations=index ? ['preserve','import'] : ['preserve'];
      for (const mode of destinations) {
        const doc=mode==='preserve'?source:createPptxDocumentSession(baseline.label+'.pptx',read(baseline.label));
        try {
          const previous=doc.ast();
          const position=mode==='preserve'?0:previous.presentation.slides.length;
          const command=mode==='preserve'?adjacent:{kind:'presentation.importSlides',position,slideNumbers:[1],theme:'source'};
          const result=doc.apply(mode==='preserve'?command:{...command,dataBase64:data.toString('base64')});
          assert.ok(result.changed);
          const changed=doc.ast();
          assert.deepEqual(inspect(doc,item,position).digest,report.source.digest);
          assert.ok(doc.undo());assert.equal(doc.ast(),previous);
          assert.ok(doc.redo());assert.equal(doc.ast(),changed);
          for (const archiveMode of ['incremental','full']) {
            const name=item.label+'-'+mode+'-'+archiveMode+'.pptx',file=join(output,name);
            writeFileSync(file,doc.serialize({archiveMode}));
            const compiled = doc.lastCompilation();
            assert.equal(compiled.revision, doc.state().revision);
            assert.equal(compiled.archiveMode, archiveMode);
            const contents=readFileSync(file);
            const cold=createPptxDocumentSession(file,contents);
            try {
              const actual=inspect(cold,item,position);
              assert.equal(actual.digest,report.source.digest);
              const reports=await validate(cold,actual.part);
              if (mode==='preserve') {
                assert.equal(cold.ast().presentation.slides[0].elements.find(e=>e.id==='2').name,adjacent.name);
              } else {
                const first=inspect(cold,baseline,0);
                assert.notEqual(first.digest,actual.digest);
                assert.notEqual(first.part,actual.part);
                assert.deepEqual(readOoxmlArchive(contents).get(slide),readOoxmlArchive(read(baseline.label)).get(slide));
              }
              report.writes.push({name,command,position,sha256:sha(contents),actual,reports});
            } finally {cold.close()}
          }
        } finally {if (mode==='import') doc.close()}
      }
      json(item.label+'-results',report);
    } finally {source.close()}
  });
}
