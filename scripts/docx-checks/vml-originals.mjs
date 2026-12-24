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
import { buildId, installed } from '../document-check.mjs';
import {assertVmlTitleDiagnostic,validateQualifiedVmlTitle} from '../docx-vml-image-title.mjs';
// Check the checklist's same-name inputs with their real namespace owners.
// Insertion is an ordinary Word command on a temporary in-memory copy.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
import {sha} from '../docx-edition-inputs.mjs';
const [root,dir]=process.argv.slice(2).map(p=>resolve(p));
mkdirSync(dir,{recursive:true});
const samples={
  D001:'comparison-31-native-book-fold-reverse.docx',D030:'docx-19-operating-procedures-numbering.docx',
  D073:'docx-48-attachment-register.docx',D099:'docx-63-rivergate-print-dispatch.docx',
  D106:'docx-67-overlay-vml.docx',D109:'docx-70-archived-gate-markings.docx',
  D116:'docx-75-gantry-word-group.docx',D120:'docx-77-south-reach-header-watermarks.docx',
  D126:'docx-82-vml-anchor-survey.docx',D134:'docx-87-reservoir-attachment-return.docx',
  D147:'docx-98-alternate-content-text-box.docx',D150:'docx-l2-079-header-badge-mokrew-20261213.docx',
};
const report={build:buildId(),rows:[]};
const ns={'urn:schemas-microsoft-com:vml':'v','urn:schemas-microsoft-com:office:office':'o'};
const ignored=['http://schemas.microsoft.com/office/word/2010/wordml','http://www.w3.org/2000/xmlns/','urn:mokrew:word-identifiers:2026'];
const elements=n=>n.children.filter(c=>c.kind==='element');
const canon=n=>n.kind==='text'?n.value:[n.name.namespaceUri,n.name.localName,
  n.attributes.filter(a=>!ignored.includes(a.name.namespaceUri)).map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort(),
  n.children.filter(c=>c.kind==='element'||c.kind==='text').map(canon)];
function inspect(s){
  const traces={};
  for(const {path,tree} of s.ast().xmlParts){
    const nodes=[];
    function collect(node){
      const prefix=ns[node.name.namespaceUri];
      if(prefix)nodes.push([prefix+':'+node.name.localName,sha(JSON.stringify(canon(node)))]);
      for(const child of elements(node))collect(child);
    }
    for(const child of elements(tree))collect(child);
    if(nodes.length)traces[path]=nodes;
  }
  return traces;
}
const marker='VML unrelated insertion';
for(const [id,name] of Object.entries(samples)){
  const source=join(root,'__echoink_document_fixtures__','docx',name);
  const bytes=readFileSync(source),s=open(name,bytes);
  const record={id,name,source:sha(bytes),tree:inspect(s),outputs:[]};
  try{
    assert.ok(s.serialize().equals(bytes));
    const validation=await s.validateSchema();
    record.issues=validation.issues.map(i=>[i.part,i.category,i.xpath]);
    if(['D109','D116','D126'].includes(id)){
      const pos={D109:'w:p[9]/w:r',D116:'w:p[3]/w:r',D126:'w:p[2]/w:r[2]'}[id];
      assertVmlTitleDiagnostic(validation,'/w:document/w:body/'+pos+'/w:pict/v:shape/v:imagedata');
      record.qualified=await validateQualifiedVmlTitle(bytes);
    }
    const original=s.ast();
    assert.ok(s.apply({kind:'word.insertParagraph',text:marker}).changed);
    const changed=s.ast();
    assert.ok(s.undo());assert.strictEqual(s.ast(),original);
    assert.ok(s.redo());assert.strictEqual(s.ast(),changed);
    for(const mode of ['incremental','full']){
      const path=join(dir,id+'-'+mode+'.docx');
      writeFileSync(path,compileDocxArchive(changed,readOoxmlArchive(bytes),mode));
      const saved=readFileSync(path),cold=open(name,saved);
      try{
        assert.deepEqual(inspect(cold),record.tree);
        assert.ok(cold.ast().word.blocks.some(b=>b.text===marker));
        const after=await cold.validateSchema();
        assert.deepEqual(after.issues.map(i=>[i.part,i.category,i.xpath]),record.issues);
        record.outputs.push({mode,package:sha(saved),issues:after.issues.map(i=>[i.part,i.category,i.xpath])});
      }finally{cold.close()}
    }
  }catch(e){console.error(id,e.message.slice(0,230));throw e}finally{s.close()}
  report.rows.push(record);
  assert.equal(sha(readFileSync(source)),record.source);
}
writeFileSync(join(dir,'originals.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.rows.length,'originals');
